"""コマンドライン: python -m azure_updates_agent [期間の指定] [オプション]

例:
  python -m azure_updates_agent                          # 先週（月〜日）
  python -m azure_updates_agent --period last-month      # 先月
  python -m azure_updates_agent --days 14                # 直近 14 日
  python -m azure_updates_agent --from 2026-11-01 --to 2026-11-30
  python -m azure_updates_agent --period last-week --no-llm   # AI を使わずに作成

【学習ポイント】__main__.py
  パッケージ（フォルダ）の中に __main__.py を置くと、「python -m パッケージ名」で実行できるようになります。
  このファイルが、プログラム全体の入口です。処理の流れは main() 関数を上から読むとわかります。
    1. 期間を決める（period.py）
    2. 取得 → 分類・要約 → 資料作成（pipeline.py が fetch.py・classify.py・report.py を順に呼ぶ）
    3. （--upload を付けた場合）Blob Storage に保存する（storage.py）
"""

from __future__ import annotations

import argparse
import logging
import os
import sys
from datetime import date
from pathlib import Path

# 「.」から始まる import は、同じパッケージ内の別ファイルを読み込む書き方（相対インポート）です。
from .period import PRESETS, resolve_period
from .pipeline import generate_report

# プロジェクトのルートフォルダ（このファイルの 2 つ上）
PROJECT_ROOT = Path(__file__).resolve().parent.parent


def _load_dotenv(path: Path) -> None:
    """.env を読み込み、環境変数に設定する（既に設定済みの環境変数は上書きしない）。

    .env には「キー=値」の形で設定を書きます。接続先などの設定をコードから分けておくことで、
    同じコードを別の環境（別の Foundry プロジェクトなど）でもそのまま使えます。
    ※ 同じ機能を持つ python-dotenv というライブラリもありますが、依存を増やさないよう自前で実装しています。
    """
    if not path.exists():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        # 空行・コメント行（# で始まる）・「=」の無い行は読み飛ばす
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)   # 最初の「=」で 2 つに分ける（値の中の「=」は残る）
        # setdefault: まだ設定されていない場合だけ設定する
        os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


def _parse_args(argv: list[str] | None) -> argparse.Namespace:
    """コマンドライン引数を解釈する。

    argparse は Python 標準のライブラリで、引数の定義を書くだけで、
    解釈・入力チェック・ヘルプ表示（--help）を自動でやってくれます。
    """
    p = argparse.ArgumentParser(
        prog="azure_updates_agent",
        description="Azure Updates の記事を期間指定で取得し、用途別に分類・要約して PowerPoint にまとめます。",
    )
    # 同時に指定できない引数のグループ（--period と --days はどちらか一方だけ）
    g = p.add_mutually_exclusive_group()
    g.add_argument("--period", choices=PRESETS, help="期間のプリセット（既定: last-week）")
    g.add_argument("--days", type=int, help="今日を含む直近 N 日間")
    # type=date.fromisoformat を指定すると、"2026-11-01" という文字列を date 型に変換してくれる
    # （形式が違えば、自動でエラーメッセージを出してくれる）
    p.add_argument("--from", dest="start", type=date.fromisoformat, help="開始日 YYYY-MM-DD（--to と併用）")
    p.add_argument("--to", dest="end", type=date.fromisoformat, help="終了日 YYYY-MM-DD（この日を含む）")
    p.add_argument("--date-field", choices=("created", "modified"), default="created",
                   help="期間の判定に使う日付。created=公開日（既定）、modified=公開日または更新日")
    p.add_argument("--tz", default="Asia/Tokyo", help="期間の日付を解釈するタイムゾーン（既定: Asia/Tokyo）")
    # action="store_true" … 指定されたら True、されなければ False になる「スイッチ」型の引数
    p.add_argument("--no-llm", action="store_true", help="AI を使わず、ルールベースの分類と本文冒頭で作成する")
    p.add_argument("--categories", type=Path, help="カテゴリ定義ファイル（既定: config/categories.json）")
    p.add_argument("-o", "--output", type=Path, help="出力する .pptx のパス（既定: output/ 配下）")
    p.add_argument("--upload", action="store_true",
                   help="作成した資料を Blob Storage にも保存する（.env の REPORT_STORAGE_ACCOUNT_URL を使用）")
    p.add_argument("-v", "--verbose", action="store_true", help="詳細なログを表示する")
    args = p.parse_args(argv)
    if (args.start or args.end) and (args.period or args.days):
        p.error("--from/--to は --period/--days と同時に指定できません")
    return args


def main(argv: list[str] | None = None) -> int:
    """プログラムの本体。戻り値は終了コード（0 = 成功、0 以外 = エラー）。"""
    # Windows のコンソールでも日本語が文字化けしないよう、出力を UTF-8 にする
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    args = _parse_args(argv)
    # ログの設定。-v のときは INFO 以上、通常は WARNING 以上だけを表示する
    logging.basicConfig(level=logging.INFO if args.verbose else logging.WARNING,
                        format="%(levelname)s %(name)s: %(message)s")
    # Azure SDK や httpx の通信ログは量が多いので抑える
    logging.getLogger("azure").setLevel(logging.WARNING)
    logging.getLogger("httpx").setLevel(logging.WARNING)
    _load_dotenv(PROJECT_ROOT / ".env")

    # ---- 期間を決める ----
    try:
        period = resolve_period(preset=args.period, days=args.days, start=args.start, end=args.end, tz_name=args.tz)
    except ValueError as e:
        print(f"エラー: {e}", file=sys.stderr)
        return 2

    # ---- 取得 → 分類・要約 → 資料作成（処理の本体は pipeline.py）----
    output_dir = PROJECT_ROOT / "output"
    try:
        result = generate_report(
            period, output_dir,
            date_field=args.date_field,
            use_llm=not args.no_llm,
            categories_path=args.categories,
            output_path=args.output,
            echo=print,   # 進み具合を画面に表示する
        )
    except ValueError as e:   # .env の設定漏れなど
        print(f"エラー: {e}", file=sys.stderr)
        return 2
    except PermissionError as e:
        # 同じ名前の資料を PowerPoint で開いたままだと、Windows ではファイルを上書きできない
        print(f"エラー: {e.filename} に書き込めません。PowerPoint でこの資料を開いている場合は閉じてから再実行するか、"
              "-o で別のファイル名を指定してください。", file=sys.stderr)
        return 1
    if result.used_llm and result.llm_count == 0:
        print("  警告: AI による処理がすべて失敗しました。-v を付けて原因を確認してください。", file=sys.stderr)

    print(f"資料を保存しました: {result.pptx_path}")
    print(f"データ（JSON）: {result.json_path}")

    # ---- （任意）Blob Storage にも保存 ----
    if args.upload:
        from .storage import upload_files   # Blob を使うときだけ読み込む
        urls = upload_files([result.pptx_path, result.json_path], prefix=f"manual/{period.start:%Y}")
        for url in urls:
            print(f"Blob に保存しました: {url}")
    return 0


# このファイルが直接実行されたときだけ main() を呼ぶ（他のファイルから import されたときは実行しない）。
# SystemExit に main() の戻り値を渡すと、それがプログラムの終了コードになります。
if __name__ == "__main__":
    raise SystemExit(main())

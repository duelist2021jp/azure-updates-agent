"""資料作成の一連の処理（取得 → 分類・要約 → 資料作成）をまとめたもの。

手元のコマンド（__main__.py）と Azure Functions（function_app.py）の両方から、この generate_report() を呼びます。
処理の本体を 1 か所にまとめておくことで、「手元では動くのに Azure では動かない」といった食い違いを防げます。
"""

from __future__ import annotations

import asyncio
import json
import logging
import os
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Callable

from .classify import FoundrySummarizer, apply_rules
from .fetch import fetch_updates
from .models import load_categories
from .period import Period
from .report import build_report

log = logging.getLogger(__name__)


@dataclass
class ReportResult:
    """generate_report() の結果。"""

    pptx_path: Path
    json_path: Path
    total: int            # 取得した記事数
    llm_count: int        # AI で分類・要約できた記事数
    used_llm: bool


def report_filename(period: Period) -> str:
    """資料のファイル名（拡張子なし）。例: Azure_Updates_20261101-20261130"""
    return f"Azure_Updates_{period.start:%Y%m%d}-{period.end:%Y%m%d}"


def generate_report(
    period: Period,
    output_dir: Path,
    *,
    date_field: str = "created",
    use_llm: bool = True,
    categories_path: Path | None = None,
    output_path: Path | None = None,
    echo: Callable[[str], None] = log.info,
) -> ReportResult:
    """期間内の記事から資料（.pptx）とデータ（.json）を作り、output_dir に保存する。

    echo: 進み具合のメッセージを出す関数。
          手元のコマンドでは print（画面に表示）、Azure Functions ではログ出力を渡します。
          このように「関数を引数として渡す」ことで、同じ処理を出力先だけ変えて使い回せます。
    """
    categories = load_categories(categories_path)

    # ---- 1. 記事を取得する（AI は使わない）----
    echo(f"対象期間: {period.label} {period.display()}")
    items = fetch_updates(period, date_field=date_field)
    echo(f"Azure Updates から {len(items)} 件を取得しました")

    # ---- 2. 分類・要約する ----
    overviews: dict[str, str] = {}
    model = os.environ.get("FOUNDRY_MODEL")
    used_llm = use_llm and bool(items)   # 記事が 0 件なら AI を呼ぶ必要はない
    if used_llm:
        summarizer = FoundrySummarizer(categories)   # 接続先が未設定なら ValueError
        echo(f"Microsoft Foundry（{model}）で分類・要約しています…")
        # asyncio.run(...): 非同期の関数（async def）を、普通の関数から実行するための入口
        asyncio.run(summarizer.run(items))
        overviews = summarizer.overviews
    else:
        apply_rules(items, categories)
    llm_count = sum(1 for i in items if i.summarized_by == "llm")
    if used_llm:
        echo(f"AI で処理: {llm_count} / {len(items)} 件")
        if llm_count == 0:
            log.warning("AI による処理がすべて失敗しました。資料はルールベースの結果で作成します。")

    # ---- 3. 資料を作る ----
    pptx_path = output_path or output_dir / f"{report_filename(period)}.pptx"
    build_report(items, period, categories, pptx_path, overviews=overviews, used_llm=used_llm,
                 model=model, date_field=date_field)

    # 同じ内容を JSON でも保存（他システムでの再利用・検証用）
    # with_suffix(".json") … ファイル名の拡張子だけを .json に変えたパス
    json_path = pptx_path.with_suffix(".json")
    payload = {
        "period": {"start": period.start.isoformat(), "end": period.end.isoformat(),
                   "tz": str(period.tz), "date_field": date_field},
        "category_overviews": overviews,
        # asdict でデータクラスを辞書に変換。datetime は JSON にできないので、文字列（ISO 形式）に直す。
        # {**辞書, キー: 値} は「辞書をコピーして一部のキーだけ上書きする」書き方です。
        "items": [{**asdict(i), "created": i.created.isoformat(), "modified": i.modified.isoformat()}
                  for i in items],
    }
    json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    return ReportResult(pptx_path, json_path, len(items), llm_count, used_llm)

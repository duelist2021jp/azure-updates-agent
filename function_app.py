"""Azure Functions のエントリポイント（Python v2 プログラミングモデル）。

ここには 3 つの関数（Function）があります。
  1. weekly_report  … タイマー: 毎週月曜 9:00（日本時間）に「先週分」を作成
  2. monthly_report … タイマー: 毎月 1 日 9:00（日本時間）に「先月分」を作成
  3. run_report     … HTTP: 動作確認や作り直しのために「今すぐ作成」する入口（関数キーが必要）

【学習ポイント】Python v2 プログラミングモデル
  関数の上に @app.timer_trigger(...) のような「デコレーター」を付けるだけで、
  その関数がいつ・何をきっかけに動くか（トリガー）を宣言できます。
  以前の v1 モデルのように、関数ごとに function.json を書く必要はありません。

【学習ポイント】タイマーのスケジュール（NCRONTAB 形式）
  "秒 分 時 日 月 曜日" の 6 項目で書きます。Azure Functions のタイマーは UTC で動きます。
    "0 0 0 * * 1" … 毎週月曜（1）の 0:00 UTC ＝ 日本時間の月曜 9:00
    "0 0 0 1 * *" … 毎月 1 日の 0:00 UTC   ＝ 日本時間の 1 日 9:00
  スケジュールはコードに直接書かず、アプリ設定（WEEKLY_SCHEDULE など）から読み込みます。
  "%WEEKLY_SCHEDULE%" のように % で囲むと、アプリ設定の値に置き換わる仕組みです。
  こうしておけば、スケジュールを変えるときに再デプロイが不要になります。
"""

from __future__ import annotations

import json
import logging
import tempfile
from datetime import date
from pathlib import Path

import azure.functions as func

from azure_updates_agent.period import Period, resolve_period
from azure_updates_agent.pipeline import generate_report
from azure_updates_agent.storage import upload_files

# Function App 全体を表すオブジェクト。このオブジェクトに関数を登録していく。
app = func.FunctionApp()

log = logging.getLogger("azure_updates_agent.function")

# Azure SDK と httpx は、通信のたびに HTTP ヘッダーなどの詳細を INFO レベルで出力する。
# Application Insights のログが埋もれてしまうため、警告（WARNING）以上だけを残すようにする。
for _noisy in ("azure", "httpx", "httpx2"):
    logging.getLogger(_noisy).setLevel(logging.WARNING)


def _run(period: Period, kind: str) -> dict:
    """資料を作成し、Blob Storage に保存する（3 つの関数で共通の処理）。

    kind: Blob 上の保存先フォルダ（weekly / monthly / manual）
    """
    # Azure Functions のサーバー上で書き込みできるのは一時フォルダだけなので、
    # tempfile.TemporaryDirectory() で一時フォルダを作り、そこに資料を作ってからアップロードする。
    # with ブロックを抜けると、一時フォルダは中身ごと自動で削除される。
    with tempfile.TemporaryDirectory() as tmp:
        result = generate_report(period, Path(tmp), echo=log.info)
        urls = upload_files([result.pptx_path, result.json_path], prefix=f"{kind}/{period.start:%Y}")

    summary = {
        "period": period.display(),
        "label": period.label,
        "total": result.total,
        "llm_count": result.llm_count,
        "blobs": urls,
    }
    log.info("資料の作成が完了しました: %s", summary)
    # AI がすべて失敗した場合は、資料は作れていても気づけるよう警告にしておく（Application Insights で検索できる）
    if result.used_llm and result.llm_count == 0:
        log.warning("AI による分類・要約がすべて失敗しました（ルールベースで作成）")
    return summary


# ------------------------------------------------------------------ 1. 週次（先週分）
# use_monitor=True … 実行予定を記録しておき、停止中に予定時刻を過ぎた場合は再開時に 1 回実行する
@app.timer_trigger(schedule="%WEEKLY_SCHEDULE%", arg_name="timer", run_on_startup=False, use_monitor=True)
def weekly_report(timer: func.TimerRequest) -> None:
    if timer.past_due:   # 予定時刻より遅れて起動した場合（ログに残すだけで、処理は続ける）
        log.warning("週次レポートの実行が予定時刻より遅れました")
    _run(resolve_period(preset="last-week"), "weekly")


# ------------------------------------------------------------------ 2. 月次（先月分）
@app.timer_trigger(schedule="%MONTHLY_SCHEDULE%", arg_name="timer", run_on_startup=False, use_monitor=True)
def monthly_report(timer: func.TimerRequest) -> None:
    if timer.past_due:
        log.warning("月次レポートの実行が予定時刻より遅れました")
    _run(resolve_period(preset="last-month"), "monthly")


# ------------------------------------------------------------------ 3. 今すぐ作成（HTTP）
# auth_level=FUNCTION … 呼び出しに「関数キー」が必要（URL を知っているだけでは実行できない）
#
# 呼び出し例:
#   POST https://<アプリ名>.azurewebsites.net/api/run?period=last-week&code=<関数キー>
#   POST https://<アプリ名>.azurewebsites.net/api/run?from=2026-11-01&to=2026-11-15&code=<関数キー>
@app.route(route="run", methods=["POST"], auth_level=func.AuthLevel.FUNCTION)
def run_report(req: func.HttpRequest) -> func.HttpResponse:
    params = req.params   # URL の ?以降のパラメータ（辞書のように使える）
    try:
        start, end = params.get("from"), params.get("to")
        if start or end:
            period = resolve_period(start=date.fromisoformat(start) if start else None,
                                    end=date.fromisoformat(end) if end else None)
        else:
            period = resolve_period(preset=params.get("period", "last-week"))
    except ValueError as e:   # 期間の指定が間違っている場合は 400（リクエストの誤り）を返す
        return func.HttpResponse(json.dumps({"error": str(e)}, ensure_ascii=False), status_code=400,
                                 mimetype="application/json")

    summary = _run(period, "manual")
    return func.HttpResponse(json.dumps(summary, ensure_ascii=False, indent=2), status_code=200,
                             mimetype="application/json")

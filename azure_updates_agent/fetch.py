"""Azure Updates の公式 API（OData）から期間内の記事を取得する。

ここでは AI を使いません。日付・リンク・製品カテゴリは、すべて API の値をそのまま使います。

【学習ポイント】OData（オーデータ）
  REST API で「絞り込み・並べ替え・ページ分割」を URL のパラメータで指定するための標準規格です。
  Microsoft の API でよく使われます。このファイルで使っているパラメータ:
    $filter  … 絞り込み条件（例: created ge 2026-11-01T00:00:00Z ＝ 公開日時が 11/1 以降）
               ge = 以上（greater or equal）、lt = 未満（less than）
    $orderby … 並べ替え（例: created desc ＝ 公開日時の新しい順）
    $top     … 取得件数（この API は 1 回 100 件まで）
    $skip    … 先頭から何件飛ばすか（ページ送りに使う）
    $count   … 条件に合う総件数も返してもらう
"""

from __future__ import annotations

import html
import re
import time
from datetime import datetime, timezone
from html.parser import HTMLParser

import httpx   # HTTP 通信のライブラリ（requests の後継的な存在。タイムアウトや再接続の扱いが丁寧）

from .models import UpdateItem
from .period import Period

API_URL = "https://www.microsoft.com/releasecommunications/api/v2/azure"
# 記事ページの URL。{id} の部分を、後で format(id=...) で記事 ID に置き換えます。
UPDATE_PAGE_URL = "https://azure.microsoft.com/updates?id={id}"
PAGE_SIZE = 100          # API の 1 回あたりの上限
MAX_ITEMS = 5000         # 想定外の大量取得を防ぐ上限（万一の無限ループ対策も兼ねる）


class _TextExtractor(HTMLParser):
    """説明文の HTML からテキストと最初の参考リンクを取り出す。

    Python 標準の HTMLParser を「継承」して、必要な処理だけを上書き（オーバーライド）しています。
    HTMLParser は HTML を先頭から読み進め、タグや文字を見つけるたびに handle_〜 メソッドを呼び出します。
    """

    def __init__(self) -> None:
        # super().__init__(...) で、親クラス（HTMLParser）の初期化処理を呼び出します。
        # convert_charrefs=True にすると、&amp; などの文字参照を自動で通常の文字に変換してくれます。
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []   # 取り出したテキストの断片
        self.links: list[str] = []   # 見つけたリンク（href）

    def handle_starttag(self, tag, attrs):
        """開始タグ（<p> や <a href="..."> など）を見つけたときに呼ばれる。"""
        # 段落や改行のタグは、テキスト上でも改行にする
        if tag in ("p", "br", "li", "div"):
            self.parts.append("\n")
        # <a href="..."> ならリンク先を記録する（attrs は [("href", "https://...")] のような形）
        if tag == "a":
            href = dict(attrs).get("href")
            if href and href.startswith("http"):
                self.links.append(href)

    def handle_data(self, data):
        """タグの間の文字（本文）を見つけたときに呼ばれる。"""
        self.parts.append(data)


def html_to_text(raw: str | None) -> tuple[str, str | None]:
    """HTML の説明文を、プレーンテキストと最初のリンクに分ける。

    戻り値は (テキスト, 最初のリンク) の「タプル」です。呼び出し側では
        text, link = html_to_text(...)
    のように 2 つの変数で受け取れます（アンパック代入）。
    """
    if not raw:
        return "", None
    parser = _TextExtractor()
    parser.feed(raw)   # HTML を読ませる（このとき handle_〜 が順に呼ばれる）

    # 断片をつなげ、特殊な空白（\xa0＝改行しないスペース、\u202f＝細いスペース）を普通のスペースにする
    text = html.unescape("".join(parser.parts)).replace("\xa0", " ").replace("\u202f", " ")
    # 正規表現（re）で余分な空白を整理する
    #   [ \t\r\f\v]+ … 改行以外の空白が 1 個以上続くところ → スペース 1 個に
    #   \s*\n\s*     … 改行の前後の空白 → 改行 1 個に
    text = re.sub(r"[ \t\r\f\v]+", " ", text)
    text = re.sub(r"\s*\n\s*", "\n", text).strip()
    return text, (parser.links[0] if parser.links else None)


def _parse_dt(value: str) -> datetime:
    """API の日時文字列を datetime に変換する。

    例: "2026-12-18T18:22:05.5770927Z"
    Python の fromisoformat は、小数点以下が 7 桁あると解釈できない（6 桁まで）ため、6 桁に切り詰めています。
    また末尾の "Z"（UTC を表す記号）を "+00:00" に置き換えてから解釈します。
    """
    # (\.\d{6})\d+ … 「. と数字 6 桁」の後に続く数字を、「. と数字 6 桁」だけに置き換える
    value = re.sub(r"(\.\d{6})\d+", r"\1", value.replace("Z", "+00:00"))
    dt = datetime.fromisoformat(value)
    # タイムゾーン情報が無い場合は UTC とみなす
    return dt if dt.tzinfo else dt.replace(tzinfo=timezone.utc)


def determine_status(title: str, status: str | None, tags: list[str]) -> str:
    """タイトルの先頭・タグ・API の status から、資料に表示する状態を決める。

    API の status 欄だけでは「提供終了」や「お知らせ」が空（None）になるため、
    タイトルの先頭（"Generally Available:"、"Retirement:" など）とタグを優先して判定します。
    判定の順番に意味があります（例: 提供終了の記事を GA と誤判定しないよう、最初に提供終了を調べる）。
    """
    # "Generally Available: XXX" → "generally available"（コロンが無ければ空文字）
    head = title.split(":", 1)[0].lower() if ":" in title else ""
    tag_set = {t.lower() for t in tags}
    if head.startswith("retire") or "retirements" in tag_set:
        return "提供終了"
    if head.startswith("generally available") or (status == "Launched" and "preview" not in head):
        return "GA"
    # "pulic" は API 側の実際の誤字（"Pulic Preview"）に対応するためのもの
    if "preview" in head or "pulic" in head or status == "In preview":
        return "プレビュー"
    if status == "In development":
        return "開発中"
    if head.startswith("announc") or "announcement" in tag_set:
        return "お知らせ"
    return "その他"


def _to_item(raw: dict) -> UpdateItem:
    """API の 1 件分（辞書）を UpdateItem に変換する。"""
    text, learn_more = html_to_text(raw.get("description"))
    # (raw.get("title") or "") … title が None の場合でも空文字として扱い、エラーを防ぐ
    title = (raw.get("title") or "").replace("\u202f", " ").strip()
    tags = raw.get("tags") or []
    return UpdateItem(
        id=str(raw["id"]),
        title=title,
        url=UPDATE_PAGE_URL.format(id=raw["id"]),
        status=determine_status(title, raw.get("status"), tags),
        created=_parse_dt(raw["created"]),
        modified=_parse_dt(raw.get("modified") or raw["created"]),
        description=text,
        azure_categories=raw.get("productCategories") or [],
        products=raw.get("products") or [],
        tags=tags,
        learn_more_url=learn_more,
    )


def _get_with_retry(client: httpx.Client, params: dict, retries: int = 4) -> dict:
    """API を呼び出し、一時的なエラーなら待ってから再試行する。

    待ち時間は 1 秒 → 2 秒 → 4 秒と倍々に増やします（指数バックオフ）。
    サーバーが混んでいるときに、すぐ再試行して負荷をかけ続けないための定石です。
    """
    for attempt in range(retries):
        try:
            resp = client.get(API_URL, params=params)
            # 429（リクエスト過多）や 5xx（サーバー側の一時的なエラー）は再試行の対象
            if resp.status_code in (429, 500, 502, 503, 504):
                raise httpx.HTTPStatusError("retryable", request=resp.request, response=resp)
            resp.raise_for_status()   # それ以外のエラー（404 など）は例外にする
            return resp.json()
        except (httpx.TransportError, httpx.HTTPStatusError):
            if attempt == retries - 1:   # 最後の試行でも失敗したら、例外をそのまま呼び出し元へ
                raise
            time.sleep(2 ** attempt)     # 2 の attempt 乗 秒待つ（1, 2, 4 秒）
    raise RuntimeError("unreachable")    # ここには来ない（型チェッカー向けの記述）


def fetch_updates(period: Period, date_field: str = "created") -> list[UpdateItem]:
    """期間内の記事をすべて取得する。

    date_field:
      "created"  … 期間内に新しく公開された記事（既定）
      "modified" … 期間内に公開または更新された記事（Preview→GA などの更新も拾う）
    """
    if date_field not in ("created", "modified"):
        raise ValueError("date_field は created か modified を指定してください")

    # OData の日時は "2026-11-01T00:00:00Z" の形式で書く
    start = period.start_utc.strftime("%Y-%m-%dT%H:%M:%SZ")
    end = period.end_utc_exclusive.strftime("%Y-%m-%dT%H:%M:%SZ")
    # 「開始以上 かつ 終了未満」で絞り込む
    flt = f"{date_field} ge {start} and {date_field} lt {end}"

    # 辞書（記事 ID → 記事）に入れることで、同じ記事が 2 回返ってきても 1 件にまとまる
    items: dict[str, UpdateItem] = {}
    skip = 0
    total = None
    headers = {"User-Agent": "azure-updates-report/0.1", "Accept": "application/json"}

    # with 文: ブロックを抜けるときに、通信の後片付け（接続のクローズ）を自動で行ってくれます。
    with httpx.Client(timeout=30.0, headers=headers, follow_redirects=True) as client:
        # ページ送り: 100 件ずつ取得し、取り切るまで繰り返す
        while True:
            params = {
                "$filter": flt,
                "$orderby": f"{date_field} desc",
                "$top": PAGE_SIZE,
                "$skip": skip,
                "$count": "true",
            }
            data = _get_with_retry(client, params)
            if total is None:
                total = data.get("@odata.count")   # 条件に合う総件数（1 回目の応答で取得）
            page = data.get("value", [])
            for raw in page:
                item = _to_item(raw)
                items[item.id] = item          # 同じ ID は 1 件にまとめる
            skip += len(page)
            # 終了条件: 100 件未満しか返らなかった（最後のページ）／上限に達した／総件数を取り終えた
            if len(page) < PAGE_SIZE or skip >= MAX_ITEMS or (total is not None and skip >= total):
                break

    # 新しい順に並べて返す
    # getattr(i, date_field) は i.created または i.modified を、文字列の名前で取り出す書き方です。
    # lambda は「その場で作る小さな関数」で、ここでは「並べ替えの基準」を指定しています。
    return sorted(items.values(), key=lambda i: getattr(i, date_field), reverse=True)

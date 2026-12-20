"""分類と要約。

このファイルには 2 種類の方法があります。
  1. ルールベース（AI を使わない予備の方法）
     Azure Updates の productCategories（Azure 側の製品分類）を、categories.json の対応表で振り分けます。
  2. Foundry のエージェント（AI を使う本来の方法）
     カテゴリの最終判断と日本語の要約を、決められた JSON 形式で返させます。
       - カテゴリは定義済みの一覧からしか選べないよう、出力の形式（スキーマ）で固定する
       - 記事 ID・日付・リンクはモデルに書かせない（プログラム側の値を使う）
       - AI が失敗した記事は、ルールベースの結果で補う

【学習ポイント】async / await（非同期処理）
  AI の呼び出しは 1 回に数秒〜数十秒かかります。1 件ずつ順番に待つと時間がかかるため、
  async/await を使って「複数の問い合わせを同時に投げて、まとめて結果を待つ」ようにしています。
    async def … 非同期の関数を定義する（呼び出すと、すぐには実行されず「処理の予約」が返る）
    await     … 非同期の処理が終わるまで待つ（待っている間、他の処理を進められる）
"""

from __future__ import annotations

import asyncio
import json
import logging
import os
import re
from collections import defaultdict
from typing import Literal

# Pydantic: データの「型」を定義して、検証（バリデーション）や JSON との変換を行うライブラリ。
# ここでは「AI に返してほしい JSON の形」を定義するために使います。
from pydantic import BaseModel, Field, create_model

from .models import Category, UpdateItem

# ログ出力用のロガー。__name__ はこのモジュール名（azure_updates_agent.classify）になります。
log = logging.getLogger(__name__)

BATCH_SIZE = 10          # 1 回の問い合わせで AI に渡す記事数
CONCURRENCY = 4          # 同時に投げる問い合わせの数（多すぎると API の利用上限に当たりやすい）
MAX_DESC_CHARS = 1500    # AI に渡す本文の最大文字数（長すぎる記事でコストが膨らむのを防ぐ）
MAX_SUMMARY_CHARS = 160  # 要約の目安の文字数（資料の表に収まる長さ）
RETRY_ROUNDS = 2         # AI の回答から漏れた記事を問い合わせ直す回数
RETRY_BATCH_SIZE = 5     # 再試行のときの 1 回あたりの記事数（漏れにくいよう小さめにする）


# ================================================================ ルールベース（AI を使わない方法）

def classify_by_rule(item: UpdateItem, categories: list[Category]) -> str:
    """productCategories に最初に一致したカテゴリを返す（categories.json の上にあるものが優先）。"""
    # 大文字・小文字の違いで一致しないことがないよう、すべて小文字にそろえて比べる
    item_cats = {c.lower() for c in item.azure_categories}
    for cat in categories:
        # any(...) は「1 つでも True があれば True」を返す組み込み関数
        if any(a.lower() in item_cats for a in cat.azure_categories):
            return cat.name
    return "Other"


def fallback_summary(item: UpdateItem) -> str:
    """AI を使わない場合の要約: 本文の冒頭（英語のまま）を 200 字程度で切り出す。"""
    text = item.description.replace("\n", " ").strip()
    if len(text) <= 200:
        return text
    cut = text[:200]   # 文字列のスライス: 先頭から 200 文字
    # rfind は「後ろから探して最初に見つかった位置」を返す（見つからなければ -1）
    # 文の途中で切れないよう、200 字以内で最後の「. 」か「。」までにする
    end = max(cut.rfind(". "), cut.rfind("。"))
    # 区切りが前すぎる（80 字以内）場合は、文の途中で切って「…」を付ける
    return (cut[: end + 1] if end > 80 else cut.rstrip() + "…")


# re.compile で正規表現を「事前にコンパイル」しておくと、繰り返し使うときに速くなります。
# ^ … 先頭、\s* … 空白 0 個以上、( A | B | ... ) … いずれかに一致、re.IGNORECASE … 大文字小文字を区別しない
_STATUS_PREFIX = re.compile(
    r"^\s*(generally available|public preview|pulic preview|private preview|limited preview|preview|"
    r"retirement|launched|announcing|in development)\s*:\s*", re.IGNORECASE)


def strip_status_prefix(title: str) -> str:
    """「Generally Available: 〜」の接頭辞を除く（状態は別の欄に表示するため）。"""
    # 置き換えた結果が空になってしまう場合は、元のタイトルを返す
    return _STATUS_PREFIX.sub("", title, count=1) or title


def apply_rules(items: list[UpdateItem], categories: list[Category]) -> None:
    """全記事にルールベースの分類・見出し・要約を設定する。

    戻り値は None です。引数で受け取った items の中身（各 UpdateItem）を直接書き換えます。
    """
    for item in items:
        item.category = classify_by_rule(item, categories)
        item.title_ja = strip_status_prefix(item.title)
        item.summary_ja = fallback_summary(item)
        item.summarized_by = "rule"


# ================================================================ Foundry エージェント（AI を使う方法）

def _instructions(categories: list[Category]) -> str:
    """エージェントへの指示文（システムプロンプト）を作る。

    カテゴリの一覧は categories.json から差し込むので、カテゴリを変えても指示文を書き直す必要はありません。
    AI の振る舞いを調整したいときは、主にこの文章を編集します。
    """
    cat_lines = "\n".join(f"- {c.name}: {c.description}" for c in categories)
    # f"""...""" は複数行の f 文字列。{cat_lines} などの部分に変数の値が入ります。
    return f"""あなたは Microsoft Azure の技術動向をまとめるアナリストです。
入力として Azure Updates の記事（JSON 配列）が渡されます。各記事について次を行ってください。

1. category: 記事の主な用途を、次のカテゴリから 1 つだけ選ぶ。
{cat_lines}
   - azure_categories（Azure 側の分類）は参考情報。製品名と本文から「その機能が主に何の用途か」で判断する。
     例: データベースのネットワーク機能 → 主役の製品が DB なら Database、ネットワーク製品そのものなら Network。
2. title_ja: 記事タイトルを自然な日本語にした短い見出し（50 字以内）。製品名・機能名は英語表記のまま残す。
   「一般提供」「プレビュー」「提供終了」などの状態は見出しに含めない（資料では別の欄に表示される）。
     良い例: 「Microsoft Foundry の Agent insights」「Azure Functions OpenAI 拡張機能のサポート」
     悪い例: 「Microsoft Foundry の Agent insights が一般提供」「〜がプレビュー」「〜の提供終了」
3. summary_ja: 本文の要点を日本語で 2 文以内・{MAX_SUMMARY_CHARS} 字以内にまとめる。
   「何ができるようになったか」「利用者にとっての効果」を優先し、提供終了の場合は終了日と移行先を必ず書く。

厳守事項:
- 本文に書かれていない事実（日付、リージョン、価格、数値など）を推測で追加しない。
- 入力されたすべての記事について、同じ id で 1 件ずつ結果を返す。
"""


def _make_schemas(categories: list[Category]):
    """AI に返させる JSON の形（スキーマ）を、カテゴリ一覧に合わせて動的に作る。

    普通は class ItemResult(BaseModel): ... と書いてモデルを定義しますが、
    ここでは「category に入れてよい値」が categories.json の内容によって変わるため、
    create_model を使って実行時にモデルを組み立てています。

    Literal["AI", "Compute", ...] は「この中のどれかの文字列しか許さない」という型です。
    これを出力スキーマとして渡すと、モデルは一覧にないカテゴリ名を返せなくなります。
    """
    names = tuple(c.name for c in categories)
    # 1 記事分の結果: {"id": ..., "category": ..., "title_ja": ..., "summary_ja": ...}
    item_model = create_model(
        "ItemResult",
        id=(str, Field(description="入力記事の id をそのまま返す")),
        category=(Literal[names], Field(description="カテゴリ名")),          # type: ignore[valid-type]
        title_ja=(str, Field(description="日本語の見出し")),
        summary_ja=(str, Field(description="日本語の要約")),
    )
    # 1 回の問い合わせの結果: {"items": [ItemResult, ItemResult, ...]}
    batch_model = create_model("BatchResult", items=(list[item_model], ...))  # type: ignore[valid-type]
    return batch_model


# カテゴリごとの動向（資料の「今期の動向」欄）の出力形式。
# こちらは形が固定なので、普通のクラスとして定義しています。
class CategoryOverview(BaseModel):
    category: str
    overview: str = Field(description="そのカテゴリの今期の動向（日本語 2 文以内・100 字以内）")


class OverviewResult(BaseModel):
    overviews: list[CategoryOverview]


def _item_payload(item: UpdateItem) -> dict:
    """AI に渡す 1 記事分の情報。

    日付や URL は分類・要約に不要なので、あえて渡していません。
    渡さなければ、AI が日付やリンクを書き換えてしまう心配もありません。
    """
    return {
        "id": item.id,
        "title": item.title,
        "status": item.status,
        "products": item.products,
        "azure_categories": item.azure_categories,
        "description": item.description[:MAX_DESC_CHARS],
    }


def _clip(text: str, limit: int) -> str:
    """空白を整え、limit 文字を超える場合は切り詰める（資料からはみ出さないための保険）。

    AI は指示した文字数を少し超えることがあるため、プログラム側でも長さをそろえます。
    文の途中で切れると読みにくいので、limit 以内に「。」があればそこで切り、
    無い場合だけ文の途中で切って「…」を付けます。
    """
    text = re.sub(r"\s+", " ", text).strip()
    if len(text) <= limit:
        return text
    end = text.rfind("。", 0, limit)   # limit 文字目より前で、最後の「。」の位置
    if end >= limit // 2:              # 半分以上の長さが残るなら、文の区切りで切る
        return text[: end + 1]
    return text[: limit - 1].rstrip() + "…"


class FoundrySummarizer:
    """Microsoft Foundry 上のモデルで分類・要約するエージェント（Microsoft Agent Framework 使用）。

    使い方:
        summarizer = FoundrySummarizer(categories)
        await summarizer.run(items)      # items の各記事に、分類・見出し・要約が書き込まれる
        summarizer.overviews             # カテゴリごとの動向（辞書）
    """

    def __init__(self, categories: list[Category], project_endpoint: str | None = None, model: str | None = None):
        self.categories = categories
        # 引数で渡されなければ、環境変数（.env で設定）から読む
        self.project_endpoint = project_endpoint or os.environ.get("FOUNDRY_PROJECT_ENDPOINT")
        self.model = model or os.environ.get("FOUNDRY_MODEL")
        if not self.project_endpoint or not self.model:
            raise ValueError(
                "Foundry の接続先が未設定です。.env に FOUNDRY_PROJECT_ENDPOINT と FOUNDRY_MODEL を設定するか、"
                "--no-llm を付けて AI を使わずに実行してください。"
            )
        self.batch_schema = _make_schemas(categories)
        self.overviews: dict[str, str] = {}

    async def run(self, items: list[UpdateItem]) -> None:
        """全記事を分類・要約する。"""
        # 先にルールベースの結果を入れておき、AI の結果で上書きする。
        # こうしておけば、AI が失敗した記事にも最低限の内容が必ず入る。
        apply_rules(items, self.categories)
        if not items:
            return

        # ライブラリの読み込みをここ（関数の中）で行うのは、--no-llm で実行するときに
        # 重い AI 関連ライブラリを読み込まずに済ませるためです。
        from agent_framework import Agent
        from agent_framework.foundry import FoundryChatClient
        from azure.identity.aio import DefaultAzureCredential

        # DefaultAzureCredential: Azure の認証情報を、環境に応じて自動で探してくれる仕組み。
        #   手元の PC … az login のログイン情報を使う
        #   Azure 上（Functions など）… マネージド ID を使う
        # そのため、コードを変えずに手元でも Azure 上でも動きます。キーをコードに書く必要もありません。
        # 「async with」は、非同期版の with 文です（終了時に認証情報の後片付けをしてくれる）。
        async with DefaultAzureCredential() as credential:
            # Foundry のプロジェクトとモデルに接続するクライアント
            client = FoundryChatClient(
                project_endpoint=self.project_endpoint, model=self.model, credential=credential
            )
            # エージェント本体。instructions（指示文）を持ち、run() で問い合わせる
            agent = Agent(
                client=client,
                name="AzureUpdatesClassifier",
                instructions=_instructions(self.categories),
            )
            by_id = {i.id: i for i in items}   # 記事 ID から記事を引ける辞書（辞書内包表記）
            # 記事を 10 件ずつのかたまり（バッチ）に分ける。range(0, 全件数, 10) → 0, 10, 20, ...
            batches = [items[k : k + BATCH_SIZE] for k in range(0, len(items), BATCH_SIZE)]
            # セマフォ: 同時に実行できる数を制限する仕組み（ここでは同時 4 つまで）
            sem = asyncio.Semaphore(CONCURRENCY)

            # 関数の中で定義した関数（内部関数）。外側の変数（agent、by_id など）をそのまま使えます。
            async def run_batch(n: int, batch: list[UpdateItem]) -> int:
                """1 バッチ分を AI に問い合わせ、結果を記事に書き込む。戻り値は成功した件数。"""
                async with sem:   # 同時実行数が上限に達していれば、空くまでここで待つ
                    # ensure_ascii=False で、日本語などを \uXXXX に変換せずそのまま JSON にする
                    prompt = json.dumps([_item_payload(i) for i in batch], ensure_ascii=False)
                    try:
                        # response_format に Pydantic のモデルを渡すと、その形の JSON で回答させられる
                        # （構造化出力）。結果は resp.value に、Python のオブジェクトとして入る。
                        resp = await agent.run(prompt, options={"response_format": self.batch_schema})
                        result = resp.value
                    except Exception as e:  # noqa: BLE001 - 1 バッチの失敗で全体を止めない
                        log.warning("バッチ %d の要約に失敗しました（ルールベースで代替）: %s", n + 1, e)
                        return 0
                    if result is None:
                        log.warning("バッチ %d: 応答を JSON として解釈できませんでした（ルールベースで代替）", n + 1)
                        return 0

                    # AI の回答を検証しながら書き込む
                    ok = 0
                    expected = {i.id for i in batch}
                    for r in result.items:
                        if r.id not in expected:      # 入力にない ID（AI の書き間違い）は捨てる
                            continue
                        item = by_id[r.id]
                        item.category = r.category    # スキーマで一覧の値に限定済み
                        item.title_ja = _clip(r.title_ja, 80) or item.title
                        item.summary_ja = _clip(r.summary_ja, MAX_SUMMARY_CHARS + 20) or item.summary_ja
                        item.summarized_by = "llm"
                        ok += 1
                    if ok < len(batch):
                        log.warning("バッチ %d: %d 件中 %d 件のみ結果が返りました", n + 1, len(batch), ok)
                    return ok

            # asyncio.gather: 複数の非同期処理をまとめて開始し、すべて終わるまで待つ。
            # 戻り値は、各 run_batch の戻り値（成功件数）のリスト。
            # enumerate(batches) は (0, バッチ1), (1, バッチ2), ... のように番号付きで取り出す関数。
            # 「*(...)」はリストの中身を、個別の引数として展開して渡す書き方です。
            done = await asyncio.gather(*(run_batch(n, b) for n, b in enumerate(batches)))
            log.info("AI による分類・要約: %d / %d 件", sum(done), len(items))

            # ---- 再試行 ----
            # AI はまれに、渡した記事の一部を回答から落としたり、一時的なエラーで失敗したりします。
            # まだ AI で処理できていない記事だけを集め、小さめのバッチ（5 件ずつ）でもう一度問い合わせます。
            for attempt in range(1, RETRY_ROUNDS + 1):
                missing = [i for i in items if i.summarized_by != "llm"]
                if not missing:
                    break
                log.info("再試行 %d 回目: %d 件", attempt, len(missing))
                retry_batches = [missing[k : k + RETRY_BATCH_SIZE] for k in range(0, len(missing), RETRY_BATCH_SIZE)]
                # バッチ番号は 1000 番台にして、ログで再試行分だと分かるようにする
                await asyncio.gather(*(run_batch(1000 * attempt + n, b) for n, b in enumerate(retry_batches)))

            # 全記事の分類が終わってから、カテゴリごとの動向を作る
            self.overviews = await self._overviews(agent, items)

    async def _overviews(self, agent, items: list[UpdateItem]) -> dict[str, str]:
        """カテゴリごとの「今期の動向」を、AI に 1 回で作らせる。"""
        # defaultdict(list): 存在しないキーにアクセスすると、自動で空のリストを用意してくれる辞書
        grouped: dict[str, list[str]] = defaultdict(list)
        for i in items:
            grouped[i.category].append(f"[{i.status}] {i.title_ja}")
        prompt = (
            "次はカテゴリごとの今期の Azure アップデート一覧です。カテゴリごとに、どんな動きがあったかを"
            "日本語 2 文以内・100 字以内で概観してください。製品名を列挙するのではなく、"
            "どんな方向の強化が多かったかを書いてください。一覧にない事実は書かないでください。\n\n"
            + json.dumps(grouped, ensure_ascii=False)
        )
        try:
            resp = await agent.run(prompt, options={"response_format": OverviewResult})
            if resp.value:
                # 実在するカテゴリの分だけを採用する
                return {o.category: _clip(o.overview, 140) for o in resp.value.overviews if o.category in grouped}
        except Exception as e:  # noqa: BLE001
            log.warning("カテゴリ概観の作成に失敗しました: %s", e)
        return {}   # 失敗した場合は空（資料では「今期の動向」欄が表示されないだけ）

"""データモデルとカテゴリ定義の読み込み。

このファイルでは、プログラム全体で受け渡す「データの入れ物」を定義します。
  - Category   : 用途別カテゴリ（AI、Compute など）1 つ分の定義
  - UpdateItem : Azure Updates の記事 1 件分のデータ

【学習ポイント】dataclass（データクラス）
  クラスの上に @dataclass と書くと、Python が __init__（コンストラクタ）などを自動で作ってくれます。
  「値をまとめて持つだけのクラス」を短く書けるので、データの入れ物によく使われます。
"""

# 型ヒント（str | None など）を、古い Python でも文字列として扱えるようにするおまじない。
# Python 3.10 以降では必須ではありませんが、付けておくと書き方の自由度が上がります。
from __future__ import annotations

import json
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

# カテゴリ定義ファイルの既定の場所。
# __file__ は「このファイル自身のパス」です。
#   .resolve()  … 絶対パスに変換
#   .parent     … 1 つ上のフォルダ（azure_updates_agent/）
#   .parent     … さらに 1 つ上（プロジェクトのルート）
# Path 同士は「/」演算子でつなげられます（OS ごとの区切り文字の違いを気にしなくてよい）。
DEFAULT_CATEGORIES_PATH = Path(__file__).resolve().parent.parent / "config" / "categories.json"


# frozen=True にすると、作った後に値を変更できない（イミュータブル）オブジェクトになります。
# カテゴリ定義は実行中に変わらないので、誤って書き換えるのを防ぐ目的で付けています。
@dataclass(frozen=True)
class Category:
    name: str                          # 資料に表示するカテゴリ名（例: "AI"）
    description: str                   # AI に渡す分類の判断基準
    color: str                         # スライド上の識別色（16 進、例: "7B3FE4"）
    azure_categories: tuple[str, ...]  # Azure 側の productCategories との対応（AI を使わないときに使用）
    # ※ tuple[str, ...] は「str が任意個並んだタプル」という意味の型ヒントです。
    #   frozen なクラスでは、中身を変更できない tuple を使うのが自然です。


def load_categories(path: Path | None = None) -> list[Category]:
    """categories.json を読み込み、Category のリストにして返す。

    引数 path を省略すると、既定の config/categories.json を読みます。
    """
    # (path or DEFAULT_CATEGORIES_PATH) は「path が None なら既定値を使う」という Python の定番の書き方です。
    data = json.loads((path or DEFAULT_CATEGORIES_PATH).read_text(encoding="utf-8"))

    # リスト内包表記: [式 for 要素 in リスト] で、新しいリストを 1 行で作れます。
    # c.get("キー", 既定値) は、キーが無いときに既定値を返す辞書のメソッドです。
    cats = [
        Category(
            name=c["name"],
            description=c.get("description", ""),
            color=c.get("color", "64748B").lstrip("#"),   # "#" 付きで書かれても動くように除去
            azure_categories=tuple(c.get("azure_categories", [])),
        )
        for c in data["categories"]
    ]
    if not cats:
        raise ValueError("categories.json にカテゴリが 1 つも定義されていません")

    # どのカテゴリにも当てはまらない記事の受け皿として "Other" は必ず必要なので、無ければ追加します。
    # {c.name for c in cats} は「集合内包表記」で、名前の集合（set）を作っています。
    if "Other" not in {c.name for c in cats}:
        cats.append(Category("Other", "上記のいずれにも当てはまらないもの", "64748B", ()))
    return cats


# こちらは frozen を付けていません。分類・要約の結果（category など）を後から書き込むためです。
@dataclass
class UpdateItem:
    """Azure Updates の 1 件。日付・リンクなどの事実はすべてフィードの値をそのまま保持する。"""

    # ---- API から取得した値（プログラムがそのまま転記する「事実」）----
    id: str
    title: str
    url: str
    status: str               # GA / プレビュー / 提供終了 / 開発中 / その他（プログラムで判定）
    created: datetime         # 公開日時（UTC）
    modified: datetime        # 最終更新日時（UTC）
    description: str          # HTML を除いた本文
    # リストのような「変更できる値」を既定値にするときは、field(default_factory=list) と書きます。
    # 単に = [] と書くと、すべてのインスタンスで同じリストを共有してしまう（Python のよくある落とし穴）ため、
    # dataclass ではエラーになります。
    azure_categories: list[str] = field(default_factory=list)
    products: list[str] = field(default_factory=list)
    tags: list[str] = field(default_factory=list)
    learn_more_url: str | None = None   # 本文中の「Learn more」リンク（無い記事もある）

    # ---- 以下は分類・要約の結果（後から書き込まれる）----
    category: str = "Other"
    title_ja: str = ""
    summary_ja: str = ""
    summarized_by: str = "rule"   # "llm"（AI で処理）または "rule"（ルールベースで処理）

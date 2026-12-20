"""分類・要約済みの記事から PowerPoint 資料を作る（python-pptx）。

資料の構成:
  1. 表紙
  2. サマリー（数値カード ＋ カテゴリ別件数の横棒グラフ）
  3. カテゴリ別の詳細（今期の動向 ＋ 公開日・状態・内容・出典の表）
  4. この資料について

【学習ポイント】python-pptx の基本的な構造
  Presentation（資料全体）
   └ Slide（スライド）
      └ Shape（図形・テキストボックス・表・グラフなど）
         └ TextFrame（文字を入れる枠）
            └ Paragraph（段落）
               └ Run（同じ書式の文字のかたまり。1 つの段落に複数入れて、太字と通常の文字を混ぜられる）

  位置や大きさは、Inches(インチ) や Pt(ポイント) で指定します。
  内部では EMU という単位（1 インチ = 914,400 EMU）で管理されていて、Inches() はその変換をしてくれます。
"""

from __future__ import annotations

from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from .models import Category, UpdateItem
from .period import Period

# ================================================================ デザイン定義
# 色やフォントを定数にまとめておくと、デザインを変えたいときにここだけ直せば済みます。

LATIN_FONT = "Segoe UI"     # 英数字用のフォント
EA_FONT = "Meiryo UI"       # 日本語用のフォント（EA = East Asian、東アジアの文字）

# 色は 16 進数の RGB（赤・緑・青を 00〜FF で表す）。例: "FFFFFF" = 白
NAVY = "0B1F3A"     # 表紙の背景、見出し
TEXT = "1F2937"     # 本文
MUTED = "64748B"    # 補足（ページ番号、注記など）
PANEL = "F1F5F9"    # カードやパネルの背景
LINE = "E2E8F0"     # 罫線
WHITE = "FFFFFF"
ACCENT = "0078D4"   # 強調（合計件数、リンク）

# 状態ごとの文字色（資料全体で統一）
STATUS_COLORS = {
    "GA": "15803D",          # 緑
    "プレビュー": "B45309",   # 琥珀
    "提供終了": "B91C1C",     # 赤
    "お知らせ": "0369A1",     # 青
    "開発中": "6D28D9",       # 紫
    "その他": "64748B",       # 灰
}
# カテゴリ内で記事を並べる順番（GA を先頭に）
STATUS_ORDER = ["GA", "プレビュー", "提供終了", "お知らせ", "開発中", "その他"]

# スライドの大きさ（16:9 のワイド画面）と余白
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN = Inches(0.6)
CONTENT_W = SLIDE_W - 2 * MARGIN   # 左右の余白を除いた、内容を置ける幅

ROWS_PER_PAGE = 4            # 詳細表の 1 ページあたりの件数
ROWS_FIRST_PAGE = 3          # カテゴリ概観を載せる 1 ページ目の件数（概観の分だけ表が狭くなるため）


# ================================================================ 小さな部品（ヘルパー関数）
# 関数名の先頭の「_」は、「このファイルの中だけで使う関数」という Python の慣習的な目印です。

def _rgb(hex_: str) -> RGBColor:
    """"0B1F3A" のような 16 進の文字列を、python-pptx の色オブジェクトに変換する。"""
    return RGBColor.from_string(hex_)


def _font(run, size: float, *, bold: bool = False, color: str = TEXT, italic: bool = False) -> None:
    """文字（Run）の書式を設定する。"""
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = _rgb(color)
    f.name = LATIN_FONT   # ← python-pptx の font.name は「英数字用」のフォントしか設定できない

    # 日本語用のフォントは python-pptx に設定用の機能が無いため、
    # PowerPoint ファイルの中身（XML）を直接操作して設定しています。
    #   <a:rPr>                         … 文字の書式
    #     <a:ea typeface="Meiryo UI"/>  … 東アジアの文字のフォント
    #     <a:cs typeface="Meiryo UI"/>  … 複雑な文字体系のフォント
    # qn("a:ea") は、名前空間付きの正式なタグ名に変換する python-pptx の関数です。
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag), {})
            rpr.append(el)
        el.set("typeface", EA_FONT)


def _textbox(slide, x, y, w, h, *, anchor=MSO_ANCHOR.TOP, wrap=True, name: str | None = None):
    """テキストボックスを追加し、その TextFrame（文字を入れる枠）を返す。

    x, y は左上の位置、w, h は幅と高さ。
    内側の余白を 0 にしているので、他の図形と左端をそろえやすくなります。
    """
    tb = slide.shapes.add_textbox(x, y, w, h)
    if name:
        tb.name = name   # PowerPoint の「選択ウィンドウ」に表示される名前（編集時に見分けやすくなる）
    tf = tb.text_frame
    tf.word_wrap = wrap            # 枠の幅で折り返す
    tf.vertical_anchor = anchor    # 縦方向の位置（上ぞろえ・中央ぞろえなど）
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    return tf


def _add_run(paragraph, text: str, size: float, **kw):
    """段落に文字を追加し、書式を設定する。

    **kw は「残りの名前付き引数をすべて辞書で受け取る」書き方です。
    受け取った bold=True や color="..." を、そのまま _font に渡しています。
    """
    run = paragraph.add_run()
    run.text = text
    _font(run, size, **kw)
    return run


def _fill(shape, hex_: str) -> None:
    """図形を単色で塗りつぶし、枠線と影を消す。"""
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(hex_)
    shape.line.fill.background()      # 枠線を「なし」に
    shape.shadow.inherit = False      # 既定の影を消す


def _background(slide, hex_: str) -> None:
    """スライドの背景色を設定する。"""
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = _rgb(hex_)


def _chip(slide, x, y, text: str, color: str, *, size: float = 12, name: str = "Category chip") -> Emu:
    """角丸のラベル（カテゴリ表示に使う、資料全体で共通のモチーフ）を置く。戻り値はラベルの幅。

    幅は文字数からおおよそ計算しています（日本語は英字の約 1.8 倍の幅として計算）。
    """
    width = Inches(0.35 + 0.115 * len(text) * (1.0 if text.isascii() else 1.8))
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, width, Inches(0.38))
    shape.name = name
    shape.adjustments[0] = 0.5   # 角の丸み（0〜0.5。0.5 で両端が半円になる）
    _fill(shape, color)
    tf = shape.text_frame
    tf.margin_left = tf.margin_right = Inches(0.12)
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _add_run(p, text, size, bold=True, color=WHITE)
    return width


def _jst(dt: datetime, period: Period) -> datetime:
    """UTC の日時を、期間のタイムゾーン（既定は日本時間）に変換する。"""
    return dt.astimezone(period.tz)


# ================================================================ 資料の組み立て

class ReportBuilder:
    """スライドを 1 枚ずつ追加して資料を組み立てるクラス。"""

    def __init__(self, period: Period, categories: list[Category], date_field: str = "created"):
        self.period = period
        self.categories = categories
        self.cat_color = {c.name: c.color for c in categories}   # カテゴリ名 → 色
        self.date_field = date_field
        self.prs = Presentation()          # 新しい空の資料
        self.prs.slide_width = SLIDE_W
        self.prs.slide_height = SLIDE_H
        # 既定のテンプレートの 7 番目（インデックス 6）が「白紙」のレイアウト。
        # すべての図形を自分で配置するため、白紙から作っています。
        self._blank = self.prs.slide_layouts[6]
        self.generated_at = datetime.now(period.tz)

    # ---------------------------------------------------------------- 共通部品
    def _new_slide(self, *, dark: bool = False):
        """白紙のスライドを追加する。dark=True なら紺色の背景（表紙用）。"""
        slide = self.prs.slides.add_slide(self._blank)
        _background(slide, NAVY if dark else WHITE)
        return slide

    def _title(self, slide, text: str, *, size: float = 30) -> None:
        """スライドのタイトル（どのスライドでも同じ位置・大きさにそろえる）。"""
        tf = _textbox(slide, MARGIN, Inches(0.45), CONTENT_W, Inches(0.7), anchor=MSO_ANCHOR.MIDDLE, name="Title")
        _add_run(tf.paragraphs[0], text, size, bold=True, color=NAVY)

    def _footer(self, slide) -> None:
        """フッター（左に資料名と期間、右にページ番号）。"""
        n = len(self.prs.slides)   # 今追加したスライドが何枚目か ＝ ページ番号
        tf = _textbox(slide, MARGIN, SLIDE_H - Inches(0.45), CONTENT_W, Inches(0.25), name="Footer")
        p = tf.paragraphs[0]
        _add_run(p, f"Azure アップデート レポート｜{self.period.display()}", 10, color=MUTED)
        tf2 = _textbox(slide, SLIDE_W - MARGIN - Inches(1), SLIDE_H - Inches(0.45), Inches(1), Inches(0.25),
                       name="Page number")
        p2 = tf2.paragraphs[0]
        p2.alignment = PP_ALIGN.RIGHT
        _add_run(p2, str(n), 10, color=MUTED)

    # ---------------------------------------------------------------- 1. 表紙
    def add_cover(self, total: int) -> None:
        s = self._new_slide(dark=True)
        tf = _textbox(s, Inches(0.9), Inches(1.9), Inches(11.5), Inches(0.4), name="Kicker")
        _add_run(tf.paragraphs[0], "AZURE UPDATES REPORT", 14, bold=True, color="7DC4FF")
        tf = _textbox(s, Inches(0.9), Inches(2.4), Inches(11.5), Inches(1.1), name="Title")
        _add_run(tf.paragraphs[0], "Azure アップデート レポート", 44, bold=True, color=WHITE)
        tf = _textbox(s, Inches(0.9), Inches(3.65), Inches(11.5), Inches(0.6), name="Subtitle")
        _add_run(tf.paragraphs[0], f"{self.period.label}　{self.period.display()}", 24, color="CBD5E1")

        # 下段に 3 つの情報（対象記事数・作成日・出典）を横に並べる
        stats = [("対象記事", f"{total} 件"), ("作成日", f"{self.generated_at:%Y/%m/%d}"),
                 ("出典", "Azure Updates（公式）")]
        x = Inches(0.9)
        for label, value in stats:   # タプルのリストを、(label, value) に分解しながら繰り返す
            tf = _textbox(s, x, Inches(5.2), Inches(3.4), Inches(0.9), name=f"Meta {label}")
            _add_run(tf.paragraphs[0], label, 12, color="94A3B8")
            p = tf.add_paragraph()   # 2 段落目（改行して値を表示）
            _add_run(p, value, 18, bold=True, color=WHITE)
            x += Inches(3.6)         # 次の項目は右へずらす

    # ---------------------------------------------------------------- 2. サマリー
    def add_summary(self, items: list[UpdateItem]) -> None:
        s = self._new_slide()
        total = len(items)
        # 「条件式 if 条件 else 別の式」は 1 行で書ける if 文（三項演算子）
        self._title(s, f"サマリー：{total} 件のアップデート" if total else "サマリー：対象期間のアップデートはありません")
        # Counter: 要素ごとの出現回数を数えてくれる辞書。例: {"GA": 86, "プレビュー": 137, ...}
        status_count = Counter(i.status for i in items)

        # ---- 左側: 数値カード（2 列 × 2 段）----
        cards = [("合計", total, ACCENT)] + [(st, status_count.get(st, 0), STATUS_COLORS[st])
                                            for st in ("GA", "プレビュー", "提供終了")]
        card_w, card_h, gap = Inches(2.35), Inches(1.75), Inches(0.3)
        top = Inches(1.6)
        for idx, (label, value, color) in enumerate(cards):
            # idx % 2 … 0,1,0,1（列）／ idx // 2 … 0,0,1,1（段）。これで 2×2 に並ぶ
            cx = MARGIN + (idx % 2) * (card_w + gap)
            cy = top + (idx // 2) * (card_h + gap)
            card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, cy, card_w, card_h)
            card.name = f"Stat card {label}"
            card.adjustments[0] = 0.08
            _fill(card, PANEL)
            tf = _textbox(s, cx + Inches(0.3), cy + Inches(0.25), card_w - Inches(0.6), card_h - Inches(0.5))
            _add_run(tf.paragraphs[0], label, 14, bold=True, color=MUTED)
            p = tf.add_paragraph()
            _add_run(p, str(value), 48, bold=True, color=color)   # 大きな数字
            _add_run(p, " 件", 16, color=MUTED)                    # 同じ段落に小さく「件」

        # カードに出していない状態（お知らせ・開発中など）があれば、カードの下に注記する
        others = sum(v for k, v in status_count.items() if k not in ("GA", "プレビュー", "提供終了"))
        if others:
            tf = _textbox(s, MARGIN, top + 2 * card_h + gap + Inches(0.25), 2 * card_w + gap, Inches(0.5))
            detail = "、".join(f"{k} {status_count[k]} 件" for k in STATUS_ORDER
                              if k not in ("GA", "プレビュー", "提供終了") and status_count.get(k))
            _add_run(tf.paragraphs[0], f"このほか {detail}", 12, color=MUTED)

        # ---- 右側: カテゴリ別件数の横棒グラフ ----
        # 画像ではなく PowerPoint のネイティブのグラフにしているので、資料を開いた後でも
        # 数値の確認やデザインの変更ができます。
        cat_count = Counter(i.category for i in items)
        cats = [c.name for c in self.categories if cat_count.get(c.name)]   # 0 件のカテゴリは除く
        if cats:
            # 横棒グラフは「最初のデータが一番下」に描かれるので、少ない順に並べると多い順に上から表示される
            cats_desc = sorted(cats, key=lambda n: cat_count[n])
            data = CategoryChartData()
            data.categories = cats_desc
            data.add_series("件数", [cat_count[n] for n in cats_desc])
            gx = MARGIN + 2 * card_w + gap + Inches(0.6)   # カードの右側から
            gw = SLIDE_W - MARGIN - gx                     # 右端の余白まで
            frame = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, gx, Inches(1.45), gw, Inches(5.3), data)
            frame.name = "Category chart"
            chart = frame.chart
            chart.has_legend = False   # 系列が 1 つなので凡例は不要
            chart.has_title = True
            chart.chart_title.text_frame.text = "カテゴリ別の件数"
            _font(chart.chart_title.text_frame.paragraphs[0].runs[0], 14, bold=True, color=TEXT)
            plot = chart.plots[0]
            plot.gap_width = 45            # 棒と棒の間隔（小さいほど棒が太くなる）
            plot.has_data_labels = True    # 棒の先に件数を表示
            dl = plot.data_labels
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
            dl.font.size = Pt(12)
            dl.font.bold = True
            dl.font.color.rgb = _rgb(TEXT)
            # 棒を 1 本ずつ、カテゴリの色で塗る（詳細ページのラベルと同じ色になる）
            for idx, name in enumerate(cats_desc):
                pt = plot.series[0].points[idx]
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = _rgb(self.cat_color.get(name, MUTED))
            # 縦軸（カテゴリ名の軸）の見た目
            cat_ax = chart.category_axis
            cat_ax.tick_labels.font.size = Pt(12)
            cat_ax.tick_labels.font.color.rgb = _rgb(TEXT)
            cat_ax.format.line.color.rgb = _rgb(LINE)
            cat_ax.has_major_gridlines = False
            # 横軸（件数の軸）は、棒の先に件数を出しているので非表示にしてすっきりさせる
            val_ax = chart.value_axis
            val_ax.visible = False
            val_ax.has_major_gridlines = False
            val_ax.minimum_scale = 0
        self._footer(s)

    # ---------------------------------------------------------------- 3. カテゴリ別の詳細
    def add_category(self, name: str, items: list[UpdateItem], overview: str | None) -> None:
        """1 カテゴリ分のスライドを追加する（件数が多ければ複数ページに分ける）。"""
        # ---- ページ分け ----
        # 1 ページ目は「今期の動向」を載せる分だけ件数を減らす
        pages: list[list[UpdateItem]] = []
        first = ROWS_FIRST_PAGE if overview else ROWS_PER_PAGE
        pages.append(items[:first])
        rest = items[first:]
        pages += [rest[k : k + ROWS_PER_PAGE] for k in range(0, len(rest), ROWS_PER_PAGE)]

        # 右上に出す状態の内訳（例: "GA 7　プレビュー 17"）
        status_count = Counter(i.status for i in items)
        breakdown = "　".join(f"{st} {status_count[st]}" for st in STATUS_ORDER if status_count.get(st))
        color = self.cat_color.get(name, MUTED)

        # enumerate(pages, start=1) … ページ番号を 1 から数える
        for page_no, page in enumerate(pages, start=1):
            s = self._new_slide()
            # 左上: カテゴリのラベル ＋ タイトル（ラベルの幅に合わせてタイトルを右に置く）
            chip_w = _chip(s, MARGIN, Inches(0.6), name, color)
            suffix = f"（{page_no}/{len(pages)}）" if len(pages) > 1 else ""
            tf = _textbox(s, MARGIN + chip_w + Inches(0.25), Inches(0.45), Inches(9), Inches(0.7),
                          anchor=MSO_ANCHOR.MIDDLE, name="Title")
            _add_run(tf.paragraphs[0], f"{len(items)} 件のアップデート{suffix}", 28, bold=True, color=NAVY)
            # 右上: 状態の内訳
            tf = _textbox(s, SLIDE_W - MARGIN - Inches(4), Inches(0.62), Inches(4), Inches(0.4),
                          anchor=MSO_ANCHOR.MIDDLE, name="Status breakdown")
            tf.paragraphs[0].alignment = PP_ALIGN.RIGHT
            _add_run(tf.paragraphs[0], breakdown, 12, color=MUTED)

            # 1 ページ目だけ「今期の動向」のパネルを置き、その分だけ表を下にずらす
            table_top = Inches(1.4)
            if overview and page_no == 1:
                box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, MARGIN, Inches(1.35), CONTENT_W, Inches(0.85))
                box.name = "Overview panel"
                box.adjustments[0] = 0.12
                _fill(box, PANEL)
                tf = _textbox(s, MARGIN + Inches(0.3), Inches(1.35), CONTENT_W - Inches(0.6), Inches(0.85),
                              anchor=MSO_ANCHOR.MIDDLE, name="Overview")
                p = tf.paragraphs[0]
                _add_run(p, "今期の動向　", 14, bold=True, color=color)
                _add_run(p, overview, 14, color=TEXT)
                table_top = Inches(2.45)

            self._table(s, page, table_top)
            self._footer(s)

    def _table(self, slide, items: list[UpdateItem], top) -> None:
        """詳細の表（公開日・状態・内容・出典）を置く。"""
        cols = [("公開日", 1.25), ("状態", 1.1), ("内容", 7.35), ("出典", 2.43)]   # (見出し, 幅[インチ])
        # 行の高さ: 使える高さを件数で割る（ただし最大 1.2 インチ）
        avail_h = SLIDE_H - Inches(0.65) - top
        row_h = min(Inches(1.2), int((avail_h - Inches(0.4)) / max(len(items), 1)))
        # 表を追加（行数は見出しの 1 行 ＋ 記事数）
        shape = slide.shapes.add_table(len(items) + 1, len(cols), MARGIN, top, CONTENT_W,
                                       Inches(0.4) + row_h * len(items))
        shape.name = "Updates table"
        table = shape.table
        # python-pptx で表を作ると、既定のスタイル（青い縞模様）が付く。
        # 自分で色を塗るため、XML を直接書き換えて「スタイルなし・罫線なし」のスタイル ID にしている。
        tbl_pr = shape._element.graphic.graphicData.tbl.tblPr
        style = tbl_pr.find(qn("a:tableStyleId"))
        if style is not None:
            style.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"   # No Style, No Grid
        for idx, (_, w) in enumerate(cols):   # 「_」は「使わない値」を受け取る慣習的な変数名
            table.columns[idx].width = Inches(w)
        table.rows[0].height = Inches(0.4)

        # ---- 見出し行 ----
        for idx, (label, _) in enumerate(cols):
            cell = table.cell(0, idx)
            self._cell_base(cell, NAVY)
            _add_run(cell.text_frame.paragraphs[0], label, 12, bold=True, color=WHITE)

        # ---- 記事の行 ----
        for r, item in enumerate(items, start=1):
            table.rows[r].height = row_h
            bg = WHITE if r % 2 else "F8FAFC"   # 1 行おきに薄い色を付けて読みやすくする
            # ジェネレーター式を 4 つの変数に分解して受け取る
            c_date, c_status, c_body, c_src = (table.cell(r, k) for k in range(4))
            for c in (c_date, c_status, c_body, c_src):
                self._cell_base(c, bg)

            # 公開日（日本時間）。公開後に更新されていれば、更新日も小さく添える
            created = _jst(item.created, self.period)
            modified = _jst(item.modified, self.period)
            _add_run(c_date.text_frame.paragraphs[0], f"{created:%Y/%m/%d}", 12, color=TEXT)
            if (modified.date() - created.date()).days >= 1:
                p = c_date.text_frame.add_paragraph()
                _add_run(p, f"更新 {modified:%m/%d}", 10, color=MUTED)

            # 状態（色分け）
            _add_run(c_status.text_frame.paragraphs[0], item.status, 12, bold=True,
                     color=STATUS_COLORS.get(item.status, MUTED))

            # 内容: 1 段落目に見出し（太字）、2 段落目に要約
            p = c_body.text_frame.paragraphs[0]
            _add_run(p, item.title_ja or item.title, 13, bold=True, color=NAVY)
            p = c_body.text_frame.add_paragraph()
            p.space_before = Pt(3)   # 段落の前に少し間をあける
            _add_run(p, item.summary_ja, 12, color=TEXT)

            # 出典: 記事ページへのリンク（クリックで開ける）と、関連ドキュメントへのリンク
            p = c_src.text_frame.paragraphs[0]
            run = _add_run(p, f"Azure Updates #{item.id}", 10, color=ACCENT)
            run.hyperlink.address = item.url   # 文字にハイパーリンクを設定
            if item.learn_more_url:
                p = c_src.text_frame.add_paragraph()
                p.space_before = Pt(3)
                run = _add_run(p, "関連ドキュメント", 10, color=ACCENT)
                run.hyperlink.address = item.learn_more_url

    # @staticmethod: self（インスタンス）を使わないメソッドに付ける印
    @staticmethod
    def _cell_base(cell, bg: str) -> None:
        """表のセルの共通設定（背景色・内側の余白・上ぞろえ・折り返し）。"""
        cell.fill.solid()
        cell.fill.fore_color.rgb = _rgb(bg)
        cell.margin_left = cell.margin_right = Inches(0.1)
        cell.margin_top = Inches(0.06)
        cell.margin_bottom = Inches(0.04)
        cell.vertical_anchor = MSO_ANCHOR.TOP
        cell.text_frame.word_wrap = True

    # ---------------------------------------------------------------- 4. この資料について
    def add_about(self, items: list[UpdateItem], used_llm: bool, model: str | None) -> None:
        """資料の作り方と注意事項。読み手が「どこまで信頼してよいか」を判断できるようにする。"""
        s = self._new_slide()
        self._title(s, "この資料について")
        basis = "公開日" if self.date_field == "created" else "公開日または最終更新日"
        llm_n = sum(1 for i in items if i.summarized_by == "llm")   # AI で処理できた件数
        rows = [
            ("出典", "Azure Updates 公式 API（microsoft.com/releasecommunications/api/v2/azure）"),
            ("対象期間", f"{self.period.display()}（{basis}が期間内、日本時間）"),
            ("日付・リンク", "API の値をプログラムでそのまま転記（AI は関与していません）"),
            ("状態", "記事タイトルの先頭（Generally Available／Public Preview／Retirement など）とタグから判定"),
            # AI を使ったかどうかで、説明文を切り替える
            ("分類・要約",
             f"Microsoft Foundry のモデル（{model}）で生成：{llm_n} / {len(items)} 件"
             # 一部を AI で処理できなかったときだけ、その扱いを書き添える
             + ("。残りは Azure 側の製品カテゴリと本文冒頭を使用" if llm_n < len(items) else "")
             if used_llm else "AI を使わず、Azure 側の製品カテゴリで分類し、本文冒頭（英語）を掲載"),
            ("注意", "要約は AI による自動生成を含みます。正確な内容は各記事の出典リンクで確認してください"
             if used_llm else "要約欄は記事本文の冒頭を抜粋したものです。全文は各記事の出典リンクで確認してください"),
        ]
        top = Inches(1.55)
        for idx, (label, text) in enumerate(rows):
            y = top + Inches(0.82) * idx   # 1 行ごとに下へずらす
            panel = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, MARGIN, y, CONTENT_W, Inches(0.66))
            panel.name = f"About {label}"
            panel.adjustments[0] = 0.2
            _fill(panel, PANEL)
            tf = _textbox(s, MARGIN + Inches(0.3), y, Inches(2), Inches(0.66), anchor=MSO_ANCHOR.MIDDLE)
            _add_run(tf.paragraphs[0], label, 14, bold=True, color=NAVY)
            tf = _textbox(s, MARGIN + Inches(2.4), y, CONTENT_W - Inches(2.7), Inches(0.66), anchor=MSO_ANCHOR.MIDDLE)
            _add_run(tf.paragraphs[0], text, 14, color=TEXT)
        self._footer(s)

    def save(self, path: Path) -> Path:
        """資料をファイルに保存する（保存先のフォルダが無ければ作る）。"""
        path.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(path)
        return path


def build_report(
    items: list[UpdateItem],
    period: Period,
    categories: list[Category],
    output: Path,
    *,
    overviews: dict[str, str] | None = None,
    used_llm: bool = False,
    model: str | None = None,
    date_field: str = "created",
) -> Path:
    """資料全体を組み立てて保存する（このファイルの入口となる関数）。"""
    rb = ReportBuilder(period, categories, date_field)
    rb.add_cover(len(items))
    rb.add_summary(items)

    # 記事をカテゴリごとにまとめる
    grouped: dict[str, list[UpdateItem]] = defaultdict(list)
    for i in items:
        grouped[i.category].append(i)

    # 状態 → 並び順の番号（GA=0, プレビュー=1, ...）
    status_rank = {s: n for n, s in enumerate(STATUS_ORDER)}
    # categories.json に書かれた順にカテゴリのスライドを作る
    for cat in categories:
        cat_items = grouped.get(cat.name)
        if not cat_items:
            continue   # 0 件のカテゴリはスライドを作らない
        # 並べ替えの基準をタプルで渡すと、1 つ目（状態）→ 2 つ目（公開日時）の順に比較される。
        # 公開日時にマイナスを付けて、新しい順にしている。
        cat_items.sort(key=lambda i: (status_rank.get(i.status, 99), -i.created.timestamp()))
        rb.add_category(cat.name, cat_items, (overviews or {}).get(cat.name))

    rb.add_about(items, used_llm, model)
    return rb.save(output)

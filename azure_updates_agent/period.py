"""対象期間の計算。

期間はすべて指定タイムゾーン（既定: 日本時間）の「日付」で考え、API に問い合わせるときだけ UTC に変換します。

【なぜタイムゾーンを気にするのか】
  Azure Updates の日時は UTC（協定世界時）で記録されています。日本時間は UTC より 9 時間進んでいるため、
  例えば「日本時間 12/1 の 0:00」は「UTC では 11/30 の 15:00」です。
  UTC の日付のまま区切ると、日本時間の朝 9 時より前に公開された記事が前日扱いになってしまうので、
  「日本時間の日付で区切り、UTC に直して問い合わせる」ようにしています。
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime, time, timedelta, timezone
from zoneinfo import ZoneInfo   # タイムゾーンを扱う標準ライブラリ（Windows では tzdata パッケージが必要）

# --period で指定できる値の一覧。コマンドライン引数のチェックにも使います。
PRESETS = ("last-week", "this-week", "last-month", "this-month")


@dataclass(frozen=True)
class Period:
    """対象期間。start と end はどちらも「その日を含む」日付。"""

    start: date          # この日を含む
    end: date            # この日を含む
    tz: ZoneInfo         # 日付を解釈するタイムゾーン
    label: str           # 資料に表示する呼び名（例: "先週（週次）"）

    # @property を付けたメソッドは、period.start_utc のように「属性」として呼び出せます（括弧が不要）。
    @property
    def start_utc(self) -> datetime:
        """期間の開始時刻（start の 0:00）を UTC にしたもの。"""
        # datetime.combine(日付, 時刻, タイムゾーン) で「その日の 0:00（日本時間）」を作り、
        # astimezone(timezone.utc) で UTC に変換します。
        return datetime.combine(self.start, time.min, self.tz).astimezone(timezone.utc)

    @property
    def end_utc_exclusive(self) -> datetime:
        """期間の終わり（end の翌日 0:00）を UTC にしたもの。

        「end の 23:59:59 以下」ではなく「翌日 0:00 より前（未満）」で判定するのが定石です。
        秒の小数点以下まで気にせずに済み、境界の取りこぼしがなくなります。
        """
        return datetime.combine(self.end + timedelta(days=1), time.min, self.tz).astimezone(timezone.utc)

    def display(self) -> str:
        """資料に表示する期間の文字列（例: "2026/11/01 〜 2026/11/30"）。"""
        # f 文字列の {変数:書式} で日付の書式を指定できます。%Y=西暦 4 桁、%m=月 2 桁、%d=日 2 桁。
        return f"{self.start:%Y/%m/%d} 〜 {self.end:%Y/%m/%d}"


def resolve_period(
    *,                          # ← この「*」より後ろの引数は、名前付きでしか渡せない（取り違え防止）
    preset: str | None = None,
    days: int | None = None,
    start: date | None = None,
    end: date | None = None,
    tz_name: str = "Asia/Tokyo",
    today: date | None = None,  # テストで「今日」を固定したいときに使う
) -> Period:
    """コマンドラインの指定から、対象期間（Period）を求める。

    優先順位: --from/--to → --days → --period（どれも無ければ先週）
    """
    tz = ZoneInfo(tz_name)
    today = today or datetime.now(tz).date()

    # 1) --from / --to による任意の期間
    if start or end:
        if not (start and end):
            raise ValueError("--from と --to は両方指定してください")
        if start > end:
            raise ValueError("--from は --to 以前の日付にしてください")
        return Period(start, end, tz, "期間指定")

    # 2) --days N（今日を含む直近 N 日）
    #    例: 今日が 12/20 で N=7 なら、12/14〜12/20 の 7 日間
    if days is not None:
        if days < 1:
            raise ValueError("--days は 1 以上を指定してください")
        return Period(today - timedelta(days=days - 1), today, tz, f"直近 {days} 日間")

    # 3) --period のプリセット
    preset = preset or "last-week"
    # weekday() は 月曜=0 〜 日曜=6。今日から weekday() 日戻すと、今週の月曜日になります。
    monday = today - timedelta(days=today.weekday())
    if preset == "this-week":
        return Period(monday, today, tz, "今週")
    if preset == "last-week":
        # 先週の月曜（今週の月曜の 7 日前）〜 先週の日曜（今週の月曜の前日）
        return Period(monday - timedelta(days=7), monday - timedelta(days=1), tz, "先週（週次）")

    first_of_month = today.replace(day=1)   # 今月 1 日
    if preset == "this-month":
        return Period(first_of_month, today, tz, "今月")
    if preset == "last-month":
        # 「今月 1 日の前日」＝先月の末日。月によって 28〜31 日と変わる末日を、計算せずに求められます。
        # 1 月に実行した場合も、自動的に前年の 12 月になります。
        last_month_end = first_of_month - timedelta(days=1)
        return Period(last_month_end.replace(day=1), last_month_end, tz, "先月（月次）")
    raise ValueError(f"不明な期間指定です: {preset}（使用可能: {', '.join(PRESETS)}）")

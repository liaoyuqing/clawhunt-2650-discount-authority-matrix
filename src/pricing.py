"""折扣/报价核算内核：全部金额以「分」为最小单位的整数运算，折扣率以「基点」整数表达。

设计要点：
  1. 金额一律用整数分，比率一律用整数基点（1 bp = 0.01 个百分点，10000 bp = 100%），
     换算过程用 Fraction 精确计算，只在最终展示时四舍五入，避免浮点误差污染审批判断。
  2. 等效折扣率定义：1 − 实收总额 ÷ 目录总额；其中实收总额 = 目录总额 − 折扣金额 − 免租期折算金额。
     免租期折算金额 = 该行目录额 × 免租天数 ÷ (租期月数 × 30)，即按整行等效日租金摊销。
  3. 赠送会议室小时数是权益额度，不冲减实收金额，因此不计入等效折扣率，只受权益上限约束。
"""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from fractions import Fraction
from typing import Iterable, Mapping, Sequence

DAYS_PER_MONTH = 30


class QuoteError(ValueError):
    """报价输入不合法（租期、数量、价格、折扣、天数等越界）。"""


@dataclass(frozen=True)
class LineInput:
    product: str
    months: int
    quantity: int
    unit_price_cents: int
    discount_bps: int
    free_rent_days: int = 0
    meeting_room_hours: int = 0

    def validate(self) -> None:
        if self.months < 1:
            raise QuoteError(f"租期月数必须为正整数，收到 {self.months}")
        if self.quantity < 1:
            raise QuoteError(f"数量必须为正整数，收到 {self.quantity}")
        if self.unit_price_cents <= 0:
            raise QuoteError(f"目录单价必须为正整数分，收到 {self.unit_price_cents}")
        if not 0 <= self.discount_bps <= 10000:
            raise QuoteError(f"折扣率必须在 0–10000 基点之间，收到 {self.discount_bps}")
        if self.free_rent_days < 0 or self.free_rent_days > self.months * DAYS_PER_MONTH:
            raise QuoteError(f"免租天数必须在 0–{self.months * DAYS_PER_MONTH} 天之间，收到 {self.free_rent_days}")
        if self.meeting_room_hours < 0:
            raise QuoteError("赠送会议室小时数不能为负")


@dataclass(frozen=True)
class LineComputation:
    line: LineInput
    list_cents: Fraction
    discount_cents: Fraction
    free_rent_cents: Fraction
    net_cents: Fraction
    equivalent_rate: Fraction


@dataclass(frozen=True)
class QuoteComputation:
    lines: Sequence[LineComputation]
    list_cents: Fraction
    net_cents: Fraction
    equivalent_rate: Fraction
    free_rent_days: int
    meeting_room_hours: int


def _fraction(value: int, numerator: int = 1, denominator: int = 1) -> Fraction:
    return Fraction(value * numerator, denominator)


def compute_line(line: LineInput) -> LineComputation:
    """单行核算：目录额、折扣额、免租折算额、实收额、行等效折扣率。"""
    line.validate()
    list_cents = _fraction(line.unit_price_cents * line.quantity * line.months)
    discount_cents = list_cents * Fraction(line.discount_bps, 10000)
    free_rent_cents = list_cents * Fraction(line.free_rent_days, line.months * DAYS_PER_MONTH)
    net_cents = list_cents - discount_cents - free_rent_cents
    if net_cents < 0:
        raise QuoteError("实收金额为负：折扣与免租折算之和已超过目录总额")
    equivalent = 1 - net_cents / list_cents if list_cents else Fraction(0)
    return LineComputation(
        line=line,
        list_cents=list_cents,
        discount_cents=discount_cents,
        free_rent_cents=free_rent_cents,
        net_cents=net_cents,
        equivalent_rate=equivalent,
    )


def compute_quote(lines: Iterable[LineInput]) -> QuoteComputation:
    """整单核算：多行汇总后按 1 − 实收 ÷ 目录 得到整单等效折扣率。"""
    computed = [compute_line(item) for item in lines]
    if not computed:
        raise QuoteError("报价单至少要有一行")
    list_total = sum((item.list_cents for item in computed), Fraction(0))
    net_total = sum((item.net_cents for item in computed), Fraction(0))
    equivalent = 1 - net_total / list_total if list_total else Fraction(0)
    return QuoteComputation(
        lines=computed,
        list_cents=list_total,
        net_cents=net_total,
        equivalent_rate=equivalent,
        free_rent_days=sum(item.line.free_rent_days for item in computed),
        meeting_room_hours=sum(item.line.meeting_room_hours for item in computed),
    )


def ceil_cents(value: Fraction) -> int:
    """分位向上取整：免租折算用于判断风险时取保守值。"""
    if value.denominator == 1:
        return int(value)
    return -((-value.numerator) // value.denominator)


def round_cents(value: Fraction) -> int:
    """分位四舍五入（half up），仅用于展示与 Excel 写值。"""
    return int((Decimal(value.numerator) / Decimal(value.denominator)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def as_fraction(value) -> Fraction:
    """把 int / float / Fraction 统一成精确分数；float 先按其十进制字面量还原，避免二进制误差。"""
    if isinstance(value, Fraction):
        return value
    if isinstance(value, int):
        return Fraction(value)
    return Fraction(str(value))


def format_pct(value, digits: int = 2) -> str:
    """比率 → 百分数字符串，四舍五入到小数点后 digits 位，例如 37/400 → \"9.25%\"。"""
    value = as_fraction(value)
    unit = 10**digits
    scaled_decimal = Decimal(value.numerator) * 100 * unit / Decimal(value.denominator)
    scaled = int(scaled_decimal.quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    sign = "-" if scaled < 0 else ""
    whole, frac = divmod(abs(scaled), unit)
    if digits:
        return f"{sign}{whole}.{str(frac).rjust(digits, '0')}%"
    return f"{sign}{whole}%"


def fraction_from_bps(bps: int) -> Fraction:
    return Fraction(bps, 10000)


def bps_of(value: Fraction) -> int:
    """把分数比率换算成整数基点（四舍五入到 1bp）。"""
    scaled = Decimal(value.numerator) * 10000 / Decimal(value.denominator)
    return int(scaled.quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def money_yuan(cents: Fraction) -> str:
    """分 → 元（两位小数），用于文档可读展示。"""
    rounded = round_cents(cents)
    sign = "-" if rounded < 0 else ""
    yuan, fen = divmod(abs(rounded), 100)
    return f"{sign}{yuan:,}.{fen:02d}"


def money_cents_text(cents: Fraction) -> str:
    """金额的「分」整数文本（带千分位），与 Excel 单元格单位保持一致。"""
    return f"{round_cents(cents):,}"


def describe_line(comp: LineComputation) -> Mapping[str, str]:
    """单行核算的逐项文本，供 Markdown 文档与 Excel 审计表共用，保证两处数字同源。"""
    line = comp.line
    return {
        "product": line.product,
        "months": str(line.months),
        "quantity": str(line.quantity),
        "unit_price_cents": f"{line.unit_price_cents:,}",
        "list_cents": money_cents_text(comp.list_cents),
        "discount_bps": str(line.discount_bps),
        "discount_cents": money_cents_text(comp.discount_cents),
        "free_rent_days": str(line.free_rent_days),
        "free_rent_cents": money_cents_text(comp.free_rent_cents),
        "net_cents": money_cents_text(comp.net_cents),
        "equivalent_rate": format_pct(comp.equivalent_rate),
    }


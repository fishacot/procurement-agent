from __future__ import annotations

import re
from decimal import Decimal, ROUND_HALF_UP


_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
RU_MONEY_FORMAT = '[$-419]#,##0.00 "₽"'


def plain(text: object, limit: int = 2000) -> str:
    cleaned = _ILLEGAL.sub("", "" if text is None else str(text))
    cleaned = cleaned.replace("\r\n", "\n").replace("\r", "\n")
    return cleaned[:limit]


def q2(value: Decimal | float | int | None) -> float | None:
    if value is None:
        return None
    dec = value if isinstance(value, Decimal) else Decimal(str(value))
    return float(dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def fmt_money(value: float | Decimal | None) -> str:
    if value is None:
        return "—"
    dec = value if isinstance(value, Decimal) else Decimal(str(value))
    dec = dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    sign = "−" if dec < 0 else ""
    text = f"{abs(dec):,.2f}"
    text = text.replace(",", " ").replace(".", ",")
    return sign + text


def fmt_pct(value: float | Decimal | None) -> str:
    if value is None:
        return "—"
    dec = value if isinstance(value, Decimal) else Decimal(str(value))
    dec = dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    sign = "−" if dec < 0 else ""
    text = f"{abs(dec):,.2f}".replace(",", " ").replace(".", ",")
    return f"{sign}{text}%"


def plural(count: int, one: str, few: str, many: str) -> str:
    number = abs(int(count)) % 100
    if 11 <= number <= 14:
        return many
    tail = number % 10
    if tail == 1:
        return one
    if 2 <= tail <= 4:
        return few
    return many

from __future__ import annotations

import re
from decimal import Decimal, InvalidOperation


NUMBER_RE = re.compile(
    r"(?<!\d)(\d{1,3}(?:[ \u00a0]\d{3})+(?:[.,]\d{1,2})?|\d+(?:[.,]\d{1,2})?)(?!\d)"
)


def parse_number(raw: str) -> Decimal | None:
    if raw is None:
        return None
    text = str(raw).strip().replace("\u00a0", " ").replace(" ", "")
    if not text or text in {"-", "—", "–"}:
        return None
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")
    text = re.sub(r"[^\d.\-]", "", text)
    if text.count(".") > 1:
        head, _, tail = text.rpartition(".")
        text = head.replace(".", "") + "." + tail
    if text in {"", "-", ".", "-."}:
        return None
    try:
        value = Decimal(text)
    except InvalidOperation:
        return None
    if value < 0:
        return None
    return value


def numbers_in(text: str) -> list[Decimal]:
    found: list[Decimal] = []
    for match in NUMBER_RE.finditer(text or ""):
        value = parse_number(match.group(1))
        if value is not None and value >= Decimal("100"):
            found.append(value)
    return found


def labeled_amount(
    text: str,
    labels: tuple[str, ...],
    *,
    minimum: Decimal = Decimal("1000"),
) -> Decimal | None:
    """Берёт сумму рядом с первой подходящей подписью."""
    source = text or ""
    lowered = source.lower()
    for label in labels:
        start = 0
        while True:
            pos = lowered.find(label, start)
            if pos < 0:
                break
            window = source[pos : pos + 180]
            if re.search(r"не\s+установ", window, re.IGNORECASE):
                start = pos + len(label)
                continue
            pool: list[Decimal] = []
            for match in NUMBER_RE.finditer(window):
                value = parse_number(match.group(1))
                if value is not None and value >= minimum:
                    pool.append(value)
            if not pool:
                start = pos + len(label)
                continue
            serious = [value for value in pool if value > Decimal("2100")]
            return max(serious or pool)
    return None

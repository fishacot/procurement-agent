from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from agent.analyze.money import labeled_amount, numbers_in, parse_number
from agent.analyze.textutil import clean_org, find_inn, find_orgs


PRICE_LABELS = (
    "цена предложения в валюте начальной цены договора с учетом ндс",
    "итоговая цена",
    "цена договора",
    "цена предложения",
    "стоимость заявки",
    "сумма предложения",
    "итого с ндс",
    "всего с ндс",
    "итого, руб",
    "итого руб",
)
FORM3_FILE_RE = re.compile(
    r"форма\s*[_\s\-]*3|приложение\s*[_\s\-]*3|форма_3|кп_подарки",
    re.IGNORECASE,
)
ANKETA_AGENT_RE = re.compile(r"anketa-agent", re.IGNORECASE)
VAT_ROW_HINTS = ("с учетом ндс", "итого с ндс", "цена договора", "цена предложения")
SKIP_PRICE_ROW = ("без учета", "ставка ндс", "без ндс", "кпп:", "инн:")
META_LINE_ITEM_RE = re.compile(
    r"^(инн|кпп|огрн|юридический|почтовый|контактный|ставка|наименование|"
    r"цена предложения|фио|телефон|адрес)",
    re.IGNORECASE,
)
EX_VAT_LABELS = (
    "итого без ндс",
    "стоимость без ндс",
    "цена без ндс",
    "всего без ндс",
)
RETORG_LABELS = (
    "цена по итогам переторжки",
    "цена после переторжки",
    "итог переторжки",
    "переторжка",
)
DISCOUNT_RE = re.compile(
    r"скидк\w*\s*[:\-]?\s*(\d{1,2}(?:[.,]\d+)?)\s*%",
    re.IGNORECASE,
)
ALREADY_DISCOUNT = re.compile(r"со\s+скидк|итоговая\s+цен|цена\s+со\s+скид", re.IGNORECASE)
LATE_RE = re.compile(r"после\s+окончания\s+срока|заявка\s+не\s+принят", re.IGNORECASE)
DATE_RE = re.compile(r"\b(\d{2}[./]\d{2}[./]\d{4})(?:\s+(\d{1,2}:\d{2}))?")
ITEM_HEADER = re.compile(r"наименован", re.IGNORECASE)
PRICE_HEADER = re.compile(r"цен|стоим", re.IGNORECASE)
LINE_AMOUNT_HEADER = re.compile(r"стоимост|сумм|всего|итого", re.IGNORECASE)
LINE_VAT_AMOUNT_HEADER = re.compile(r"стоимост.*ндс|ндс.*стоимост", re.IGNORECASE)
UNIT_PRICE_HEADER = re.compile(r"за\s*ед|единиц", re.IGNORECASE)
SECTION_RE = re.compile(r"систем[аы]\s+", re.IGNORECASE)


@dataclass
class PriceInfo:
    price: Decimal | None = None
    ex_vat: Decimal | None = None
    discount: Decimal | None = None
    retorg: Decimal | None = None
    evidence: str = ""


@dataclass
class ParsedFile:
    path: Path
    rel: str
    text: str
    tables: list[list[list[str]]] = field(default_factory=list)
    line_items: list[dict[str, str | float | None]] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


def extract_price(
    parsed_files: list[ParsedFile],
    *,
    nmc: Decimal | None = None,
) -> PriceInfo:
    info = PriceInfo()
    form_files = [item for item in parsed_files if _is_form3_or_kp(item.rel)]
    search_order = form_files + [item for item in parsed_files if item not in form_files]
    labeled_chunks: list[tuple[str, str]] = []
    for parsed in search_order:
        labeled_chunks.append((parsed.rel, parsed.text))
        for table in parsed.tables:
            labeled_chunks.append((parsed.rel, "\n".join(" | ".join(row) for row in table)))
    blob = "\n".join(chunk for _, chunk in labeled_chunks)

    info.price = _price_from_labeled_rows(search_order, nmc)
    if info.price is not None:
        info.evidence = "Цена из формы 3 / КП (строка с НДС)."
    if info.price is None:
        info.price = labeled_amount(blob, PRICE_LABELS, minimum=Decimal("10000"))
        if info.price is not None and not _is_plausible_contract_price(info.price, nmc):
            info.price = None
    info.ex_vat = labeled_amount(blob, EX_VAT_LABELS)
    info.retorg = labeled_amount(blob, RETORG_LABELS)
    discount_match = DISCOUNT_RE.search(blob)
    if discount_match:
        raw = parse_number(discount_match.group(1))
        if raw is not None and raw <= Decimal("90"):
            info.discount = raw
    if info.price is None:
        info.price = _total_from_tables(search_order, nmc)
        if info.price is not None:
            info.evidence = "Цена из строки «итого» в таблице КП."
    if info.price is None:
        candidates = [
            value for value in numbers_in(blob) if _is_plausible_contract_price(value, nmc)
        ]
        if candidates:
            if nmc is not None:
                info.price = min(candidates, key=lambda item: abs(item - nmc))
            else:
                info.price = max(candidates)
            info.evidence = "Цена выбрана среди сумм в заявке (без ИНН и служебных полей)."
    if (
        info.price is not None
        and info.discount is not None
        and not ALREADY_DISCOUNT.search(blob)
    ):
        info.price = info.price * (Decimal("1") - info.discount / Decimal("100"))
        info.evidence = (info.evidence + " ").strip() + "К цене применена указанная скидка."
    if info.retorg is not None and info.price is not None and info.retorg == info.price:
        info.retorg = None
    return info


def _is_form3_or_kp(rel: str) -> bool:
    name = Path(rel).name
    if ANKETA_AGENT_RE.search(name):
        return False
    return bool(FORM3_FILE_RE.search(name))


def _is_kp_line_item_source(rel: str) -> bool:
    """Таблицы позиций — только из коммерческого предложения (не анкета поставщика)."""
    name = Path(rel).name
    if ANKETA_AGENT_RE.search(name):
        return False
    lowered = name.lower()
    if "кп" in lowered or "коммерч" in lowered:
        return True
    if re.search(r"форма\s*[_\s\-]*3", name, re.IGNORECASE) and name.lower().endswith(
        (".xlsx", ".xls")
    ):
        return True
    if re.search(r"приложение\s*[_\s\-]*3", name, re.IGNORECASE):
        return True
    return False


def _is_plausible_contract_price(value: Decimal | None, nmc: Decimal | None) -> bool:
    if value is None:
        return False
    if value < Decimal("10000"):
        return False
    digits = str(value).split(".")[0]
    if len(digits) in (10, 11, 12) and digits.isdigit():
        return False
    cap = nmc * Decimal("3") if nmc is not None else Decimal("200000000")
    return value <= cap


def _price_from_labeled_rows(
    parsed_files: list[ParsedFile],
    nmc: Decimal | None,
) -> Decimal | None:
    for parsed in parsed_files:
        for table in parsed.tables:
            for row in table:
                for index, cell in enumerate(row):
                    label = (cell or "").strip().lower()
                    if not label:
                        continue
                    if any(skip in label for skip in SKIP_PRICE_ROW):
                        continue
                    if not any(hint in label for hint in VAT_ROW_HINTS):
                        continue
                    for col in range(index + 1, len(row)):
                        value = parse_number(row[col])
                        if _is_plausible_contract_price(value, nmc):
                            return value
    return None


def _total_from_tables(
    parsed_files: list[ParsedFile],
    nmc: Decimal | None = None,
) -> Decimal | None:
    best: Decimal | None = None
    for parsed in parsed_files:
        for table in parsed.tables:
            for row in table:
                joined = " ".join(row).lower()
                if "итого" not in joined and "всего" not in joined:
                    continue
                for cell in row:
                    value = parse_number(cell)
                    if _is_plausible_contract_price(value, nmc):
                        best = value if best is None else max(best, value)
    return best


def extract_line_items(parsed_files: list[ParsedFile]) -> list[dict[str, str | float | None]]:
    items: list[dict[str, str | float | None]] = []
    seen: set[str] = set()
    sources = [item for item in parsed_files if _is_kp_line_item_source(item.rel)]
    if not sources:
        sources = [item for item in parsed_files if _is_form3_or_kp(item.rel)]
    for parsed in sources:
        for table in parsed.tables:
            pulled = _items_from_table(table)
            for item in pulled:
                if not _keep_line_item(item):
                    continue
                key = str(item["name"]).lower()
                if key in seen:
                    continue
                seen.add(key)
                items.append(item)
        for item in parsed.line_items:
            if not _keep_line_item(item):
                continue
            key = str(item["name"]).lower()
            if key in seen:
                continue
            seen.add(key)
            items.append(item)
    return items[:300]


def _keep_line_item(item: dict[str, str | float | None]) -> bool:
    name = str(item.get("name") or "").strip()
    if len(name) < 3:
        return False
    if META_LINE_ITEM_RE.search(name):
        return False
    price = item.get("price")
    if price is not None:
        value = Decimal(str(price))
        digits = str(value).split(".")[0]
        if len(digits) in (10, 11, 12) and digits.isdigit():
            return False
        if value > Decimal("20000000"):
            return False
        if value < Decimal("1000") and not re.search(r"концепц|набор|комплект", name, re.IGNORECASE):
            return False
    return True


def _items_from_table(table: list[list[str]]) -> list[dict[str, str | float | None]]:
    if len(table) < 2:
        return []
    header_index = None
    name_col = None
    price_col = None
    amount_col: int | None = None
    vat_amount_col: int | None = None
    unit_col: int | None = None
    for index, row in enumerate(table[:8]):
        for col, cell in enumerate(row):
            if ITEM_HEADER.search(cell) and name_col is None:
                name_col = col
                header_index = index
            lowered = re.sub(r"\s+", " ", (cell or "").lower())
            if PRICE_HEADER.search(cell) and "наименован" not in lowered:
                if LINE_VAT_AMOUNT_HEADER.search(lowered):
                    vat_amount_col = col
                elif LINE_AMOUNT_HEADER.search(lowered) and not UNIT_PRICE_HEADER.search(lowered):
                    amount_col = col
                elif UNIT_PRICE_HEADER.search(lowered):
                    unit_col = col
                elif price_col is None:
                    price_col = col
                header_index = index if header_index is None else header_index
        if name_col is not None and (
            vat_amount_col is not None or amount_col is not None or price_col is not None
        ):
            break
    if vat_amount_col is not None:
        price_col = vat_amount_col
    elif amount_col is not None:
        price_col = amount_col
    elif price_col is None and unit_col is not None:
        price_col = unit_col
    if header_index is None or name_col is None or price_col is None:
        return []
    section = ""
    items: list[dict[str, str | float | None]] = []
    for row in table[header_index + 1 :]:
        if name_col >= len(row):
            continue
        name = row[name_col].strip()
        if not name:
            continue
        if SECTION_RE.search(name) and (price_col >= len(row) or not parse_number(row[price_col])):
            section = name[:180]
            continue
        if price_col >= len(row):
            continue
        price = parse_number(row[price_col])
        if price is None or len(name) < 3:
            continue
        if name.lower().startswith("итого") or name.lower().startswith("всего"):
            continue
        if META_LINE_ITEM_RE.search(name.strip()):
            continue
        if not _is_plausible_contract_price(price, None) and float(price) > 1_000_000:
            continue
        items.append({"name": name[:220], "price": float(price), "section": section})
    return items


def guess_received_at(text: str) -> str:
    match = DATE_RE.search(text or "")
    if not match:
        return ""
    clock = f" {match.group(2)}" if match.group(2) else ""
    return f"{match.group(1)}{clock}"


def is_late(text: str) -> bool:
    return bool(LATE_RE.search(text or ""))


def participant_name_from_text(text: str, fallback: str) -> str:
    folder_orgs = find_orgs(fallback)
    if folder_orgs:
        return folder_orgs[0]
    orgs = find_orgs(text)
    if orgs:
        return orgs[0]
    cleaned = clean_org(fallback)
    generic = {"заявки", "заявка", "bids", "участники", "документы", "docs"}
    if cleaned.lower() in generic:
        return "Участник"
    return cleaned


def read_csv_table(path: Path) -> list[list[str]]:
    raw = path.read_bytes()
    text = None
    for encoding in ("utf-8-sig", "cp1251"):
        try:
            text = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw.decode("utf-8", errors="replace")
    sample = text[:2000]
    delimiter = ";" if sample.count(";") > sample.count(",") else ","
    rows: list[list[str]] = []
    reader = csv.reader(text.splitlines(), delimiter=delimiter)
    for row in reader:
        rows.append([cell.strip() for cell in row])
        if len(rows) >= 400:
            break
    return rows


def now_stamp() -> str:
    return datetime.now().strftime("%d.%m.%Y %H:%M")

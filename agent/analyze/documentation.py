from __future__ import annotations

import re
from decimal import Decimal

from agent.analyze.models import Criterion, DocsInfo, Factor
from agent.analyze.money import labeled_amount, parse_number
from agent.analyze.textutil import collapse


NMC_LABELS = (
    "начальная (максимальная) цена",
    "начальная максимальная цена",
    "нмц договора",
    "нмц",
    "начальная цена",
)
WEIGHT_RE = re.compile(r"(\d{1,3}(?:[.,]\d+)?)\s*(?:%|балл)", re.IGNORECASE)
BF_HEADER = re.compile(r"блок[-\s]?фактор|блокирующ", re.IGNORECASE)
NUMBERED = re.compile(r"^\s*(\d{1,2})[\.\)]\s+(.{12,800})$")
CONFIRM = re.compile(
    r"(подтверждающ\w*\s+документ\w*|состав\s+документ\w*)\s*[:\-–]\s*(.+)$",
    re.IGNORECASE,
)
REQUIRED_HEADER = re.compile(
    r"состав\s+заявк|перечень\s+документ|заявка\s+должна\s+содерж|комплект\s+заявк",
    re.IGNORECASE,
)
SUBJECT_RE = re.compile(
    r"(?:предмет\s+(?:закупки|договора)|наименование\s+закупки)\s*[:\-–]\s*(.+)",
    re.IGNORECASE,
)
QUAL_KIND = re.compile(
    r"опыт|кадр|лиценз|специалист|выручк|квалификац|субподряд|оборудован|штатн",
    re.IGNORECASE,
)
QUALITY_KIND = re.compile(
    r"качеств|техническ\w*\s+предложен|методик|гарантийн\w*\s+срок|образец",
    re.IGNORECASE,
)
RFI_RE = re.compile(r"\brfi\b|запрос\s+информац|переторж", re.IGNORECASE)
FORM_RE = re.compile(
    r"((?:форма|приложение)\s*№\s*\d+[^\n.]{0,140})",
    re.IGNORECASE,
)


def parse_documentation(text: str, tables: list[list[list[str]]] | None = None) -> DocsInfo:
    source = text or ""
    info = DocsInfo()
    info.subject = _subject(source)
    info.nmc, info.nmc_note = _nmc(source)
    info.criteria = _criteria(source, tables or [])
    info.factors = _factors(source, tables or [])
    info.required_docs = _required_docs(source, info.factors)
    info.rfi_or_retorg = bool(RFI_RE.search(source))
    if re.search(r"переторж", source, re.IGNORECASE):
        info.procedure_kind = "переторжка"
    elif re.search(r"\brfi\b|запрос\s+информац", source, re.IGNORECASE):
        info.procedure_kind = "RFI"
    else:
        info.procedure_kind = "закупка"
    if not info.factors:
        info.warnings.append(
            "В документации не выделены блок-факторы. Проверка комплектности выполнена по составу заявки."
        )
    if not info.required_docs:
        info.warnings.append("Перечень документов заявки в документации явно не найден.")
    return info


def _subject(text: str) -> str:
    for line in text.splitlines():
        match = SUBJECT_RE.search(line)
        if match:
            return collapse(match.group(1))[:300]
    for line in text.splitlines():
        clean = collapse(line)
        if len(clean) >= 25 and not clean.lower().startswith("приложение"):
            return clean[:300]
    return "Предмет закупки не извлечён из документации"


def _nmc(text: str) -> tuple[float | None, str]:
    lowered = text.lower()
    for label in NMC_LABELS:
        start = 0
        while True:
            pos = lowered.find(label, start)
            if pos < 0:
                break
            window = text[pos : pos + 180]
            if re.search(r"не\s+установ|отсутств", window, re.IGNORECASE):
                return None, "НМЦ не установлена"
            amount = labeled_amount(window, (label,))
            if amount is not None and amount >= Decimal("1000"):
                return float(amount), "НМЦ извлечена из документации"
            start = pos + len(label)
    if re.search(r"нмц[^\n]{0,40}не\s+установ", text, re.IGNORECASE):
        return None, "НМЦ не установлена"
    return None, "НМЦ в документации не найдена"


def _criteria(text: str, tables: list[list[list[str]]]) -> list[Criterion]:
    found: dict[str, Decimal] = {}
    lines = text.splitlines()
    for table in tables:
        for row in table:
            lines.append(" | ".join(cell for cell in row if cell))
    for line in lines:
        lowered = line.lower()
        if not any(marker in lowered for marker in ("критер", "значим", "вес")):
            continue
        weight_match = WEIGHT_RE.search(line)
        if weight_match is None:
            continue
        weight = parse_number(weight_match.group(1))
        if weight is None or weight <= 0 or weight > 100:
            continue
        if "квалификац" in lowered:
            found["qualification"] = weight
        elif "качеств" in lowered:
            found["quality"] = weight
        elif re.search(r"\bцен", lowered):
            found["price"] = weight
    if not found or set(found) == {"price"}:
        return [Criterion("price", "Цена", 100.0)]
    order = (
        ("price", "Цена"),
        ("qualification", "Квалификация участников"),
        ("quality", "Качество предложений"),
    )
    return [Criterion(code, title, float(found[code])) for code, title in order if code in found]


def _factors(text: str, tables: list[list[list[str]]]) -> list[Factor]:
    from_tables = _factors_from_tables(tables)
    if from_tables:
        return _number(from_tables)
    prose = _factors_from_prose(text)
    return _number(prose)


def _factors_from_tables(tables: list[list[list[str]]]) -> list[tuple[str, str, str]]:
    collected: list[tuple[str, str, str]] = []
    for table in tables:
        if not table:
            continue
        header = " ".join(collapse(cell).lower() for cell in table[0])
        if "фактор" not in header and "блокир" not in header and "требован" not in header:
            continue
        if "блок" not in header and "блокир" not in header:
            continue
        for row in table[1:]:
            cells = [collapse(cell) for cell in row]
            cells = [cell for cell in cells if cell]
            if len(cells) < 1:
                continue
            body = cells[1] if len(cells) > 1 and re.fullmatch(r"\d{1,2}", cells[0]) else cells[0]
            if len(body) < 12:
                continue
            confirm = ""
            for cell in cells:
                if re.search(r"справк|форма|лиценз|выписк|копи|акт|документ", cell, re.IGNORECASE):
                    if cell != body:
                        confirm = cell
                        break
            kind = _kind(body)
            collected.append((kind, body[:1500], confirm[:500]))
    return collected


def _factors_from_prose(text: str) -> list[tuple[str, str, str]]:
    lines = text.splitlines()
    start = None
    for index, line in enumerate(lines):
        if BF_HEADER.search(line):
            start = index + 1
            break
    if start is None:
        return []
    collected: list[tuple[str, str, str]] = []
    bucket: list[str] = []
    for line in lines[start:]:
        if bucket and re.match(r"\s*[А-ЯA-Z][А-ЯA-Z \-]{8,}$", line.strip()) and not NUMBERED.match(line):
            break
        if REQUIRED_HEADER.search(line) and collected:
            break
        match = NUMBERED.match(line.strip())
        if match:
            if bucket:
                collected.append(_pack_factor(" ".join(bucket)))
            bucket = [match.group(2)]
            continue
        if bucket and line.strip():
            bucket.append(line.strip())
        elif bucket and not line.strip() and len(" ".join(bucket)) > 40:
            collected.append(_pack_factor(" ".join(bucket)))
            bucket = []
        if len(collected) >= 40:
            break
    if bucket:
        collected.append(_pack_factor(" ".join(bucket)))
    return [item for item in collected if item[1]]


def _pack_factor(raw: str) -> tuple[str, str, str]:
    text = collapse(raw)
    confirm = ""
    match = CONFIRM.search(text)
    if match:
        confirm = collapse(match.group(2))
        text = collapse(text[: match.start()])
    return _kind(text), text[:1500], confirm[:500]


def _kind(text: str) -> str:
    if QUALITY_KIND.search(text):
        return "quality"
    if QUAL_KIND.search(text):
        return "qualification"
    return "general"


def _number(items: list[tuple[str, str, str]]) -> list[Factor]:
    factors: list[Factor] = []
    for index, (kind, text, confirm) in enumerate(items, start=1):
        if len(text) < 12:
            continue
        factors.append(
            Factor(
                number=str(index),
                kind=kind,
                text=text,
                confirm_docs=confirm,
                evaluation="Да/Нет",
            )
        )
    return factors


def _required_docs(text: str, factors: list[Factor]) -> list[str]:
    docs: list[str] = []
    seen: set[str] = set()

    def add(item: str) -> None:
        clean = collapse(item).strip(" ;.")
        key = clean.lower()
        if len(clean) < 6 or key in seen:
            return
        seen.add(key)
        docs.append(clean[:220])

    lines = text.splitlines()
    capture = False
    captured = 0
    for line in lines:
        if REQUIRED_HEADER.search(line):
            capture = True
            rest = REQUIRED_HEADER.split(line, maxsplit=1)[-1]
            match = NUMBERED.match(rest.strip())
            if match:
                add(match.group(2))
                captured += 1
            continue
        if not capture:
            continue
        if BF_HEADER.search(line) and captured:
            break
        if captured and re.match(r"\s*[А-ЯA-Z][А-ЯA-Z \-]{8,}$", line.strip()):
            break
        match = NUMBERED.match(line.strip())
        if match:
            add(match.group(2))
            captured += 1
            continue
        bullet = re.match(r"^\s*[-–•]\s+(.{6,220})$", line.strip())
        if bullet:
            add(bullet.group(1))
            captured += 1
        if captured >= 30:
            break
    for match in FORM_RE.finditer(text):
        add(match.group(1))
    for factor in factors:
        if factor.confirm_docs:
            for part in re.split(r"\s+\d+[\.\)]\s+", factor.confirm_docs):
                add(part)
    return docs[:40]

from __future__ import annotations

import re


STOPWORDS = {
    "наличие",
    "участник",
    "участника",
    "закупки",
    "закупке",
    "закупка",
    "договор",
    "договора",
    "выполнение",
    "выполнения",
    "работ",
    "работы",
    "услуг",
    "услуги",
    "товаров",
    "товара",
    "полный",
    "полном",
    "соответствии",
    "соответствие",
    "требования",
    "требований",
    "документы",
    "документ",
    "копия",
    "копии",
    "форма",
    "форме",
    "приложение",
    "приложения",
    "заказчик",
    "заказчика",
    "поставщик",
    "который",
    "которая",
    "которые",
    "также",
    "либо",
    "этого",
    "этой",
    "быть",
    "должен",
    "должна",
    "должно",
    "должны",
    "если",
    "при",
    "для",
    "или",
    "над",
    "под",
    "без",
    "при",
    "это",
    "как",
    "что",
    "все",
    "всех",
    "него",
    "нее",
    "них",
    "года",
    "год",
    "лет",
    "руб",
    "ндс",
    "менее",
    "более",
    "чем",
    "последние",
    "даты",
    "подачи",
    "заявки",
    "заявка",
    "участие",
    "участия",
}

ORG_RE = re.compile(
    r"\b(ООО|ПАО|АО|ЗАО|ОАО|НАО|АНО|ГУП|МУП|НКО|ИП)\s+[«\"]?"
    r"([А-ЯЁA-Z][А-ЯЁа-яёA-Za-z0-9\-]{1,40}(?:\s+[А-ЯЁA-Z][А-ЯЁа-яёA-Za-z0-9\-]{1,40})?)",
)
INN_RE = re.compile(r"ИНН\s*[:№]?\s*(\d{10}|\d{12})", re.IGNORECASE)
SPACE_RE = re.compile(r"\s+")
TOKEN_RE = re.compile(r"[а-яёa-z0-9]{4,}", re.IGNORECASE)


def collapse(text: str) -> str:
    return SPACE_RE.sub(" ", (text or "").replace("\xa0", " ")).strip()


def tokens(text: str, *, limit: int = 24) -> list[str]:
    found: list[str] = []
    seen: set[str] = set()
    for raw in TOKEN_RE.findall((text or "").lower().replace("ё", "е")):
        if raw in STOPWORDS or raw.isdigit():
            continue
        if raw not in seen:
            seen.add(raw)
            found.append(raw)
        if len(found) >= limit:
            break
    return found


def clean_org(name: str) -> str:
    text = collapse(name).strip(" «»\"'`._-")
    text = re.sub(r"\s+\d{10,12}$", "", text).strip(" «»\"'")
    return text[:180] or "Участник"


def find_orgs(text: str) -> list[str]:
    names: list[str] = []
    seen: set[str] = set()
    for match in ORG_RE.finditer(text or ""):
        raw = f"{match.group(1)} {match.group(2)}"
        raw = re.split(r"\s{2,}|\sИНН\b|\sпо адресу\b", raw, maxsplit=1)[0]
        name = clean_org(raw)
        key = name.lower()
        if key in seen or len(name) < 4:
            continue
        seen.add(key)
        names.append(name)
    return names


def find_inn(text: str) -> str:
    match = INN_RE.search(text or "")
    return match.group(1) if match else ""


def snippet(text: str, needle: str, radius: int = 180) -> str:
    hay = text or ""
    if not needle:
        return ""
    pos = hay.lower().find(needle.lower()[:40])
    if pos < 0:
        return ""
    start = max(0, pos - radius // 4)
    end = min(len(hay), pos + radius)
    return collapse(hay[start:end])[:400]

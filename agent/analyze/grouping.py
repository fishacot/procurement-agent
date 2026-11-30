from __future__ import annotations

import re
from pathlib import Path

from agent.analyze.participants import ParsedFile
from agent.analyze.textutil import clean_org, find_orgs


CATEGORY_RE = re.compile(
    r"юридич|ценов|технич|учред|опыт|кадр|лиценз|финанс|коммерч|форма\b|приложен|скан|документ|устав",
    re.IGNORECASE,
)
ORG_RE = re.compile(r"\b(ООО|ПАО|АО|ЗАО|ОАО|НАО|АНО|ГУП|МУП|НКО|ИП)\b", re.IGNORECASE)
PARTICIPANT_SLOT_RE = re.compile(r"^участник\s*(\d+)\s*$", re.IGNORECASE)
ETP_OOO_RE = re.compile(r"^участник\s*\d+\s*[_\s]+ооо\s*[_]+(.+)$", re.IGNORECASE)
ETP_IP_RE = re.compile(r"^участник\s*\d+\s*[_\s]+ип\s*[_]+(.+)$", re.IGNORECASE)
ETP_STAMP_RE = re.compile(r"_(\d{2})(\d{2})(\d{4})_(\d{2})-(\d{2})", re.IGNORECASE)
GENERIC = {
    "заявки",
    "заявка",
    "bids",
    "участники",
    "документы",
    "docs",
    "прочие",
    "прочие файлы",
}


def bundles(root: Path, parsed: list[ParsedFile]) -> list[tuple[str, list[ParsedFile]]]:
    """Группирует файлы заявок по участникам."""
    slots = _participant_slots(root)
    if slots:
        grouped: dict[str, list[ParsedFile]] = {name: [] for name in slots}
        for item in parsed:
            key = _slot_key(item.rel, slots)
            if key is not None:
                grouped[key].append(item)
        return [(name, grouped[name]) for name in slots if grouped[name]]

    folders = _company_folders(root)
    if folders:
        grouped = {name: [] for name in folders}
        loose: list[ParsedFile] = []
        for item in parsed:
            key = _folder_key(item.rel, folders)
            if key is None:
                loose.append(item)
            else:
                grouped.setdefault(key, []).append(item)
        if len(grouped) == 1:
            only = next(iter(grouped))
            grouped[only].extend(loose)
        else:
            for item in loose:
                org = _org_in_name(item.path.name)
                grouped.setdefault(org or "Прочие файлы", []).append(item)
        return [(name, files) for name, files in grouped.items() if files]

    clustered: dict[str, list[ParsedFile]] = {}
    unnamed: list[ParsedFile] = []
    for item in parsed:
        org = _org_in_name(item.rel)
        if org:
            clustered.setdefault(org, []).append(item)
        else:
            unnamed.append(item)
    if not clustered:
        return [("Участник", parsed)] if parsed else []
    if len(clustered) == 1:
        name = next(iter(clustered))
        clustered[name].extend(unnamed)
    elif unnamed:
        clustered["Прочие файлы"] = unnamed
    return list(clustered.items())


def is_participant_slot(name: str) -> bool:
    return bool(PARTICIPANT_SLOT_RE.match(name.strip()))


def _participant_slots(root: Path) -> list[str]:
    slots: list[tuple[int, str]] = []
    for path in _child_dirs(root):
        match = PARTICIPANT_SLOT_RE.match(path.name.strip())
        if match:
            slots.append((int(match.group(1)), path.name))
    slots.sort(key=lambda item: item[0])
    return [name for _, name in slots]


def _slot_key(rel: str, slots: list[str]) -> str | None:
    parts = Path(rel).parts
    if not parts:
        return None
    if parts[0] in slots:
        return parts[0]
    return None


def _company_folders(root: Path) -> list[str]:
    names: list[str] = []
    for path in _child_dirs(root):
        names.append(path.name)
    if len(names) < 1:
        return []
    category_hits = sum(
        1 for name in names if CATEGORY_RE.search(name) and not ORG_RE.search(name)
    )
    if category_hits >= max(1, (len(names) + 1) // 2):
        return []
    return names


def _child_dirs(root: Path) -> list[Path]:
    dirs: list[Path] = []
    if not root.exists():
        return dirs
    for path in root.iterdir():
        if path.is_dir() and path.name not in {"_unpacked"} and not path.name.startswith("."):
            dirs.append(path)
    return dirs


def _folder_key(rel: str, folders: list[str]) -> str | None:
    parts = Path(rel).parts
    if not parts:
        return None
    if parts[0] in folders and len(parts) > 1:
        return parts[0]
    if len(parts) == 1:
        return None
    return None


def _org_in_name(name: str) -> str | None:
    found = find_orgs(name.replace("_", " ").replace(".", " "))
    if not found:
        return None
    cleaned = clean_org(found[0])
    if cleaned.lower() in GENERIC:
        return None
    return cleaned


def label_from_folder(name: str) -> str:
    text = clean_org(name.replace("_", " "))
    text = re.sub(r"^\d+[\.\)\-\s]+", "", text).strip()
    if text.lower() in GENERIC:
        return "Участник"
    return text or "Участник"


def display_name_from_folder(participant_dir: Path) -> str | None:
    """Имя участника из подпапки выгрузки ЭТП (УчастникN_ООО__Название__дата)."""
    if not participant_dir.is_dir():
        return None
    for child in sorted(participant_dir.iterdir()):
        if not child.is_dir():
            continue
        parsed = _parse_etp_folder(child.name)
        if parsed:
            return parsed
    return None


def submission_received_at(paths: list[str]) -> str:
    """Время подачи с ЭТП из имени папки выгрузки: …__DDMMYYYY_HH-MM."""
    for rel in paths:
        for part in Path(rel).parts:
            compact = part.replace(" ", "")
            if not re.match(r"^участник\d+_", compact, re.IGNORECASE):
                continue
            normalized = part.replace(" ", "_")
            match = ETP_STAMP_RE.search(normalized)
            if match:
                day, month, year, hour, minute = match.groups()
                return f"{day}.{month}.{year} {hour}:{minute}"
    return ""


def display_name_from_paths(paths: list[str]) -> str | None:
    """Если подпапку не видно, имя всё равно в пути файла заявки."""
    for rel in paths:
        for part in Path(rel).parts:
            parsed = _parse_etp_folder(part)
            if parsed:
                return parsed
    return None


def _parse_etp_folder(folder_name: str) -> str | None:
    compact = folder_name.strip().replace(" ", "_")
    ip_match = ETP_IP_RE.match(compact)
    if ip_match:
        tail = re.sub(r"_\d{8}.*$", "", ip_match.group(1)).strip("_")
        return f"ИП_{tail}" if tail else None
    ooo_match = ETP_OOO_RE.match(compact)
    if not ooo_match:
        return None
    tail = ooo_match.group(1)
    tail = re.split(r"__", tail, maxsplit=1)[0]
    tail = re.sub(r"_\d{8}.*$", "", tail).strip("_")
    if not tail:
        return None
    words = [part for part in tail.split("_") if part]
    if len(words) >= 2:
        return _title_company(" ".join(words))
    if len(words) == 1 and words[0].isupper() and len(words[0]) <= 5:
        return f"ООО {words[0]}"
    return f"ООО {_title_company(words[0])}"


def _title_company(text: str) -> str:
    words = text.split()
    if not words:
        return text
    return " ".join(word[:1].upper() + word[1:].lower() if word else word for word in words)

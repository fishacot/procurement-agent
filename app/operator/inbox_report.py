"""inspect_inbox: что реально лежит в docs/bids и сходится ли предмет документации с заявками."""
from __future__ import annotations

import re
from collections import Counter
from pathlib import Path

import openpyxl
from docx import Document

from agent.archives import PARTICIPANT_RE, UNPACKED_DIR
from app.operator.settings import INBOX_ROOT

FOLDER_RE = re.compile(
    r"^участник[\s_]*(?P<num>\d+)_(?P<name>.+?)_(?P<d>\d{2})(?P<m>\d{2})(?P<y>\d{4})_(?P<h>\d{2})-(?P<mi>\d{2})$",
    re.IGNORECASE,
)
SUBJECT_RE = re.compile(
    r"(на\s+(?:право\s+заключения\s+договора\s+на\s+)?(?:поставк\w+|выполнени\w+|оказани\w+)[^.\n]{5,200})",
    re.IGNORECASE,
)
WORD_RE = re.compile(r"[а-яё]{5,}")
STEM_LEN = 6
TOP_STEMS = 20
TEXT_LIMIT = 40_000
PROCEDURAL_STEMS = {
    "постав", "договор", "участн", "заказч", "закупк", "процед", "докуме", "заявки", "заявка",
    "услови", "предло", "требов", "должен", "срок", "оплата", "оплаты", "стоимо", "россий",
    "москва", "москов", "бирже", "биржа", "биржи", "сторон", "обязан", "настоя", "поставщ",
    "покупа", "товара", "товар", "работ", "услуг", "форма", "формы", "цена", "цены", "общая",
    "иного", "также", "случа", "порядо", "указа", "соглас", "приложе", "нашей", "более",
    "менее", "единиц", "количе", "наимен", "наличи", "период", "рублей", "включа",
}
OVERLAP_MISMATCH = 0.15
OPIS_MIN_DATA_CELLS = 3
MAX_LISTED_FILES = 60


def _docx_text(path: Path) -> str:
    doc = Document(str(path))
    chunks = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            chunks.extend(c.text for c in row.cells if c.text.strip())
    return "\n".join(chunks)[:TEXT_LIMIT]


def _xlsx_text(path: Path) -> str:
    wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
    chunks: list[str] = []
    try:
        for ws in wb:
            for row in ws.iter_rows(values_only=True):
                chunks.extend(str(c) for c in row if isinstance(c, str) and c.strip())
            if sum(len(c) for c in chunks) > TEXT_LIMIT:
                break
    finally:
        wb.close()
    return "\n".join(chunks)[:TEXT_LIMIT]


def _read_text(path: Path) -> str:
    suffix = path.suffix.lower()
    try:
        if suffix == ".docx":
            return _docx_text(path)
        if suffix == ".xlsx":
            return _xlsx_text(path)
    except Exception:  # noqa: BLE001 — битый файл не должен ронять инспекцию
        return ""
    return ""


def _stems(text: str) -> Counter[str]:
    counter: Counter[str] = Counter()
    for word in WORD_RE.findall(text.lower()):
        stem = word[:STEM_LEN]
        if stem not in PROCEDURAL_STEMS:
            counter[stem] += 1
    return counter


def _top(counter: Counter[str]) -> list[str]:
    return [stem for stem, _ in counter.most_common(TOP_STEMS)]


def _opis_state(path: Path) -> dict:
    """Опись считается пустой, если в ней нет данных кроме заголовка."""
    try:
        wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
        try:
            cells = [
                c
                for ws in wb
                for row in ws.iter_rows(values_only=True)
                for c in row
                if c not in (None, "")
            ]
        finally:
            wb.close()
    except Exception as exc:  # noqa: BLE001
        return {"readable": False, "error": f"{type(exc).__name__}: {exc}"}
    return {"readable": True, "non_empty_cells": len(cells), "empty": len(cells) < OPIS_MIN_DATA_CELLS}


def _list_files(root: Path) -> list[dict]:
    files = []
    for path in sorted(root.rglob("*")):
        if path.is_file():
            files.append({"path": path.relative_to(root).as_posix(), "size": path.stat().st_size})
    return files


def _docs_section(docs: Path) -> dict:
    files = _list_files(docs)
    nested = [f["path"] for f in files if Path(f["path"]).suffix.lower() in {".7z", ".rar", ".zip"}]
    unpacked = sorted({f["path"].split(f"{UNPACKED_DIR}/")[0] for f in files if UNPACKED_DIR in f["path"]})
    main_text = ""
    subject_lines: list[str] = []
    for item in files:
        name = item["path"]
        if UNPACKED_DIR in name or not name.lower().endswith(".docx"):
            continue
        lowered = name.lower()
        if "закупочная" in lowered or "документация" in lowered or "тз" in lowered:
            text = _read_text(docs / name)
            main_text += "\n" + text
            for match in SUBJECT_RE.findall(text):
                line = " ".join(match.split())
                if line not in subject_lines:
                    subject_lines.append(line)
    return {
        "files": files[:MAX_LISTED_FILES],
        "files_total": len(files),
        "nested_archives": nested,
        "nested_unpacked_dirs": unpacked,
        "subject_lines": subject_lines[:5],
        "_stems": _stems(main_text),
    }


def _participant_section(folder: Path) -> dict:
    match = FOLDER_RE.match(folder.name)
    info: dict = {"folder": folder.name}
    if match:
        info.update(
            number=int(match["num"]),
            name=match["name"].replace("_", " ").strip(),
            received_at=f"{match['d']}.{match['m']}.{match['y']} {match['h']}:{match['mi']}",
        )
    else:
        num = PARTICIPANT_RE.match(folder.name)
        info.update(number=int(num.group(1)) if num else None, name=None, received_at=None)
    files = _list_files(folder)
    info["files"] = files[:MAX_LISTED_FILES]
    info["files_total"] = len(files)
    opis = [f for f in files if "опись" in f["path"].lower() and f["path"].lower().endswith(".xlsx")]
    info["inventory"] = _opis_state(folder / opis[0]["path"]) if opis else None
    info["kp_files"] = [f["path"] for f in files if re.search(r"форма[_\s]*кп|\bкп\b", f["path"], re.I)]
    info["rebid_dirs"] = sorted(
        {f["path"].split("/")[0] for f in files if "/" in f["path"] and "переторж" in f["path"].lower().split("/")[0]}
    )
    info["nested_archives"] = [
        f["path"] for f in files if Path(f["path"]).suffix.lower() in {".7z", ".rar", ".zip"}
    ]
    kp_text = "".join(_read_text(folder / p) for p in info["kp_files"])
    info["_stems"] = _stems(kp_text)
    return info


def inspect_inbox(proc: str) -> dict:
    base = INBOX_ROOT / proc
    docs, bids = base / "docs", base / "bids"
    result: dict = {"procedure": proc, "warnings": []}
    warnings: list[str] = result["warnings"]

    docs_sec = _docs_section(docs) if docs.is_dir() else None
    participants: list[dict] = []
    if bids.is_dir():
        participants = [
            _participant_section(p)
            for p in sorted(bids.iterdir())
            if p.is_dir() and PARTICIPANT_RE.match(p.name)
        ]
        stray = [p.name for p in bids.iterdir() if p.is_file()]
        if stray:
            warnings.append(
                "В bids лежат файлы вне папок участников (вероятно, туда попала документация): "
                + ", ".join(stray[:8])
            )

    if docs_sec is None or docs_sec["files_total"] == 0:
        warnings.append("docs пуст: распакуйте архив документации через unpack_docs_zip.")
    if not participants:
        warnings.append("В bids нет папок участников.")

    numbers = sorted(p["number"] for p in participants if p.get("number") is not None)
    gaps = [n for n in range(1, (numbers[-1] if numbers else 0) + 1) if n not in numbers]
    if gaps:
        warnings.append(
            f"Нет папок участников с номерами {gaps}: уточните, подавали ли они заявки; в отчёте отметьте как «заявка не получена»."
        )
    for p in participants:
        label = p.get("name") or p["folder"]
        inv = p.get("inventory")
        if inv is None:
            warnings.append(f"{label}: нет Описи документов.")
        elif inv.get("empty"):
            warnings.append(f"{label}: Опись документов пустая — состав заявки неизвестен.")
        if not p["kp_files"]:
            warnings.append(f"{label}: нет формы КП (цену взять неоткуда).")
        if p["nested_archives"]:
            warnings.append(f"{label}: во вложенных архивах {p['nested_archives']}; нужна распаковка.")

    cross = None
    if docs_sec and participants:
        docs_top = _top(docs_sec["_stems"])
        bids_stems: Counter[str] = Counter()
        for p in participants:
            bids_stems.update(p["_stems"])
        bids_top = _top(bids_stems)
        shared = sorted(set(docs_top) & set(bids_top))
        union = set(docs_top) | set(bids_top)
        score = round(len(shared) / len(union), 2) if union else None
        mismatch = bool(docs_top and bids_top and score is not None and score < OVERLAP_MISMATCH)
        cross = {
            "docs_top_stems": docs_top,
            "bids_top_stems": bids_top,
            "shared": shared,
            "overlap": score,
            "mismatch_suspected": mismatch,
        }
        if mismatch:
            warnings.append(
                "ПРЕДМЕТ документации и заявок, похоже, РАЗНЫЙ (см. subject_cross_check). "
                "Не запускайте разбор, пока оператор не подтвердит, что архивы от одной процедуры."
            )

    for p in participants:
        p.pop("_stems", None)
    if docs_sec:
        docs_sec.pop("_stems", None)
    result.update(
        docs=docs_sec,
        participants=participants,
        participant_numbers=numbers,
        missing_numbers=gaps,
        subject_cross_check=cross,
    )
    return result

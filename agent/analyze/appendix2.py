from __future__ import annotations

import re
from pathlib import Path

from agent.analyze.models import Factor
from agent.analyze.textutil import collapse

APPENDIX2_NAME = re.compile(r"приложен\w*[\s_\-№]*0*2", re.IGNORECASE)
SHEET_QUAL = re.compile(r"квалиф", re.IGNORECASE)
SHEET_QUALITY = re.compile(r"качеств", re.IGNORECASE)


def find_appendix2_excel(docs_root: Path) -> Path | None:
    candidates: list[Path] = []
    for path in docs_root.rglob("*"):
        if path.suffix.lower() not in {".xlsx", ".xls"}:
            continue
        stem = path.stem.replace("_", " ").replace("-", " ")
        if APPENDIX2_NAME.search(stem):
            candidates.append(path)
    if not candidates:
        return None
    candidates.sort(
        key=lambda item: (
            0 if re.search(r"блок|фактор", item.stem, re.IGNORECASE) else 1,
            len(item.parts),
        )
    )
    return candidates[0]


def load_block_factors(docs_root: Path) -> tuple[Path | None, list[Factor]]:
    path = find_appendix2_excel(docs_root)
    if path is None:
        return None, []
    return path, factors_from_appendix2(path)


def factors_from_appendix2(path: Path) -> list[Factor]:
    from openpyxl import load_workbook

    collected: list[tuple[str, str, str]] = []
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            rows: list[list[str]] = []
            for row in sheet.iter_rows(values_only=True):
                cells = [collapse(str(cell)) if cell is not None else "" for cell in row[:4]]
                if any(cells):
                    rows.append(cells)
            kind = _sheet_kind(sheet_name)
            collected.extend(_parse_sheet(rows, kind))
    finally:
        workbook.close()
    return _number_factors(collected)


def _sheet_kind(sheet_name: str) -> str:
    if SHEET_QUAL.search(sheet_name):
        return "qualification"
    if SHEET_QUALITY.search(sheet_name):
        return "quality"
    return "general"


def _parse_sheet(rows: list[list[str]], kind: str) -> list[tuple[str, str, str]]:
    if len(rows) < 2:
        return []
    items: list[tuple[str, str, str]] = []
    body = ""
    confirm: list[str] = []

    def flush() -> None:
        nonlocal body, confirm
        text = collapse(body)
        if len(text) < 8:
            body = ""
            confirm = []
            return
        docs = collapse(" ".join(confirm))
        items.append((kind, text[:1500], docs[:1500]))
        body = ""
        confirm = []

    for row in rows[1:]:
        col0 = row[0] if len(row) > 0 else ""
        col1 = row[1] if len(row) > 1 else ""
        col2 = row[2] if len(row) > 2 else ""
        if col1:
            flush()
            body = col1
            confirm = [col2] if col2 else []
            continue
        if col2:
            confirm.append(col2)
        elif col0 and body:
            flush()
    flush()
    return items


def _number_factors(items: list[tuple[str, str, str]]) -> list[Factor]:
    factors: list[Factor] = []
    for index, (kind, text, confirm) in enumerate(items, start=1):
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

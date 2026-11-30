"""Чтение и запись книг Excel для оператора сайта.

Чтение: проект и рабочий стол.
Запись: только .xlsx в output процедуры или файл .xlsx прямо на рабочем столе.
"""

from __future__ import annotations

import hashlib
import io
import json
import re
import tempfile
import zipfile
from collections import OrderedDict
from pathlib import Path
from threading import Lock

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple

from agent.extract.readers import document_text
from agent.format_ru import RU_MONEY_FORMAT
from agent.inbox_zip import open_procurement_zip
from agent.storage import InputError
from app.config import DATA_ROOT, ROOT

DESKTOP = Path.home() / "Desktop"
READ_ROOTS = (ROOT, DATA_ROOT, DESKTOP)
MAX_ROWS = 80
MAX_COLS = 24
SCAN_AFTER = 5000
MAX_LIST = 200
MAX_WRITE_ROWS = 2500
FACTOR_STATUSES = (
    "подтверждено", "не соответствует", "не подтверждено", "не применимо",
    "требуется экспертная оценка", "сайт не доступен",
)
MAX_WRITE_COLS = 40
MAX_SHEETS = 12

NAVY = "0E2A47"
WHITE = "FFFFFF"
PALE_GREEN = "C6EFCE"
PALE_PINK = "F4CCCC"
LINE = "D5DEE8"
_MONEY_EXCLUSIONS = ("процент", "доля", "балл", "ранг", "количеств", "срок")
_LOT_PREFIX = re.compile(r"^\s*(?:лот|lot)\s*(?:№\s*)?(.+?)\s*$", re.IGNORECASE)
THIN = Border(
    left=Side(style="thin", color=LINE),
    right=Side(style="thin", color=LINE),
    top=Side(style="thin", color=LINE),
    bottom=Side(style="thin", color=LINE),
)
SECRET_NAMES = {".env", "credentials.json", "id_rsa", "id_rsa.pub"}
_TEXT_CACHE_MAX = 24
_TEXT_CACHE: OrderedDict[tuple[Path, bytes], tuple[str, tuple[str, ...]]] = OrderedDict()
_TEXT_CACHE_LOCK = Lock()


def _file_sha256(path: Path) -> bytes:
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").digest()


def _read_document_text(path: Path) -> tuple[str, list[str]]:
    digest = _file_sha256(path)
    key = path, digest
    with _TEXT_CACHE_LOCK:
        cached = _TEXT_CACHE.get(key)
        if cached is not None:
            _TEXT_CACHE.move_to_end(key)
            return cached[0], list(cached[1])
    text, warnings = document_text(path)
    if _file_sha256(path) != digest:
        raise InputError("Файл изменился во время чтения. Открой его повторно.")
    if not any(warning != "Таблицы PDF добавлены отдельно от текстового слоя." for warning in warnings):
        with _TEXT_CACHE_LOCK:
            _TEXT_CACHE[key] = text, tuple(warnings)
            _TEXT_CACHE.move_to_end(key)
            if len(_TEXT_CACHE) > _TEXT_CACHE_MAX:
                _TEXT_CACHE.popitem(last=False)
    return text, warnings


def _resolved(raw: str) -> Path:
    text = (raw or "").strip()
    if not text:
        raise InputError("Путь пустой.")
    return Path(text).expanduser().resolve()


def _under(path: Path, root: Path) -> bool:
    try:
        path.relative_to(root.resolve())
    except ValueError:
        return False
    return True


def assert_readable(path: Path) -> None:
    if path.name.lower() in SECRET_NAMES or path.suffix.lower() in {".env", ".pem", ".key"}:
        raise InputError("Этот файл читать нельзя.")
    if not any(_under(path, root) for root in READ_ROOTS):
        raise InputError("Чтение разрешено только в папке проекта и на рабочем столе.")
    if not path.exists():
        raise InputError(f"Путь не найден: {path}")


def assert_writable_xlsx(path: Path) -> None:
    if path.suffix.lower() != ".xlsx":
        raise InputError("Писать можно только файл .xlsx.")
    in_output = (
        _under(path, DATA_ROOT / "proc")
        and path.parent.name == "output"
    )
    on_desktop = path.parent == DESKTOP.resolve()
    if not in_output and not on_desktop:
        raise InputError(
            "Запись .xlsx разрешена в output текущей процедуры и в файл прямо на рабочем столе."
        )


def list_folder(raw: str, *, limit: int = 20, offset: int = 0, compact: bool = False) -> dict:
    path = _resolved(raw)
    assert_readable(path)
    if not path.is_dir():
        raise InputError("Нужна папка, не файл.")
    cap = max(1, min(int(limit or 80), MAX_LIST))
    skip = max(0, int(offset or 0))
    rows: list[dict] = []
    seen = 0
    truncated = False
    for child in sorted(path.rglob("*")):
        if not child.is_file():
            continue
        if child.name.lower() in SECRET_NAMES or child.suffix.lower() in {".env", ".pem", ".key"}:
            continue
        if seen < skip:
            seen += 1
            continue
        if len(rows) >= cap:
            truncated = True
            break
        if compact:
            rows.append({"path": child.relative_to(path).as_posix()})
        else:
            rows.append({
                "path": str(child),
                "name": child.name,
                "suffix": child.suffix.lower(),
                "bytes": child.stat().st_size,
            })
        seen += 1
    kept = list(rows)
    while kept:
        preview = {"files": kept}
        if len(json.dumps(preview, ensure_ascii=False)) <= 4800:
            break
        kept.pop()
        truncated = True
    note = ""
    if skip and not kept and not rows:
        note = "Смещение дальше конца списка. Это не пустая папка: файлы были в предыдущих окнах."
    elif not skip and not kept:
        note = "В папке нет файлов."
    elif truncated:
        note = "Список не дочитан. Следующий вызов с offset=next_offset."
    return {
        "path": str(path),
        "offset": skip,
        "shown": len(kept),
        "truncated": truncated,
        "next_offset": skip + len(kept) if truncated else None,
        "paths_relative": compact,
        "note": note,
        "files": kept,
    }


def _embedding_names(path: Path) -> list[str]:
    if path.suffix.lower() != ".xlsx":
        return []
    names: list[str] = []
    try:
        with zipfile.ZipFile(path) as archive:
            for name in archive.namelist():
                lowered = name.lower()
                if "embedding" in lowered or lowered.endswith((".xlsx", ".xls", ".bin")):
                    if lowered.startswith("xl/embeddings/") or "oleobject" in lowered:
                        names.append(name)
    except zipfile.BadZipFile:
        return []
    return names


def _cells(row, max_cols: int, max_cell_chars: int = 300) -> tuple[list[str], bool, bool]:
    values: list[str] = []
    extra = False
    clipped = False
    for index, cell in enumerate(row):
        text = "" if cell is None else str(cell).replace("\n", " ")
        if index < max_cols:
            clipped |= len(text) > max_cell_chars
            values.append(text[:max_cell_chars])
        elif text.strip():
            extra = True
            break
    return values, extra, clipped


def _choose_sheet(names: list[str], requested: str | None) -> str | None:
    if not requested:
        return names[0] if names else None
    if requested in names:
        return requested
    matches = [name for name in names if name.strip().casefold() == requested.strip().casefold()]
    if len(matches) == 1:
        return matches[0]
    raise InputError("Лист не найден. Доступные листы: " + ", ".join(names))


def _sheet_rows(workbook_source, sheet_name: str | None, start_row: int, max_rows: int, max_cols: int, max_cell_chars: int) -> dict:
    book = load_workbook(workbook_source, read_only=True, data_only=True)
    try:
        names = list(book.sheetnames)
        chosen = _choose_sheet(names, sheet_name)
        if chosen is None:
            return {"sheets": [], "rows": [], "truncated": False, "next_start_row": None, "cols_truncated": False}
        sheet = book[chosen]
        begin = max(1, start_row)
        end = begin + max_rows - 1
        rows: list[list[str]] = []
        row_numbers: list[int] = []
        truncated = False
        next_start_row = None
        cols_truncated = False
        cells_truncated = False
        scanned_after = 0
        for index, row in enumerate(sheet.iter_rows(values_only=True), start=1):
            if index < begin:
                continue
            values, extra, clipped = _cells(row, max_cols, max_cell_chars)
            if index > end:
                scanned_after += 1
                if any(value.strip() for value in values) or extra:
                    truncated = True
                    next_start_row = index
                    break
                if scanned_after >= SCAN_AFTER:
                    truncated = True
                    next_start_row = index + 1
                    break
                continue
            cols_truncated |= extra
            cells_truncated |= clipped
            if any(value.strip() for value in values):
                rows.append(values)
                row_numbers.append(index)
        previews: list[dict] = []
        for name in names:
            if name == chosen or len(previews) >= 12:
                continue
            for index, row in enumerate(book[name].iter_rows(max_row=6, max_col=6, values_only=True), start=1):
                values, _extra, _clipped = _cells(row, 6)
                if any(value.strip() for value in values):
                    previews.append({"sheet": name, "row": index, "cells": values})
                    break
        return {
            "sheet": chosen,
            "sheets": names,
            "start_row": begin,
            "truncated": truncated,
            "next_start_row": next_start_row,
            "cols_truncated": cols_truncated,
            "cells_truncated": cells_truncated,
            "other_sheets": previews,
            "row_numbers": row_numbers,
            "rows": rows,
        }
    finally:
        book.close()


def read_xlsx(raw: str, *, sheet: str = "", start_row: int = 1, max_rows: int = 40, max_cols: int = 12, max_cell_chars: int = 1200) -> dict:
    path = _resolved(raw)
    assert_readable(path)
    if not path.is_file() or path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise InputError("Нужен файл .xlsx.")
    rows_cap = max(1, min(int(max_rows or 40), MAX_ROWS))
    cols_cap = max(1, min(int(max_cols or 12), MAX_COLS))
    cell_cap = max(300, min(int(max_cell_chars or 1200), 8000))
    payload = _sheet_rows(path, sheet or None, int(start_row or 1), rows_cap, cols_cap, cell_cap)
    payload["path"] = str(path)
    payload["embeddings"] = _embedding_names(path)
    hints: list[str] = []
    if payload["embeddings"]:
        hints.append(
            "Есть вложенные книги. Открой их через read_embedded_xlsx и листай start_row, пока truncated=false."
        )
    else:
        hints.append(
            "Вложенных книг нет. Числа на видимых листах: перебери sheet и листай start_row, пока truncated=false."
        )
    if payload.get("truncated"):
        hints.append(f"Лист не дочитан. Следующий вызов: start_row={payload.get('next_start_row')}.")
    if payload.get("cols_truncated"):
        hints.append("Справа есть ещё столбцы. Повтори чтение с большим max_cols, непрочитанный столбец не считай пустым.")
    if payload.get("cells_truncated"):
        hints.append("Часть текста ячейки сокращена. Открой нужные строки с большим max_cell_chars.")
    if payload.get("other_sheets"):
        hints.append("Другие листы видны в other_sheets: открой каждый, где может быть спецификация, цена или расценка.")
    payload["hint"] = " ".join(hints)
    ordered = {
        "path": payload["path"],
        "sheet": payload.get("sheet"),
        "sheets": payload.get("sheets"),
        "start_row": payload.get("start_row"),
        "truncated": payload.get("truncated"),
        "next_start_row": payload.get("next_start_row"),
        "cols_truncated": payload.get("cols_truncated"),
        "cells_truncated": payload.get("cells_truncated"),
        "embeddings": payload["embeddings"],
        "hint": payload["hint"],
        "other_sheets": payload.get("other_sheets"),
        "row_numbers": payload.get("row_numbers"),
        "rows": payload.get("rows"),
    }
    return ordered


def _embedded_bytes(parent: Path) -> list[tuple[str, bytes]]:
    found: list[tuple[str, bytes]] = []
    with zipfile.ZipFile(parent) as archive:
        for name in archive.namelist():
            lowered = name.lower()
            if not lowered.startswith("xl/embeddings/"):
                continue
            data = archive.read(name)
            if data[:2] == b"PK":
                found.append((name, data))
                continue
            marker = data.find(b"PK\x03\x04")
            if marker >= 0:
                found.append((name, data[marker:]))
    return found


def read_embedded_xlsx(
    raw: str,
    *,
    index: int = 0,
    sheet: str = "",
    start_row: int = 1,
    max_rows: int = 40,
    max_cols: int = 12,
    max_cell_chars: int = 1200,
) -> dict:
    path = _resolved(raw)
    assert_readable(path)
    if not path.is_file():
        raise InputError("Файл не найден.")
    blobs = _embedded_bytes(path)
    if not blobs:
        return {
            "path": str(path),
            "embeddings": [],
            "truncated": False,
            "note": (
                "Вложенных книг Excel в файле нет. Читай видимые листы через read_xlsx: "
                "перебери sheet и листай start_row, пока truncated=false. "
                "Если форма в PDF, открой её через read_text и тоже листай, пока truncated=false."
            ),
        }
    chosen = max(0, min(int(index or 0), len(blobs) - 1))
    name, data = blobs[chosen]
    rows_cap = max(1, min(int(max_rows or 40), MAX_ROWS))
    cols_cap = max(1, min(int(max_cols or 12), MAX_COLS))
    try:
        cell_cap = max(300, min(int(max_cell_chars or 1200), 8000))
        payload = _sheet_rows(io.BytesIO(data), sheet or None, int(start_row or 1), rows_cap, cols_cap, cell_cap)
    except Exception as exc:
        return {
            "path": str(path),
            "embedding": name,
            "embedding_count": len(blobs),
            "error": f"Вложенную книгу прочитать не удалось: {exc}",
        }
    payload["path"] = str(path)
    payload["embedding"] = name
    payload["embedding_index"] = chosen
    payload["embedding_count"] = len(blobs)
    payload["embedding_names"] = [item[0] for item in blobs]
    return payload


    return payload


def _money(value: object) -> float | str:
    if value is None or value == "":
        return ""
    if isinstance(value, bool):
        return ""
    if isinstance(value, (int, float)):
        return round(float(value), 4)
    text = str(value).strip().replace(" ", "").replace(",", ".")
    try:
        return round(float(text), 4)
    except ValueError:
        return str(value).replace("\n", " ")[:80]


def _header_index(headers: list[str], *needles: str) -> int | None:
    for index, header in enumerate(headers):
        if all(needle in header for needle in needles):
            return index
    return None


def _price_col(headers: list[str], *, unit: bool, with_vat: bool) -> int | None:
    for index, header in enumerate(headers):
        if "ндс" not in header or re.search(r"\bнмц(?:к)?\b|начальн.{0,30}цен|\bсумма\s+ндс\b", header):
            continue
        is_unit = bool(re.search(r"единиц|\bед\s*(?:\.|[,/])|\bза\s+ед\b", header))
        is_total = not is_unit and any(label in header for label in ("объем", "объём", "весь", "итого", "всего", "сумма"))
        if not (is_unit if unit else is_total):
            continue
        if with_vat == bool(re.search(r"\bбез(?:\s+уч[её]та)?\s+ндс\b", header)):
            continue
        if not any(label in header for label in ("стоим", "цен", "итого", "всего", "сумма")):
            continue
        return index
    return None


def _vat_amount_column(headers: list[str]) -> int | None:
    for index, header in enumerate(headers):
        if "ставка" in header or re.search(r"\b(?:с|без|учетом|учётом)\s+ндс\b", header):
            continue
        if re.search(r"\bсумма\s+ндс\b", header) or re.match(r"^ндс\s*\(\d+(?:[,.]\d+)?\s*%\s*\)", header):
            return index
    return None


def _header_of(worksheet) -> tuple[int, list[str]] | None:
    best: tuple[int, list[str]] | None = None
    best_score = 1
    for index, row in enumerate(worksheet.iter_rows(max_row=45, max_col=30, values_only=True), start=1):
        cells = ["" if cell is None else str(cell).replace("\n", " ").strip().lower() for cell in row]
        score = sum(
            1
            for cell in cells
            if any(needle in cell for needle in ("наименование", "потребност", "количеств", "стоим", "цена", "ндс"))
        )
        if score > best_score:
            best_score = score
            best = (index, cells)
    return best


def _as_float(value: object) -> float | None:
    money = _money(value)
    if isinstance(money, float):
        return money
    return None


def read_offer_rows(raw: str, *, sheet: str = "", start_row: int = 1, max_rows: int = 60) -> dict:
    """Компактные строки коммерческого предложения: имя позиции и цены справа от названия."""
    path = _resolved(raw)
    assert_readable(path)
    if not path.is_file() or path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise InputError("Нужен файл .xlsx.")
    cap = max(1, min(int(max_rows or 60), MAX_ROWS))
    book = load_workbook(path, data_only=True)
    try:
        names = list(book.sheetnames)
        chosen = _choose_sheet(names, sheet)
        if chosen is None:
            return {"path": str(path), "sheets": [], "rows": [], "truncated": False}
        worksheet = book[chosen]
        found = _header_of(worksheet)
        if found is None:
            return {
                "path": str(path),
                "sheet": chosen,
                "sheets": names,
                "rows": [],
                "truncated": False,
                "note": "На первых 45 строках нет шапки с наименованием и ценой. Листай read_xlsx или другой лист.",
            }
        header_row, header_cells = found
        name_col = _header_index(header_cells, "наименование")
        qty_col = _header_index(header_cells, "потребност")
        if qty_col is None:
            qty_col = _header_index(header_cells, "количеств")
        if qty_col is None:
            qty_col = _header_index(header_cells, "тираж")
        unit_vat = _price_col(header_cells, unit=True, with_vat=True)
        unit_ex = _price_col(header_cells, unit=True, with_vat=False)
        vat_col = _vat_amount_column(header_cells)
        line_vat = _price_col(header_cells, unit=False, with_vat=True)
        value_columns = (name_col, qty_col, unit_vat, unit_ex, vat_col, line_vat)
        begin = max(header_row + 1, int(start_row or 1))
        rows: list[list] = []
        row_numbers: list[int] = []
        unit_from_line_totals: dict[int, list[float | None]] = {}
        truncated = False
        next_start = None
        for index, row in enumerate(worksheet.iter_rows(max_col=30, values_only=True), start=1):
            if index < begin:
                continue
            values = list(row)
            def pick(column: int | None):
                if column is None or column >= len(values):
                    return ""
                return values[column]
            title = pick(name_col)
            title_text = "" if title is None else str(title).replace("\n", " ").strip()
            if not title_text and _money(pick(unit_vat)) == "":
                continue
            if len(rows) >= cap:
                truncated = True
                next_start = index
                break
            rows.append(
                [
                    title_text[:80],
                    pick(qty_col) if not isinstance(pick(qty_col), str) else str(pick(qty_col))[:40],
                    _money(pick(unit_vat)),
                    _money(pick(unit_ex)),
                    _money(pick(vat_col)),
                    _money(pick(line_vat)),
                ]
            )
            row_numbers.append(index)
            quantity, total, tax = (_as_float(pick(column)) for column in (qty_col, line_vat, vat_col))
            if quantity is not None and quantity > 0 and total is not None and total > 0:
                unit_from_line_totals[index] = [round(total / quantity, 4), round((total - tax) / quantity, 4) if tax is not None else None]
        return {
            "path": str(path),
            "sheet": chosen,
            "sheets": names,
            "header_row": header_row,
            "columns": ["позиция", "количество", "цена за единицу с НДС", "цена за единицу без НДС", "сумма НДС по КП", "стоимость объема с НДС"],
            "source_columns": [
                {"column": column + 1, "header": header_cells[column][:120]} if column is not None else None
                for column in value_columns
            ],
            "unit_from_line_totals": unit_from_line_totals,
            "start_row": begin,
            "truncated": truncated,
            "next_start_row": next_start,
            "hint": "Шум Excel округлён до 4 знаков. Сверь исходные заголовки: число в цене за единицу может быть базовым, "
                    "если надбавки или скидки указаны в соседних колонках. unit_from_line_totals по номеру строки показывает "
                    "[с НДС, без НДС], рассчитанные из общей суммы, количества и суммы НДС. Сверь причину расхождений в read_xlsx. "
                    "Листай start_row, пока truncated=false. Другие листы — в sheets.",
            "rows": rows,
            "row_numbers": row_numbers,
        }
    finally:
        book.close()


def unpack_zip(raw: str) -> dict:
    """Распаковать zip рядом с архивом, если архив в проекте или на рабочем столе."""
    path = _resolved(raw)
    assert_readable(path)
    if not path.is_file() or path.suffix.lower() != ".zip":
        raise InputError("Нужен файл .zip.")
    dest = path.parent / f"{path.stem}_unpacked"
    dest.mkdir(parents=True, exist_ok=True)
    saved: list[str] = []
    skipped = 0
    with open_procurement_zip(path) as archive:
        for info in archive.infolist():
            if info.is_dir():
                continue
            name = info.filename.replace("\\", "/")
            if name.startswith("/") or ".." in name.split("/"):
                skipped += 1
                continue
            target = (dest / name).resolve()
            if not _under(target, dest.resolve()):
                skipped += 1
                continue
            if len(saved) >= 80 or info.file_size > 80 * 1024 * 1024:
                skipped += 1
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(archive.read(info))
            saved.append(str(target))
    return {"zip": str(path), "dest": str(dest), "shown": len(saved), "files": saved,
            "truncated": bool(skipped), "skipped_entries": skipped}


def _quantity_columns(headers: list[str]) -> list[tuple[int, str]]:
    found: list[tuple[int, str]] = []
    for index, header in enumerate(headers):
        if "стоим" in header or "цена" in header or "ндс" in header:
            continue
        if any(label in header for label in ("потребност", "количеств", "тираж", "объем", "объём")):
            found.append((index, header[:80]))
    return found


def _sum_column(worksheet, column: int, start: int, name_col: int | None) -> tuple[float, int]:
    total = 0.0
    count = 0
    for index, row in enumerate(worksheet.iter_rows(max_col=30, values_only=True), start=1):
        if index < start:
            continue
        values = list(row)
        label = " ".join(str(cell).lower() for cell in values if isinstance(cell, str))
        if "итого" in label or "всего" in label:
            continue
        if name_col is not None:
            title = values[name_col] if name_col < len(values) else None
            if title is None or not str(title).strip():
                continue
        number = _as_float(values[column] if column < len(values) else None)
        if number is None:
            continue
        total += number
        count += 1
    return round(total, 4), count


def _first_block_columns(headers: list[str]) -> tuple[list[int], int | None, int | None]:
    """Количество и цены за единицу первого блока, без повторного «заказа №1»."""
    unit_with = [
        index
        for index, header in enumerate(headers)
        if "единиц" in header and "цена" in header and "ндс" in header and "без" not in header
    ]
    unit_without = [
        index
        for index, header in enumerate(headers)
        if "единиц" in header and "цена" in header and "без" in header and "ндс" in header
    ]
    stop = unit_with[1] if len(unit_with) > 1 else len(headers)
    quantities = [
        index
        for index, header in enumerate(headers)
        if index < stop and "заказ" not in header and ("кол-во" in header or "количеств" in header)
    ]
    return quantities, (unit_with[0] if unit_with else None), (unit_without[0] if unit_without else None)


def _first_block_offer(worksheet, header_row: int, headers: list[str], name_col: int | None) -> dict | None:
    quantities, unit_with, unit_without = _first_block_columns(headers)
    if not quantities or unit_with is None:
        return None
    total_with = 0.0
    total_without = 0.0
    rows = 0
    for index, row in enumerate(worksheet.iter_rows(max_col=30, values_only=True), start=1):
        if index <= header_row:
            continue
        values = list(row)
        label = " ".join(str(cell).lower() for cell in values if isinstance(cell, str))
        if "итого" in label or "всего" in label:
            break
        if name_col is not None:
            title = values[name_col] if name_col < len(values) else None
            if title is None or not str(title).strip():
                continue
        qty = 0.0
        for column in quantities:
            number = _as_float(values[column] if column < len(values) else None)
            if number is not None:
                qty += number
        price_with = _as_float(values[unit_with] if unit_with < len(values) else None)
        if price_with is None or qty == 0:
            continue
        total_with += qty * price_with
        if unit_without is not None:
            price_without = _as_float(values[unit_without] if unit_without < len(values) else None)
            if price_without is not None:
                total_without += qty * price_without
        rows += 1
    if rows == 0:
        return None
    return {
        "total": round(total_with, 2),
        "rows": rows,
        "header": "первый блок: количество × цена за единицу с НДС, без повторного заказа",
        "without_total": round(total_without, 2) if total_without else None,
    }


def sheet_sums(raw: str) -> dict:
    """Суммы столбцов количества и денег по каждому листу. Листы между собой не складываются."""
    path = _resolved(raw)
    assert_readable(path)
    if not path.is_file() or path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise InputError("Нужен файл .xlsx.")
    book = load_workbook(path, data_only=True)
    try:
        sheets: list[dict] = []
        for name in book.sheetnames:
            worksheet = book[name]
            found = _header_of(worksheet)
            if found is None:
                sheets.append({"name": name, "quantity": [], "line_with_vat": None, "line_without_vat": None, "vat_amount": None})
                continue
            header_row, headers = found
            name_col = _header_index(headers, "наименование")
            quantities = []
            for column, header in _quantity_columns(headers):
                total, count = _sum_column(worksheet, column, header_row + 1, name_col)
                quantities.append({"header": header, "total": total, "rows": count})
            line_vat_col = _price_col(headers, unit=False, with_vat=True)
            line_ex_col = _price_col(headers, unit=False, with_vat=False)
            vat_col = _vat_amount_column(headers)
            def packed(column: int | None) -> dict | None:
                if column is None:
                    return None
                total, count = _sum_column(worksheet, column, header_row + 1, name_col)
                return {"total": total, "rows": count, "header": headers[column][:80]}
            line_with = packed(line_vat_col)
            line_without = packed(line_ex_col)
            if line_with is None:
                offer = _first_block_offer(worksheet, header_row, headers, name_col)
                if offer is not None:
                    line_with = {"total": offer["total"], "rows": offer["rows"], "header": offer["header"]}
                    if offer.get("without_total") is not None:
                        line_without = {
                            "total": offer["without_total"],
                            "rows": offer["rows"],
                            "header": "первый блок: количество × цена за единицу без НДС",
                        }
            line_vat_amount = None
            if line_with and line_without:
                line_vat_amount = round(line_with["total"] - line_without["total"], 2)
            sheets.append(
                {
                    "name": name,
                    "quantity": quantities,
                    "line_with_vat": line_with,
                    "line_without_vat": line_without,
                    "line_vat_amount": line_vat_amount,
                    "unit_vat_column_sum": packed(vat_col),
                }
            )
        return {
            "path": str(path),
            "sheets": sheets,
            "note": (
                "Суммы ячеек одного листа. Листы между собой не сложены. "
                "line_with_vat — техническая сумма строк. Считай её общей ценой, только если все строки относятся к одному "
                "комплекту или объёму. Альтернативные концепции и комплектации сверяй и выводи по строкам КП отдельно. "
                "Если в КП только цена за единицу, техническая сумма первого блока считается как "
                "количество × цена за единицу. Ячейка «Итого», которая добавляет ещё и заказ №1, ценой заявки не является. "
                "НДС всей поставки по листу — line_vat_amount. "
                "unit_vat_column_sum складывает ячейки колонки НДС. Проверь по шапке, относятся они к единице или ко всему объёму."
            ),
        }
    finally:
        book.close()


def _is_group_sheet(name: str) -> bool:
    lowered = name.lower()
    return "гк" in lowered or "групп" in lowered


def _priced_rows(path: Path) -> list[dict]:
    book = load_workbook(path, data_only=True)
    try:
        collected: list[dict] = []
        names = list(book.sheetnames)
        groups = [name for name in names if _is_group_sheet(name)]
        selected = [name for name in names if name not in groups] or names
        for name in selected:
            worksheet = book[name]
            found = _header_of(worksheet)
            if found is None:
                continue
            header_row, headers = found
            name_col = _header_index(headers, "наименование")
            unit_vat = _price_col(headers, unit=True, with_vat=True)
            nmc_col = _header_index(headers, "нмц")
            if name_col is None or unit_vat is None:
                continue
            seen: dict[str, int] = {}
            for index, row in enumerate(worksheet.iter_rows(max_col=30, values_only=True), start=1):
                if index <= header_row:
                    continue
                values = list(row)
                title = values[name_col] if name_col < len(values) else None
                title_text = "" if title is None else str(title).replace("\n", " ").strip()
                if not title_text or "итого" in title_text.lower() or "всего" in title_text.lower():
                    continue
                price = _as_float(values[unit_vat] if unit_vat < len(values) else None)
                if price is None:
                    continue
                key = f"{name} | {title_text[:80]}"
                seen[key] = seen.get(key, 0) + 1
                if seen[key] > 1:
                    key = f"{key} #{seen[key]}"
                nmc = _as_float(values[nmc_col] if nmc_col is not None and nmc_col < len(values) else None)
                collected.append({"key": key, "with_vat": price, "nmc": nmc})
                if len(collected) >= MAX_WRITE_ROWS - 1:
                    return collected
        return collected
    finally:
        book.close()


def copy_offer_rates(svod: str, offer: str, participant: str, *, passed: list[str] | None = None) -> dict:
    """Переносит расценку и пересчитывает статистику среди прошедших БФ участников."""
    svod_path = _resolved(svod)
    offer_path = _resolved(offer)
    assert_writable_xlsx(svod_path)
    assert_readable(offer_path)
    if not svod_path.is_file():
        raise InputError("Сначала создай книгу write_xlsx, потом переноси расценки.")
    if not offer_path.is_file():
        raise InputError("Файл коммерческого предложения не найден.")
    if offer_path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise InputError(
            "copy_offer_rates принимает Excel (.xlsx, .xlsm). "
            "CSV прочитай через read_text и перенеси только явно подписанные значения."
        )
    name = " ".join(str(participant or "").split())
    if not name:
        raise InputError("Нужно имя участника, как в ранжире.")
    if any(sep in name for sep in ("\\", "/", ":")) or name.lower().endswith((".xlsx", ".xlsm", ".pdf")):
        raise InputError("В copy_offer_rates передай подпись из колонки «Участник» ранжира, не путь к файлу и не имя файла.")
    rows = _priced_rows(offer_path)
    if not rows:
        raise InputError("В книге нет строк с наименованием и ценой за единицу с НДС. Распакуй zip или открой другой файл.")
    book = load_workbook(svod_path)
    try:
        new_sheet = "Сравнение расценок" not in book.sheetnames
        if not new_sheet:
            sheet = book["Сравнение расценок"]
        else:
            sheet = book.create_sheet("Сравнение расценок")
        header = [str(sheet.cell(1, col).value or "") for col in range(1, (sheet.max_column or 0) + 1)]
        while header and not header[-1]:
            header.pop()
        title = f"{name} с НДС"
        if new_sheet:
            header = ["Позиция", "НМЦ с НДС", title, "Среднее", "Минимум", "Максимум", "Демпинг расценки"]
        else:
            if not header or not header[0] or "позици" not in header[0].lower() or any(not item for item in header):
                raise InputError("Лист сравнения имеет сложную шапку. Обнови его через upsert_sheet, сохранив все строки и цены; автоматический перенос не будет удалять данные.")
            if "НМЦ с НДС" not in header:
                sheet.insert_cols(2)
                header.insert(1, "НМЦ с НДС")
            if title not in header:
                insert_at = next((header.index(col) + 1 for col in ("Среднее", "Минимум", "Максимум", "Демпинг расценки") if col in header), len(header) + 1)
                sheet.insert_cols(insert_at)
                header.insert(insert_at - 1, title)
        for summary_title in ("Среднее", "Минимум", "Максимум", "Демпинг расценки"):
            if summary_title not in header:
                insert_at = header.index("Демпинг расценки") + 1 if "Демпинг расценки" in header else len(header) + 1
                sheet.insert_cols(insert_at)
                header.insert(insert_at - 1, summary_title)
        for col, column_title in enumerate(header, start=1):
            _paint(sheet.cell(1, col), column_title, header=True)
        index_by_key: dict[str, int] = {}
        for rindex in range(2, sheet.max_row + 1):
            key = str(sheet.cell(rindex, 1).value or "").strip()
            if key:
                index_by_key[key] = rindex
        columns = {column_title: col for col, column_title in enumerate(header, start=1)}
        for item in rows:
            rindex = index_by_key.get(item["key"])
            if rindex is None:
                rindex = (sheet.max_row or 1) + 1
                _paint(sheet.cell(rindex, 1), item["key"], header=False)
                index_by_key[item["key"]] = rindex
            current_nmc = _as_float(sheet.cell(rindex, columns["НМЦ с НДС"]).value)
            if current_nmc is None and sheet.cell(rindex, columns["НМЦ с НДС"]).value in (None, ""):
                _paint(
                    sheet.cell(rindex, columns["НМЦ с НДС"]),
                    "—",
                    header=False,
                    money=True,
                )
            _paint(sheet.cell(rindex, columns[title]), item["with_vat"], header=False, money=True)
        marked = _mark_rate_rows(sheet, header, passed=passed)
        book.save(svod_path)
    finally:
        book.close()
    return {
        "path": str(svod_path),
        "sheet": "Сравнение расценок",
        "participant": name,
        "rows": len(rows),
        "dumping_rows": marked,
        "note": (
            "Существующие столбцы и цены сохранены. Перенесены цены с НДС и статистика прошедших БФ участников. "
            "НМЦ заполняется по документации заказчика, значения из заявки в неё автоматически не подставляются. "
            "Лист группы не копируется, если в книге есть отдельные листы. "
            "Бледно-зелёная ячейка — расценка ниже конкурента по этой строке. "
            "Демпинг — цена участника более чем на 25% ниже среднего остальных прошедших БФ участников "
            "с этой позицией; собственная цена в сравнение не входит."
        ),
    }


def copy_xlsx(src: str, dest: str) -> dict:
    """Копия готовой книги во второй разрешённый путь, без переписывания ячеек."""
    source = _resolved(src)
    target = _resolved(dest)
    assert_readable(source)
    assert_writable_xlsx(target)
    if not source.is_file() or source.suffix.lower() != ".xlsx":
        raise InputError("Нужен существующий файл .xlsx.")
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_bytes(source.read_bytes())
    return {"path": str(target), "copied_from": str(source), "bytes": target.stat().st_size}


def _mark_rate_rows(sheet, header: list[str], *, passed: list[str] | None = None) -> int:
    columns = {title: col for col, title in enumerate(header, start=1)}
    dump_column = columns.get("Демпинг расценки")
    average_column = columns.get("Среднее")
    minimum_column = columns.get("Минимум")
    maximum_column = columns.get("Максимум")
    price_cols = [
        (title[: -len(" с НДС")], columns[title])
        for title in header
        if title.endswith(" с НДС") and not title.lower().startswith("нмц")
    ]
    passed_names = {" ".join(str(name).split()).casefold() for name in (passed or []) if str(name).strip()}
    pale = PatternFill("solid", fgColor=PALE_GREEN)
    plain = PatternFill(fill_type=None)
    dumping_rows = 0
    for rindex in range(2, sheet.max_row + 1):
        prices: list[tuple[str, float, object]] = []
        for participant, column in price_cols:
            cell = sheet.cell(rindex, column)
            number = _as_float(cell.value)
            if number is None:
                cell.fill = plain
                continue
            prices.append((participant, number, cell))
        cheapest = min((price for _, price, _cell in prices), default=None)
        unique_cheap = cheapest is not None and sum(1 for _name, price, _cell in prices if price == cheapest) == 1
        for _participant, price, cell in prices:
            cell.fill = pale if unique_cheap and price == cheapest else plain

        eligible = [
            (participant, price)
            for participant, price, _cell in prices
            if " ".join(participant.split()).casefold() in passed_names
        ]
        eligible_values = [price for _participant, price in eligible]
        if average_column:
            _paint(
                sheet.cell(rindex, average_column),
                sum(eligible_values) / len(eligible_values) if eligible_values else "—",
                header=False,
                money=True,
            )
        if minimum_column:
            _paint(
                sheet.cell(rindex, minimum_column),
                min(eligible_values) if eligible_values else "—",
                header=False,
                money=True,
            )
        if maximum_column:
            _paint(
                sheet.cell(rindex, maximum_column),
                max(eligible_values) if eligible_values else "—",
                header=False,
                money=True,
            )

        dumping: list[str] = []
        for participant, price in eligible:
            other_prices = [other_price for other_name, other_price in eligible if other_name != participant]
            if other_prices and price < (sum(other_prices) / len(other_prices)) * 0.75:
                dumping.append(participant)
        if dumping:
            dumping_rows += 1
        if dump_column:
            text = ", ".join(dumping) if dumping else ("нет" if len(eligible) > 1 else "—")
            _paint(sheet.cell(rindex, dump_column), text, header=False)
    return dumping_rows


_FORM_NUM = re.compile(r"форм[аы][^\d]{0,12}(\d{1,2})", re.IGNORECASE)


def list_bid_forms(raw: str, *, form_number: int | None = None) -> dict:
    """Какие номера форм лежат в папке каждого участника. Форма №1 — основание для листа общих требований."""
    root = _resolved(raw)
    assert_readable(root)
    if not root.is_dir():
        raise InputError("Нужна папка заявок.")
    if form_number is not None and not 1 <= form_number <= 99:
        raise InputError("Укажи номер формы от 1 до 99.")
    folders = [path for path in sorted(root.iterdir()) if path.is_dir() and not path.name.startswith(("_", "."))]
    if not folders:
        folders = [root]
    participants: list[dict] = []
    for folder in folders[:40]:
        forms: dict[str, list[str]] = {}
        unnumbered_applications = []
        platform_application_parts = []
        for path in sorted(folder.rglob("*")):
            if not path.is_file():
                continue
            if path.suffix.lower() not in {".pdf", ".doc", ".docx", ".rtf", ".xlsx", ".xlsm", ".xls", ".txt"}:
                continue
            numbers = _FORM_NUM.findall(path.name)
            if not numbers and re.search(r"заявка[\s_-]+на[\s_-]+участие", path.stem, re.I):
                if len(unnumbered_applications) < 4:
                    unnumbered_applications.append(str(path))
            if len(platform_application_parts) < 4 and re.fullmatch(
                r"(?:первая|вторая)[\s_-]+часть(?:[\s_-]+заявки)?", path.stem, re.I,
            ):
                platform_application_parts.append(str(path))
            for number in numbers:
                bucket = forms.setdefault(number, [])
                if len(bucket) < 4:
                    bucket.append(str(path))
        participants.append({
            "folder": folder.name, "folder_path": str(folder), "form1": "1" in forms or bool(unnumbered_applications),
            "forms": forms if form_number is None else {str(form_number): forms.get(str(form_number), [])},
            "unnumbered_applications": unnumbered_applications,
            "platform_application_parts": platform_application_parts,
        })
    return {
        "path": str(root),
        "participants": participants,
        "form_number": form_number,
        "note": (
            "form1=true означает только, что в имени файла обнаружена форма №1 или ненумерованная заявка на участие. "
            "В platform_application_parts перечислены возможные выгрузки частей заявки с ЭТП. Сверь заявления и согласия по их тексту. "
            "Отдельно оцени наличие требуемой формы и наличие самих сведений. "
            "Проверь содержимое, подпись и каждый подтверждающий документ для участника и требования. "
            "Одна находка по имени не подтверждает соответствие; при недостатке данных оставь оценку неподтверждённой. "
            "Для документов заказчика указывай «требуется экспертная оценка»."
        ),
    }


def drop_sheets(raw: str, names: list[str]) -> dict:
    """Удаляет названные листы. Последний лист книги не удаляется."""
    path = _resolved(raw)
    assert_writable_xlsx(path)
    if not path.is_file():
        raise InputError("Книга свода не найдена.")
    book = load_workbook(path)
    removed: list[str] = []
    try:
        for name in names:
            title = str(name)
            if title in book.sheetnames and len(book.sheetnames) > 1:
                del book[title]
                removed.append(title)
        kept = list(book.sheetnames)
        book.save(path)
    finally:
        book.close()
    return {"path": str(path), "removed": removed, "sheets": kept}


def _money_columns(rows: list) -> set[int]:
    _header_row, columns = _money_header(rows)
    return columns


def _normalized_label(value: object) -> str:
    return re.sub(r"\s+", " ", str(value or "").replace("ё", "е").lower()).strip()


def _is_money_label(value: object) -> bool:
    text = _normalized_label(value)
    if not text or any(word in text for word in _MONEY_EXCLUSIONS) or "%" in text:
        return False
    money_words = ("цен", "стоим", "нмц", "эконом", "расцен", "руб")
    if any(word in text for word in money_words):
        return True
    if "ставк" in text:
        return False
    return "ндс" in text and any(word in text for word in ("сумм", "начисл", "денеж", "уплат", "итого", "с ндс", "без ндс"))


def _money_header(rows: list) -> tuple[int, set[int]]:
    """Находит строку заголовков и денежные столбцы (индексы столбцов с 1)."""
    best_row = 0
    best_columns: set[int] = set()
    best_score = (0, 0, 0, 0)
    for row_index, row in enumerate(rows[:20]):
        if not isinstance(row, (list, tuple)):
            continue
        columns = {
            col_index
            for col_index, value in enumerate(row, start=1)
            if _is_money_label(value)
        }
        anchors = sum(
            1
            for value in row
            if any(word in _normalized_label(value) for word in ("участник", "наименован", "показател", "позиция", "значение", "ранг"))
        )
        nonempty = sum(1 for value in row if value is not None and str(value).strip())
        score = (len(columns), anchors, nonempty, -row_index)
        if score > best_score:
            best_row, best_columns, best_score = row_index, columns, score
    return best_row, best_columns


def _money_cell_positions(rows: list, sheet_name: str = "") -> set[tuple[int, int]]:
    """Координаты денежных ячеек, индексы строк и столбцов с 0."""
    header_row, columns = _money_header(rows)
    if any(word in _normalized_label(sheet_name) for word in ("расцен", "сравнение цен")):
        header = rows[header_row] if rows and header_row < len(rows) else []
        for index, value in enumerate(header, start=1):
            label = _normalized_label(value)
            if index > 1 and label and not (
                "%" in label or any(word in label for word in (
                    "демпинг", "отклонен", "количеств", "объем", "объём",
                    "комментар", "примечан", "источник", "единица измерения",
                    "номер", "лот", "статус", "сопоставимость", "дата", "инн", "ставка",
                ))
            ):
                columns.add(index)
    positions = {
        (row_index, col_index - 1)
        for row_index, row in enumerate(rows)
        if row_index > header_row and isinstance(row, (list, tuple))
        for col_index in columns
        if col_index <= len(row)
    }
    for row_index, row in enumerate(rows):
        if not isinstance(row, (list, tuple)) or not row:
            continue
        label = next((value for value in row if isinstance(value, str) and value.strip()), "")
        if not _is_money_label(label):
            continue
        header = rows[header_row] if header_row < len(rows) and isinstance(rows[header_row], (list, tuple)) else []
        for col_index in range(1, len(row)):
            column_label = header[col_index] if col_index < len(header) else ""
            column_text = _normalized_label(column_label)
            non_money_column = (
                "%" in column_text
                or any(word in column_text for word in _MONEY_EXCLUSIONS)
                or (any(word in column_text for word in ("объем", "объём")) and not _is_money_label(column_label))
                or ("ндс" in column_text and "ставк" in column_text and not _is_money_label(column_label))
            )
            if not non_money_column:
                positions.add((row_index, col_index))
    return positions


def _money_number(value: object) -> object:
    """Преобразует очевидную текстовую сумму в число, сохраняя прочерк и пояснения."""
    if not isinstance(value, str):
        return value
    text = value.strip().replace("\u00a0", " ").replace("\u202f", " ")
    if not text or text in {"—", "–", "-"}:
        return value
    text = re.sub(r"(?i)(?:₽|руб(?:лей|ля|ль)?\.?)", "", text).strip()
    if not re.fullmatch(r"[+-]?[\d\s.,]+", text):
        return value
    compact = re.sub(r"\s+", "", text)
    if "," in compact and "." in compact:
        if compact.rfind(",") > compact.rfind("."):
            compact = compact.replace(".", "").replace(",", ".")
        else:
            compact = compact.replace(",", "")
    elif "," in compact:
        chunks = compact.split(",")
        if len(chunks) > 2 and all(len(chunk) == 3 for chunk in chunks[1:]):
            compact = "".join(chunks)
        elif len(chunks) == 2:
            compact = ".".join(chunks)
        else:
            return value
    elif compact.count(".") > 1:
        chunks = compact.split(".")
        if all(len(chunk) == 3 for chunk in chunks[1:]):
            compact = "".join(chunks)
        elif len(chunks[-1]) <= 2:
            compact = "".join(chunks[:-1]) + "." + chunks[-1]
        else:
            return value
    try:
        return float(compact)
    except ValueError:
        return value


def _lot_suffix(value: object) -> str | None:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        number = str(int(value)) if float(value).is_integer() else str(value)
        return number
    text = str(value or "").strip()
    match = _LOT_PREFIX.match(text)
    if match:
        suffix = match.group(1).strip().rstrip(" .:")
        return suffix or None
    if re.fullmatch(r"\d+(?:[.,]\d+)*", text):
        return text
    return None


def _lot_heading(value: object) -> bool:
    return bool(_LOT_PREFIX.match(str(value or "")))


def _lot_sort_key(value: str) -> tuple[tuple[int, object], ...]:
    return tuple(
        (0, int(part)) if part.isdigit() else (1, part.casefold())
        for part in re.split(r"(\d+)", value)
        if part
    )


def _group_lot_summary(title: str, rows: list) -> list:
    """Нормализует лист «Свод КП» в блоки по лотам, сохраняя исходные строки."""
    normalized_title = _normalized_label(title)
    if "свод" not in normalized_title or not ("кп" in normalized_title or "коммерческ" in normalized_title):
        return rows
    if not rows:
        return rows
    header_index = None
    for index, row in enumerate(rows[:20]):
        if not isinstance(row, (list, tuple)):
            continue
        candidate = [_normalized_label(value) for value in row]
        if any("участник" in value for value in candidate) and any("наименован" in value for value in candidate) and any(
            value == "лот" or value.startswith("лот ") for value in candidate
        ):
            header_index = index
            break
    if header_index is None:
        return rows
    headers = [_normalized_label(value) for value in rows[header_index]]
    name_col = next((index for index, value in enumerate(headers) if "наименован" in value), None)
    lot_col = next((index for index, value in enumerate(headers) if value == "лот" or value.startswith("лот ")), None)
    if name_col is None or lot_col is None:
        return rows

    grouped: dict[str, list[list]] = {}
    suffixes: dict[str, str] = {}
    width = max((len(row) for row in rows[header_index:] if isinstance(row, (list, tuple))), default=0)
    for row in rows[header_index + 1:]:
        if not isinstance(row, (list, tuple)):
            return rows
        if not any(value is not None and str(value).strip() for value in row):
            continue
        lot_value = row[lot_col] if lot_col < len(row) else None
        if lot_value is None or not str(lot_value).strip():
            name_value = row[name_col] if name_col < len(row) else None
            if _lot_heading(name_value):
                if any(value is not None and str(value).strip() for index, value in enumerate(row) if index != name_col):
                    return rows
                continue
            # Строка без лота может содержать итог или примечание. Не перемещаем её наугад.
            return rows
        suffix = _lot_suffix(lot_value)
        if suffix is None:
            return rows
        key = suffix.casefold()
        suffixes.setdefault(key, suffix)
        grouped.setdefault(key, []).append(list(row))
    if not grouped:
        return rows
    # The active prompt requires lot blocks only when the procedure has multiple lots.
    if len(grouped) == 1:
        return rows

    arranged = [list(row) for row in rows[:header_index + 1]]
    for group_index, key in enumerate(sorted(grouped, key=lambda item: _lot_sort_key(suffixes[item]))):
        if group_index:
            arranged.append([""] * width)
        heading = [""] * width
        heading[name_col] = f"ЛОТ {suffixes[key]}".upper()
        arranged.append(heading)
        arranged.extend(grouped[key])
    return arranged


def _lot_summary_price_highlights(sheet, header_row: int, headers: list) -> dict[str, str | None]:
    """Return the expected price colors for each cell in the offer summary."""
    title = _normalized_label(sheet.title)
    if "свод" not in title or not ("кп" in title or "коммерческ" in title):
        return {}
    columns = {_normalized_label(value): index for index, value in enumerate(headers, 1)}
    lot_column = columns.get("лот")
    price_column = columns.get("цена с ндс")
    if lot_column is None or price_column is None:
        return {}
    currency_column = columns.get("валюта")
    participant_column = columns.get("участник")
    name_column = columns.get("наименование")
    admission_column = columns.get("статус допуска")
    use_column = columns.get("учет кп")
    money_columns = [columns[label] for label in ("цена с ндс", "цена без ндс", "сумма ндс") if label in columns]
    lots = {}
    highlights = {}
    for row in range(header_row + 1, sheet.max_row + 1):
        price = sheet.cell(row, price_column)
        lot = _lot_suffix(sheet.cell(row, lot_column).value)
        admission = _normalized_label(sheet.cell(row, admission_column).value) if admission_column else ""
        decision = _normalized_label(sheet.cell(row, use_column).value) if use_column else ""
        for column in money_columns:
            cell = sheet.cell(row, column)
            highlights[cell.coordinate] = (
                PALE_PINK if admission == "отклонен" and cell.data_type in {"n", "f"} and cell.value is not None
                else None
            )
        if admission_column:
            if admission != "допущен" or (use_column and decision != "учтено"):
                continue
        elif lot is None:
            continue
        currency = _normalized_label(sheet.cell(row, currency_column).value) if currency_column else ""
        participant = _normalized_label(sheet.cell(row, participant_column).value) if participant_column else ""
        if not participant and name_column:
            participant = _normalized_label(sheet.cell(row, name_column).value)
        lot_key = str(int(lot)) if lot and lot.isdigit() else (lot or "").casefold()
        lots.setdefault(lot_key, []).append((price, currency, participant))

    for offers in lots.values():
        if not admission_column and len(offers) < 2:
            continue
        participants = {participant for _, _, participant in offers}
        if "" in participants or (not admission_column and len(participants) != len(offers)):
            continue
        currencies = {currency for _, currency, _ in offers}
        if currency_column and ("" in currencies or len(currencies) != 1):
            continue
        if any(cell.data_type != "n" or not isinstance(cell.value, (int, float))
               or not (0 < cell.value < float("inf")) for cell, _, _ in offers):
            continue
        minimum = min(cell.value for cell, _, _ in offers)
        cheapest = [cell for cell, _, _ in offers if cell.value == minimum]
        if len(cheapest) == 1:
            highlights[cheapest[0].coordinate] = PALE_GREEN
    return highlights


def _lot_price_color(cell) -> str | None:
    fill = cell.fill
    if fill.patternType == "solid" and fill.fgColor.type == "rgb":
        color = fill.fgColor.rgb[-6:].upper()
        if color in {PALE_GREEN, PALE_PINK}:
            return color
    return None


def _mark_lot_summary_prices(sheet, header_row: int, headers: list) -> None:
    for address, expected in _lot_summary_price_highlights(sheet, header_row, headers).items():
        cell = sheet[address]
        if _lot_price_color(cell) != expected:
            cell.fill = PatternFill("solid", fgColor=expected) if expected else PatternFill()


def _paint(cell, value, *, header: bool, money: bool = False, section: bool = False) -> None:
    cell.value = value
    if cell.parent.title == "Вопросы закупщику" and isinstance(value, str):
        cell.data_type = "s"
    cell.alignment = Alignment(wrap_text=True, vertical="center")
    cell.border = THIN
    if money and ((isinstance(value, (int, float)) and not isinstance(value, bool)) or (isinstance(value, str) and value.startswith("="))):
        cell.number_format = RU_MONEY_FORMAT
    if header:
        cell.font = Font(name="Calibri", bold=True, color=WHITE, size=11)
        cell.fill = PatternFill("solid", fgColor=NAVY)
    else:
        cell.font = Font(name="Calibri", color="1C2833", size=11, bold=section)


def _pivot_factor_rows(title: str, rows: list) -> list:
    if not rows or not isinstance(rows[0], list) or not any(
        word in _normalized_label(title) for word in ("блок-фактор", "квалификац", "общие требования")
    ):
        return rows
    header = [_normalized_label(cell) for cell in rows[0]]
    participant = next((index for index, cell in enumerate(header) if cell == "участник"), None)
    requirement = next((index for index, cell in enumerate(header) if cell.startswith(("требован", "критери"))), None)
    status = next((index for index, cell in enumerate(header) if cell in {"статус", "оценка"}), None)
    evidence = next((index for index, cell in enumerate(header) if cell.startswith(("основан", "источник"))), None)
    columns = participant, requirement, status, evidence
    if None in columns or "лот" in header:
        return rows
    if any(index not in columns and value and not value.endswith("статус") for index, value in enumerate(header)):
        return rows
    participants = {}
    criteria = {}
    notes = []
    for row in rows[1:]:
        if not isinstance(row, list):
            return rows
        if len(row) <= max(columns) or not row[requirement]:
            content = " ".join(str(cell) for cell in row if cell)
            if content:
                notes.append(["* " + content])
            continue
        name, criterion = str(row[participant] or "").strip(), str(row[requirement]).strip()
        if not name or not criterion:
            return rows
        participants[name] = None
        entry = criteria.setdefault(_normalized_label(criterion), (criterion, {}))
        value = row[status], row[evidence]
        if name in entry[1] and entry[1][name] != value:
            return rows
        entry[1][name] = value
    if not 2 <= len(participants) <= MAX_WRITE_COLS - 2 or not criteria:
        return rows
    result = [["Требование", *participants, "Основания по участникам"]]
    for criterion, values in criteria.values():
        statuses = [values.get(name, ("не оценено", None))[0] for name in participants]
        notes_by_name = [f"{name}: {source}" for name, (_, source) in values.items() if source]
        result.append([criterion, *statuses, "\n".join(notes_by_name)])
    return result + notes


def _write_sheet(book: Workbook, spec: dict, *, replace_active: bool) -> str:
    title = str(spec.get("name") or "Лист")[:31] or "Лист"
    rows = spec.get("rows") or []
    if not isinstance(rows, list):
        raise InputError(f"Лист «{title}»: rows должен быть списком строк.")
    if len(rows) > MAX_WRITE_ROWS:
        raise InputError(f"Лист «{title}»: не больше {MAX_WRITE_ROWS} строк за один вызов.")
    pivoted = _pivot_factor_rows(title, rows)
    factor_grid = pivoted is not rows
    rows = _group_lot_summary(title, pivoted)
    if len(rows) > MAX_WRITE_ROWS:
        raise InputError(f"Лист «{title}» после группировки по лотам превышает лимит {MAX_WRITE_ROWS} строк.")
    money_positions = _money_cell_positions(rows, title)
    _header_row, money_cols = _money_header(rows)
    headers = rows[_header_row] if rows and isinstance(rows[_header_row], (list, tuple)) else []
    name_col = next((index for index, value in enumerate(headers) if "наименован" in _normalized_label(value)), None)
    if factor_grid:
        name_col = 0
    lot_col = next((index for index, value in enumerate(headers) if _normalized_label(value) == "лот" or _normalized_label(value).startswith("лот ")), None)
    participant_col = next((index for index, value in enumerate(headers) if "участник" in _normalized_label(value)), None)
    if replace_active:
        sheet = book.active
        sheet.title = title
    else:
        sheet = book.create_sheet(title)
    for rindex, row in enumerate(rows, start=1):
        if not isinstance(row, list):
            raise InputError(f"Лист «{title}», строка {rindex}: нужна список ячеек.")
        if len(row) > MAX_WRITE_COLS:
            raise InputError(f"Лист «{title}»: не больше {MAX_WRITE_COLS} столбцов.")
        for cindex, value in enumerate(row, start=1):
            if isinstance(value, bool) or value is None:
                stored = "" if value is None else value
            else:
                stored = value
            money = (rindex - 1, cindex - 1) in money_positions
            if money:
                stored = _money_number(stored)
            section = (
                name_col is not None
                and lot_col is not None
                and cindex - 1 == name_col
                and lot_col < len(row)
                and (row[lot_col] is None or not str(row[lot_col]).strip())
                and _lot_heading(value)
            )
            _paint(
                sheet.cell(rindex, cindex),
                stored,
                header=rindex == _header_row + 1,
                money=money or (rindex - 1 > _header_row and cindex in money_cols),
                section=section,
            )
        height = 32 if rindex == _header_row + 1 else 22
        if name_col is not None and name_col < len(row):
            label = str(row[name_col] or "")
            if len(label) > 42:
                height = max(height, min(88, 22 * ((len(label) + 41) // 42)))
        if factor_grid and rindex > _header_row + 1 and len(row) == len(headers):
            height = max(height, min(360, 16 * max((len(str(row[0])) + 57) // 58, (len(str(row[-1])) + 75) // 76)))
        sheet.row_dimensions[rindex].height = height
    width = max((len(row) for row in rows), default=1)
    for col in range(1, width + 1):
        size = 42 if col - 1 == name_col else 28 if col - 1 == participant_col else 12 if col - 1 == lot_col else 22
        if factor_grid and col in {1, width}:
            size = 60 if col == 1 else 78
        sheet.column_dimensions[get_column_letter(col)].width = size
    _mark_lot_summary_prices(sheet, _header_row + 1, headers)
    sheet.freeze_panes = f"A{_header_row + 2}"
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    return title


def write_xlsx(raw: str, sheets: list) -> dict:
    path = _resolved(raw)
    assert_writable_xlsx(path)
    if not isinstance(sheets, list) or not sheets:
        raise InputError("Передай список sheets с хотя бы одним листом.")
    if len(sheets) > MAX_SHEETS:
        raise InputError(f"Не больше {MAX_SHEETS} листов за один вызов. Остальные добавь через upsert_sheet.")
    path.parent.mkdir(parents=True, exist_ok=True)
    book = Workbook()
    titles = []
    for index, spec in enumerate(sheets):
        if not isinstance(spec, dict):
            raise InputError("Каждый лист — объект {name, rows}.")
        titles.append(_write_sheet(book, spec, replace_active=index == 0))
    book.save(path)
    book.close()
    return {"path": str(path), "sheets": titles, "bytes": path.stat().st_size}


def _factor_row_keys(rows: list) -> set[str] | None:
    for row_index, row in enumerate(rows[:8]):
        if not isinstance(row, (tuple, list)):
            continue
        columns = [
            index for index, cell in enumerate(row)
            if _normalized_label(cell).startswith(("требован", "блок-фактор", "критери"))
        ]
        if len(columns) != 1:
            continue
        column = columns[0]
        return {
            _normalized_label(item[column])[:60]
            for item in rows[row_index + 1:]
            if isinstance(item, (tuple, list)) and column < len(item) and _normalized_label(item[column])
            and not _normalized_label(item[column]).startswith("*")
        }
    return None


def bind_requirement_rows(spec: dict, source: Path, sheet: str, column: int) -> dict:
    assert_readable(source)
    if source.suffix.lower() not in {".xlsx", ".xlsm"} or not 1 <= column <= MAX_WRITE_COLS:
        raise InputError("Для требований укажи колонку исходного Excel.")
    rows = spec.get("rows")
    if not isinstance(rows, list) or not rows or not isinstance(rows[0], list):
        raise InputError("Передай заголовок и строки с номерами требований.")
    bound = [rows[0]]
    book = load_workbook(source, read_only=True, data_only=True)
    try:
        chosen = _choose_sheet(book.sheetnames, sheet)
        if chosen is None:
            raise InputError("Исходный лист с требованиями не найден.")
        page = book[chosen]
        for row in rows[1:]:
            if not isinstance(row, list) or not row:
                raise InputError("Каждая строка должна начинаться номером строки исходного листа.")
            if type(row[0]) is not int or not 1 <= row[0] <= MAX_WRITE_ROWS:
                raise InputError("Вместо текста укажи точный номер строки требования в исходном Excel.")
            original = page.cell(row[0], column).value
            if not isinstance(original, str) or not original.strip() or original.startswith("="):
                raise InputError(f"В строке {row[0]} исходного листа нет текста требования.")
            bound.append([original, *row[1:]])
    finally:
        book.close()
    return {**spec, "rows": bound}


def upsert_sheet(raw: str, sheet: dict, *, source_bound: bool = False) -> dict:
    path = _resolved(raw)
    assert_writable_xlsx(path)
    if not isinstance(sheet, dict):
        raise InputError("sheet — объект {name, rows}.")
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.is_file():
        book = load_workbook(path)
        title = str(sheet.get("name") or "Лист")[:31]
        if title in book.sheetnames:
            if not source_bound and any(word in _normalized_label(title) for word in ("блок-фактор", "бф_", "квалификац", "общие требования")):
                previous = list(book[title].values)
                replacement = sheet.get("rows") or []
                replaced_requirements = False
                if isinstance(replacement, list):
                    old_keys, new_keys = _factor_row_keys(previous), _factor_row_keys(replacement)
                    if old_keys is not None and new_keys is not None:
                        replaced_requirements = not old_keys.issubset(new_keys)
                    else:
                        before = sum(any(cell is not None and cell != "" for cell in row) for row in previous)
                        replaced_requirements = len(replacement) < before
                if replaced_requirements:
                    book.close()
                    raise InputError("Замена удалит строки требований. Сохрани каждое уникальное требование или исправь отдельные ячейки через patch_sheet_cells.")
            del book[title]
        titles = [_write_sheet(book, sheet, replace_active=False)]
    else:
        book = Workbook()
        titles = [_write_sheet(book, sheet, replace_active=True)]
    count = len(book.sheetnames)
    book.save(path)
    book.close()
    return {"path": str(path), "upserted": titles, "bytes": path.stat().st_size, "sheet_count": count}


def patch_sheet_cells(raw: str, sheet: str, cells: list[dict], *, append_headers: list[str] | None = None) -> dict:
    path = _resolved(raw)
    assert_writable_xlsx(path)
    headers = [] if append_headers is None else append_headers
    if not isinstance(headers, list) or len(headers) > 8 or any(
        not isinstance(label, str) or not label.strip() or label.lstrip().startswith("=") for label in headers
    ):
        raise InputError("Для добавления столбцов передай до восьми текстовых заголовков в append_headers.")
    if not path.is_file() or not isinstance(cells, list) or len(cells) > 80 or not (cells or headers):
        raise InputError("Нужна существующая книга и до 80 правок или список добавляемых столбцов.")
    book = load_workbook(path)
    temporary = None
    updated_addresses = []
    try:
        if sheet not in book.sheetnames:
            raise InputError("Лист не найден. Передай имя из read_xlsx.")
        page = book[sheet]
        edits = []
        for edit in cells:
            if not isinstance(edit, dict) or "value" not in edit:
                raise InputError("Для каждой правки передай value и адрес Excel (address) или row и column.")
            value = edit["value"]
            if "status" in edit:
                status = edit["status"]
                if status not in FACTOR_STATUSES or (value is not None and not isinstance(value, str)):
                    raise InputError("Для оценки выбери допустимый status, а в value передай текст основания или null.")
                value = f"{status}: {value.strip()}" if value and value.strip() else status
            address = edit.get("address")
            if address is not None:
                if not isinstance(address, str) or not re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]{0,6}", address.strip(), re.I):
                    raise InputError("Укажи адрес одной ячейки Excel, например F2.")
                row, column = coordinate_to_tuple(address.strip().upper())
            else:
                row, column = edit.get("row"), edit.get("column")
            if type(row) is not int or type(column) is not int or not (
                1 <= row <= min(page.max_row, MAX_WRITE_ROWS) and 1 <= column <= MAX_WRITE_COLS
            ):
                raise InputError(
                    f"Лист «{page.title}» содержит {page.max_row} строк и {page.max_column} столбцов. "
                    "Для добавления строк или разворота таблицы используй upsert_sheet и сохрани существующие требования."
                )
            if value is not None and not isinstance(value, (str, int, float, bool)):
                raise InputError("Значение ячейки должно быть текстом, числом или null.")
            if "replace" in edit:
                previous = page.cell(row, column).value
                fragment = edit["replace"]
                if "status" in edit or not isinstance(fragment, str) or not fragment or not isinstance(value, str):
                    raise InputError("Для замены фрагмента укажи replace и новый текст в value.")
                if not isinstance(previous, str) or previous.startswith("=") or previous.count(fragment) != 1:
                    raise InputError("Фрагмент replace должен встречаться ровно один раз в текущем тексте ячейки.")
                value = previous.replace(fragment, value, 1)
            edits.append((row, column, value))
        old_width = page.max_column
        if not headers:
            new_labels = {column: value for row, column, value in edits if row == 1 and column > old_width}
            if new_labels and sorted(new_labels) == list(range(old_width + 1, max(new_labels) + 1)):
                headers = [new_labels[column] for column in sorted(new_labels)]
        if headers:
            if len(headers) > 8 or any(not isinstance(label, str) or not label.strip() or label.lstrip().startswith("=") for label in headers):
                raise InputError("Новые столбцы должны иметь текстовые заголовки.")
            names = [_normalized_label(label) for label in headers]
            previous = {_normalized_label(cell.value) for cell in page[1]}
            if old_width + len(headers) > MAX_WRITE_COLS or len(set(names)) != len(names) or previous.intersection(names):
                raise InputError("Новые заголовки не должны повторяться, количество столбцов ограничено.")
            used_rows = [row for row in range(2, min(page.max_row, MAX_WRITE_ROWS) + 1)
                         if any(cell.value not in (None, "") for cell in page[row])]
            for column, label in enumerate(headers, old_width + 1):
                _paint(page.cell(1, column), label.strip(), header=True)
                for row in used_rows:
                    _paint(page.cell(row, column), "—", header=False)
        for row, column, value in edits:
            if column > old_width + len(headers):
                raise InputError("Для новых столбцов справа передай заголовки через append_headers или в ячейках первой строки.")
            cell = page.cell(row, column)
            cell.value = value
            if page.title == "Вопросы закупщику" and isinstance(value, str):
                cell.data_type = "s"
            updated_addresses.append(cell.coordinate)
        rows = list(page.values)
        positions = _money_cell_positions(rows, sheet)
        for row, column in positions:
            cell = page.cell(row + 1, column + 1)
            cell.value = _money_number(cell.value)
            if cell.data_type in {"n", "f"} and cell.value is not None:
                cell.number_format = RU_MONEY_FORMAT
        if rows:
            header_row, _ = _money_header(rows)
            _mark_lot_summary_prices(page, header_row + 1, rows[header_row])
        with tempfile.NamedTemporaryFile(dir=path.parent, suffix=".xlsx", delete=False) as stream:
            temporary = Path(stream.name)
        book.save(temporary)
        book.close()
        temporary.replace(path)
    finally:
        book.close()
        if temporary is not None:
            temporary.unlink(missing_ok=True)
    return {"path": str(path), "sheet": sheet, "updated_cells": len(cells), "updated_addresses": updated_addresses,
            "appended_headers": headers, "bytes": path.stat().st_size}


TEXT_SUFFIXES = {".pdf", ".doc", ".docx", ".rtf", ".txt", ".md", ".html", ".htm", ".csv", ".json", ".xml", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}


def read_text(raw: str, *, start: int = 0, max_chars: int = 6000, find: str = "") -> dict:
    path = _resolved(raw)
    assert_readable(path)
    if not path.is_file():
        raise InputError("Нужен файл, не папка.")
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        raise InputError("Книгу Excel открой через read_xlsx и листай start_row, пока truncated=false.")
    if suffix not in TEXT_SUFFIXES:
        raise InputError("read_text читает pdf, doc, docx, rtf, txt, md, html, csv, json, xml и изображения png, jpg, tiff, bmp, webp через OCR.")
    cap = max(500, min(int(max_chars or 6000), 8000))
    begin = max(0, int(start or 0))
    text, warnings = _read_document_text(path)
    term = find.strip()
    if term:
        if not 3 <= len(term) <= 128:
            raise InputError("Для поиска укажи от 3 до 128 символов.")
        match = re.compile(re.escape(term), re.IGNORECASE).search(text, begin)
        if match is None:
            return {"path": str(path), "search_only": True, "find": term, "match_start": None,
                    "extracted_chars": len(text), "warnings": warnings, "text": ""}
        cap = min(cap, 1600)
        begin = max(0, match.start() - cap // 3)
    clipped = text[begin : begin + cap]
    truncated = len(text) > begin + cap
    return {
        "path": str(path),
        "start": begin,
        "chars": len(clipped),
        "extracted_chars": len(text),
        "truncated": truncated,
        "next_start": begin + len(clipped) if truncated else None,
        "warnings": warnings,
        "text": clipped,
        **({"search_only": True, "find": term, "match_start": match.start(), "next_match_start": match.end()} if term else {}),
    }


def tool_result(payload: dict) -> str:
    return json.dumps(payload, ensure_ascii=False)

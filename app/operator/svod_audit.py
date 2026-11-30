"""Аудит свода перед сдачей. Правила общие для любой закупки.

Проверяет уже записанную книгу: не читает заявки заново и не подставляет числа.
Пока есть незакрытые пункты, файл пользователю не сдаётся.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import load_workbook

from agent.analyze.documentation import _nmc
from agent.extract.readers import document_text
from agent.format_ru import fmt_money, q2
from agent.storage import InputError
from app.operator.workbook_tools import (
    RU_MONEY_FORMAT,
    _group_lot_summary,
    _lot_heading,
    _lot_price_color,
    _lot_summary_price_highlights,
    _money_cell_positions,
    _money_number,
    _normalized_label,
    _lot_suffix,
    assert_readable,
    read_offer_rows,
    list_bid_forms,
)

TITLE_ONLY = {
    "блокирующий фактор",
    "блокирующие факторы",
    "блок-фактор",
    "блок-факторы",
    "общие требования",
    "квалификационные требования",
}
EVALUATED = {
    "да",
    "нет",
    "подтверждено",
    "не подтверждено",
    "не подтверждена",
    "оценка не подтверждена",
    "не соответствует",
    "требуется экспертная оценка",
    "сайт не доступен",
    "пройдены",
    "не пройдены",
}
UNREAD_PHRASES = (
    "заявки участника не предоставлены",
    "заявки участников не прочитаны",
    "заявки не прочитаны",
    "участник не прочитан",
    "не назначен без заявки",
)
EXCUSE_RATES = ("не извлеч", "отсутствуют", "вложенн", "не прочитан", "прочитанных файлах нет")


def _norm(value: object) -> str:
    text = "" if value is None else str(value)
    return re.sub(r"\s+", " ", text.replace("\n", " ")).strip().lower()


def _is_dash(value: object) -> bool:
    text = _norm(value)
    return text in {"", "—", "-", "–", "прочерк", "прочерк."}


def _number(value: object) -> float | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = _norm(value).replace(" ", "").replace(",", ".")
    if not text or text in {"—", "-", "–", "прочерк"}:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _has_tail(value: object) -> bool:
    number = _number(value)
    if number is None or isinstance(value, int):
        return False
    return abs(number - round(number, 2)) > 0.001


def _evaluated(value: object) -> bool:
    text = _norm(value)
    if not text or _is_dash(value) or "см. лист" in text:
        return False
    return any(text == item or text.startswith(item) for item in EVALUATED)


def _compact(value: object) -> str:
    return re.sub(r"[^0-9a-zа-я]", "", _norm(value).replace("ё", "е"))


def _named_sheet(book, needle: str):
    for name in book.sheetnames:
        if needle in name.lower():
            return book[name]
    return None


def _is_expert_row(row: list[object]) -> bool:
    requirement = " ".join(_row_text(row[:2]))
    return ("экспертн" in requirement and "групп" in requirement) or (
        "подразделени" in requirement and "заказчик" in requirement
    )


def _skip_factor_row(row: list[object]) -> bool:
    texts = _row_text(row)
    return any(item in TITLE_ONLY or item.startswith("*") or "несоответствие хотя бы" in item for item in texts)


def _score_columns(header: list[object], names: list[str]) -> list[tuple[str, int]]:
    found: list[tuple[str, int]] = []
    for index, cell in enumerate(header):
        compact = _compact(cell)
        alias = re.match(r"^участник\s*№?\s*(\d+)\b", _norm(cell))
        if alias:
            candidates = [
                name for name in names
                if re.search(rf"\(участник\s*№?\s*{alias.group(1)}\)", _norm(name))
            ]
            if len(candidates) == 1:
                found.append((candidates[0], index))
                continue
        for name in names:
            token = _compact(name)
            if len(token) >= 2 and (token == compact or (len(token) >= 6 and token in compact)):
                found.append((name, index))
                break
    return found


def _pale_green(cell) -> bool:
    if cell.fill.patternType != "solid" or cell.fill.fgColor is None:
        return False
    rgb = cell.fill.fgColor.rgb
    return isinstance(rgb, str) and rgb.upper().endswith("C6EFCE")


def _rows(sheet) -> list[list[object]]:
    found: list[list[object]] = []
    for row in sheet.iter_rows(values_only=True):
        values = list(row)
        if any(not _is_dash(cell) for cell in values):
            found.append(values)
    return found


def _cell_location(sheet, cell) -> str:
    heading = str(sheet.cell(1, cell.column).value or "")[:80]
    return f"{cell.coordinate} (строка {cell.row}, столбец {cell.column}, «{heading}»)"


def _sheet(book, *needles: str):
    for name in book.sheetnames:
        lowered = name.lower()
        if any(needle in lowered for needle in needles):
            return book[name]
    return None


def _header_map(row: list[object]) -> dict[str, int]:
    found: dict[str, int] = {}
    for index, cell in enumerate(row):
        text = _norm(cell)
        if text:
            found[text] = index
    return found


def _find_col(headers: dict[str, int], *needles: str) -> int | None:
    for header, index in headers.items():
        if all(needle in header for needle in needles):
            return index
    return None


def _participants(ranking_rows: list[list[object]]) -> list[str]:
    if not ranking_rows:
        return []
    headers = _header_map(ranking_rows[0])
    column = _find_col(headers, "участник")
    if column is None:
        return []
    names: list[str] = []
    for row in ranking_rows[1:]:
        if column >= len(row):
            continue
        text = "" if row[column] is None else str(row[column]).strip()
        if text and not _is_dash(text) and _norm(text) not in {"участник", "итого"}:
            names.append(text)
    return names


def _blob(rows: list[list[object]]) -> str:
    return "\n".join(_norm(cell) for row in rows for cell in row)


def _add(items: list[dict], rule: str, sheet: str, what: str, fix: str, *, cells: list[str] | None = None) -> None:
    item = {"rule": rule, "sheet": sheet, "what": what, "fix": fix}
    if cells:
        item["cells"] = cells
    items.append(item)


def _folder_has_files(raw: str | None) -> bool:
    if not raw:
        return False
    path = Path(raw)
    if not path.is_dir():
        return False
    seen = 0
    for child in path.rglob("*"):
        if not child.is_file():
            continue
        seen += 1
        if seen > 0:
            return True
    return False


_FORM_REFERENCE = re.compile(r"\bформ[аеуы]\s*№?\s*(\d{1,2})\b", re.I)


def _qualification_requirements(docs: str | None) -> tuple[list[str], dict[str, set[str]]]:
    if not docs:
        return [], {}
    root = Path(docs)
    if not root.is_dir():
        return [], {}
    found: list[str] = []
    forms_by_requirement: dict[str, set[str]] = {}
    opened = 0
    for path in sorted(root.rglob("*.xlsx")):
        if opened >= 12:
            break
        opened += 1
        try:
            book = load_workbook(path, read_only=True, data_only=True)
        except Exception:
            continue
        try:
            for name in book.sheetnames:
                lowered = name.lower()
                if not any(token in lowered for token in ("квалификац", "блок", "общие")):
                    continue
                if lowered.startswith("лист") or "варительн" in lowered:
                    continue
                rows = list(book[name].iter_rows(max_row=1000, max_col=8, values_only=True))
                requirement_col = 1
                first = 0
                evidence_col = None
                for index, row in enumerate(rows[:20]):
                    headers = [_norm(cell) for cell in row]
                    candidates = [
                        column for column, header in enumerate(headers)
                        if header in {"блок-фактор", "блокирующий фактор", "требование", "критерий"}
                    ]
                    if candidates:
                        requirement_col, first = candidates[0], index + 1
                        evidence_col = next((column for column, header in enumerate(headers)
                                             if "подтверждающ" in header and "документ" in header), None)
                        break
                for row in rows[first:]:
                    text = str(row[requirement_col] or "").strip()
                    if len(text) >= 8 and _norm(text) not in TITLE_ONLY and not _norm(text).startswith(("приложение", "*")) and "для проведения запроса" not in _norm(text):
                        found.append(text)
                        if evidence_col is not None and "квалификац" in lowered:
                            forms = _FORM_REFERENCE.findall(text + " " + str(row[evidence_col] or ""))
                            forms_by_requirement.setdefault(_norm(text), set()).update(forms)
        finally:
            book.close()
    unique: list[str] = []
    seen: set[str] = set()
    for item in found:
        key = _norm(item)[:80]
        if key in seen or key in TITLE_ONLY:
            continue
        seen.add(key)
        unique.append(item)
    return unique[:30], forms_by_requirement


def _winner_not_assigned(whole: str) -> bool:
    text = _norm(whole)
    return bool(
        "победитель не" in text or "не назначен" in text
        or re.search(r"решени[ея][^.;]{0,60}о победителе (?:нет|отсутствует)", text)
    )


def _someone_passed(rows: list[list[object]]) -> bool:
    if len(rows) < 2:
        return False
    headers = _header_map(rows[0])
    column = None
    for header, index in headers.items():
        if "соответств" in header:
            column = index
            break
    if column is None:
        return False
    for row in rows[1:]:
        if column >= len(row):
            continue
        text = _norm(row[column])
        if text == "пройдены" or (text.startswith("пройдены") and not text.startswith("не ")):
            return True
    return False


def _passed_participants(rows: list[list[object]]) -> set[str]:
    if not rows:
        return set()
    headers = _header_map(rows[0])
    participant_col = _find_col(headers, "участник")
    status_col = next((index for header, index in headers.items() if "соответств" in header), None)
    if participant_col is None or status_col is None:
        return set()
    passed: set[str] = set()
    for row in rows[1:]:
        if participant_col >= len(row) or status_col >= len(row):
            continue
        name = " ".join(str(row[participant_col] or "").split())
        status = _norm(row[status_col])
        if name and (status == "пройдены" or status.startswith("пройдены ")):
            passed.add(name.casefold())
    return passed


def _spec_item_rows(docs: str | None) -> int:
    if not docs:
        return 0
    root = Path(docs)
    if not root.is_dir():
        return 0
    total = 0
    opened = 0
    for path in sorted(root.rglob("*.xlsx")):
        if "спец" not in path.name.lower() and "кп" not in path.name.lower():
            continue
        if opened >= 8:
            break
        opened += 1
        try:
            book = load_workbook(path, read_only=True, data_only=True)
        except Exception:
            continue
        try:
            for name in book.sheetnames:
                if "квалификац" in name.lower() or "общие требован" in name.lower():
                    continue
                for row in book[name].iter_rows(max_row=400, max_col=8, values_only=True):
                    texts = [cell for cell in row if isinstance(cell, str) and len(cell.strip()) > 2]
                    numbers = [_number(cell) for cell in row]
                    if texts and any(number is not None for number in numbers):
                        total += 1
        finally:
            book.close()
    return total


def _audit_money_formats(blockers: list[dict], book, *, calculated_book=None) -> None:
    for sheet in book.worksheets:
        rows = [list(row) for row in sheet.iter_rows(values_only=True)]
        foreign = re.compile(r"(?:\b(?:usd|eur|cny|gbp|доллар\w*|евро|юан\w*|фунт\w*)\b|[$€¥])", re.IGNORECASE)
        if any(foreign.search(str(value or "")) for row in rows[:20] for value in row if isinstance(value, str)):
            _add(
                blockers, "валюта", sheet.title,
                "На листе указана иностранная валюта, а текущий инструмент записи применяет рублёвый формат.",
                "Проверь исходную валюту и настрой соответствующий формат перед выдачей; не подменяй её рублями.",
            )
        positions = _money_cell_positions(rows, sheet.title)
        calculated_sheet = calculated_book[sheet.title] if calculated_book is not None else None
        unresolved = []
        wrong_format = 0
        text_amounts = 0
        example = None
        for row_index, col_index in sorted(positions):
            cell = sheet.cell(row_index + 1, col_index + 1)
            value = cell.value
            if cell.data_type in {"f", "e"} and calculated_sheet is not None:
                cached = calculated_sheet.cell(row_index + 1, col_index + 1)
                if cached.data_type == "e" or isinstance(cached.value, bool) or not isinstance(cached.value, (int, float)):
                    unresolved.append(cell.coordinate)
            if isinstance(value, bool) or value is None:
                continue
            if isinstance(value, (int, float)) or (isinstance(value, str) and value.startswith("=")):
                if cell.number_format != RU_MONEY_FORMAT:
                    wrong_format += 1
                    example = example or cell.coordinate
            elif isinstance(value, str) and isinstance(_money_number(value), float):
                text_amounts += 1
                example = example or cell.coordinate
        if wrong_format or text_amounts:
            details = []
            if wrong_format:
                details.append(f"{wrong_format} числовых ячеек без русского финансового формата")
            if text_amounts:
                details.append(f"{text_amounts} сумм сохранены текстом")
            _add(
                blockers,
                "формат цен",
                sheet.title,
                f"{'; '.join(details)} (пример: {example}).",
                "Перезапиши денежные значения числами через write_xlsx или upsert_sheet. Инструмент поставит формат ₽, два знака после запятой и разделение разрядов.",
            )
        if unresolved:
            title = _norm(sheet.title)
            rule = "экономия" if "экономи" in title else "расценки" if "расцен" in title else "три цены"
            _add(
                blockers, rule, sheet.title,
                f"В денежных ячейках нет рассчитанного числового значения или есть ошибка Excel. Всего {len(unresolved)}. "
                f"Примеры: {', '.join(unresolved[:8])}.",
                "Сверь исходные суммы и методику. Запиши проверенный итог числом. "
                "При неприменимости или отсутствии исходных данных поставь прочерк и укажи причину.",
                cells=unresolved[:20],
            )


def _audit_inn_format(blockers: list[dict], book) -> None:
    for sheet in book.worksheets:
        header = next(sheet.iter_rows(max_row=1, values_only=True), None)
        if not header:
            continue
        for col, title in enumerate(header, start=1):
            if "инн" not in _norm(title):
                continue
            for cell in sheet.iter_rows(min_row=2, min_col=col, max_col=col):
                item = cell[0]
                if item.value is None:
                    continue
                if item.number_format == RU_MONEY_FORMAT:
                    _add(
                        blockers,
                        "инн",
                        sheet.title,
                        "ИНН записан денежным форматом.",
                        "Запиши ИНН текстом, без знака ₽ и без финансового формата.",
                    )
                    return


def _lot_rank_ids(book) -> set[str]:
    """Collect lot ids explicitly represented by per-lot ranking sheets."""
    found: set[str] = set()
    for item in book.worksheets:
        title = _normalized_label(item.title)
        match = re.fullmatch(r"лот\s*(?:№\s*)?(.+?)\s+ранжир", title)
        if not match:
            continue
        suffix = _lot_suffix(f"Лот {match.group(1)}")
        if suffix:
            found.add(str(int(suffix)) if suffix.isdigit() else suffix.casefold())
    return found


def _canonical_lot(value: object) -> str | None:
    suffix = _lot_suffix(value)
    if suffix is None:
        return None
    return str(int(suffix)) if suffix.isdigit() else suffix.casefold()


def _audit_offer_vat_totals(blockers: list[dict], sheet, rows: list[list], header_index: int, headers: list[str]) -> None:
    columns = [headers.index(label) for label in ("цена с ндс", "цена без ндс", "сумма ндс")]
    discrepancies: list[tuple[list[str], Decimal]] = []
    tolerance = Decimal("0.01")
    for row_number, row in enumerate(rows[1:], start=header_index + 2):
        amounts = [_number(row[column]) for column in columns]
        if any(amount is None for amount in amounts):
            continue
        values = [Decimal(str(amount)) for amount in amounts]
        if not all(value.is_finite() for value in values):
            continue
        gross, net, tax = values
        difference = abs(gross - net - tax)
        if difference > tolerance:
            addresses = [sheet.cell(row_number, column + 1).coordinate for column in columns]
            discrepancies.append((addresses, difference))
    if discrepancies:
        examples = " | ".join(
            f"{', '.join(addresses)}: разница {fmt_money(difference)}"
            for addresses, difference in discrepancies[:5]
        )
        _add(
            blockers, "три цены", sheet.title,
            f"В {len(discrepancies)} строках цена с НДС отличается от суммы цены без НДС и НДС "
            f"более чем на 0,01. Ячейки: {examples}.",
            "Сверь все три суммы по исходному КП. Если расхождение есть и в источнике, сохрани заявленные значения, "
            "покажи расхождение в замечаниях с точной ссылкой и передай вопрос закупщику. Не подгоняй суммы.",
            cells=[address for addresses, _ in discrepancies[:5] for address in addresses],
        )


def _audit_assessment_prices(blockers: list[dict], offer, book, *, required: bool = False) -> None:
    """Reconcile the evaluation price with the least eligible offer by bidder and lot."""
    layout = next(
        ((index, {_normalized_label(value): col for col, value in enumerate(row)})
         for index, row in enumerate(offer.values, 1)
         if {"участник", "цена с ндс", "учет кп", "статус допуска"}
         <= {_normalized_label(value) for value in row}),
        None,
    )
    if layout is None:
        if required:
            _add(
                blockers, "три цены", offer.title,
                "В своде КП нет явных граф «Статус допуска» и «Учёт КП».",
                "Добавь обе графы. Укажи для каждого предложения допуск и учитывается ли КП в оценке. "
                "Если решение ещё не получено, сохрани черновик с вопросами.",
            )
        return
    start, headers = layout
    expected: dict[tuple[str, str | None], float] = {}
    admission_by_key: dict[tuple[str, str | None], str] = {}
    pending = []
    for row in offer.iter_rows(min_row=start + 1):
        participant = row[headers["участник"]].value
        if not participant and "наименование" in headers:
            participant = row[headers["наименование"]].value
        if not participant or (_lot_heading(participant) and not row[headers["цена с ндс"]].value):
            continue
        gross = row[headers["цена с ндс"]]
        status = row[headers["статус допуска"]]
        inclusion = row[headers["учет кп"]]
        lot = _canonical_lot(row[headers["лот"]].value) if "лот" in headers else None
        key = (_compact(participant), lot)
        admission = _normalized_label(status.value)
        if admission != admission_by_key.setdefault(key, admission):
            pending.append(status.coordinate)
        if admission == "отклонен":
            continue
        label = _normalized_label(inclusion.value)
        if admission != "допущен" or label not in {"учтено", "не учтено"}:
            pending.append(inclusion.coordinate)
            continue
        if label == "не учтено":
            continue
        amount = _number(gross.value)
        if amount is None or not 0 < amount < float("inf"):
            pending.append(gross.coordinate)
            continue
        amount = q2(amount)
        expected[key] = min(expected.get(key, amount), amount)
    if pending:
        _add(
            blockers, "три цены", offer.title,
            "Для строк КП не определены допуск, учёт предложения или сопоставимая цена: " + ", ".join(pending[:10]) + ".",
            "Сверь источники. Если требуется решение закупщика, сохрани черновик и задай вопрос.",
            cells=pending[:20],
        )
    recorded = set()
    for ranking in book.worksheets:
        if "ранжир" not in _normalized_label(ranking.title):
            continue
        layout = next(
            ((index, {_normalized_label(value): col for col, value in enumerate(row)})
             for index, row in enumerate(ranking.values, 1)
             if {"участник", "цена для оценки"} <= {_normalized_label(value) for value in row}),
            None,
        )
        if layout is None:
            continue
        start, headers = layout
        lot_match = re.fullmatch(r"лот\s*(?:№\s*)?(.+?)\s+ранжир", _normalized_label(ranking.title))
        for row in ranking.iter_rows(min_row=start + 1):
            lot_value = row[headers["лот"]].value if "лот" in headers else None
            lot = _canonical_lot(lot_value) or (_canonical_lot(f"Лот {lot_match.group(1)}") if lot_match else None)
            key = (_compact(row[headers["участник"]].value), lot)
            cell = row[headers["цена для оценки"]]
            if admission_by_key.get(key) == "отклонен" and not _is_dash(cell.value):
                _add(
                    blockers, "ранжир", ranking.title,
                    f"{cell.coordinate}: у отклонённого участника заполнена цена для оценки.",
                    "Сохрани полученные цены в «Своде КП». Для отклонённого участника оставь цену оценки прочерком.",
                    cells=[cell.coordinate],
                )
            elif admission_by_key.get(key) == "допущен" and key not in expected and not _is_dash(cell.value):
                _add(
                    blockers, "ранжир", ranking.title,
                    f"{cell.coordinate}: цена для оценки заполнена, но в «Своде КП» нет учтённого предложения.",
                    "Проверь, какое КП допустимо учитывать, и сверь это основание с закупщиком при необходимости.",
                    cells=[cell.coordinate],
                )
            if key not in expected:
                continue
            recorded.add(key)
            actual = _number(cell.value)
            if actual is None or not 0 < actual < float("inf") or q2(actual) != expected[key]:
                _add(
                    blockers, "ранжир", ranking.title,
                    f"{cell.coordinate}: цена для оценки должна быть {fmt_money(expected[key])} по учтённым строкам КП.",
                    "Сверь исходные КП и пересчитай оценку, ценовые баллы и ранг по наименьшей учтённой цене.",
                    cells=[cell.coordinate],
                )
    if expected.keys() - recorded:
        _add(
            blockers, "ранжир", offer.title,
            f"Для {len(expected.keys() - recorded)} сочетаний участника и лота в ранжире нет цены для оценки.",
            "Добавь в ранжир «Цена для оценки», заполни участника и лот как в своде КП. Выведи минимум учтённых цен.",
        )


def _audit_lot_summary(blockers: list[dict], sheet, expected_lots: set[str] | None = None, *, style_sheet=None) -> None:
    if sheet is None:
        return
    matrix = [
        ["" if value is None else value for value in row]
        for row in sheet.iter_rows(values_only=True)
    ]
    required_prices = {"цена с ндс", "цена без ндс", "сумма ндс"}
    header_candidates = []
    for i, row in enumerate(matrix[:20]):
        labels = {_normalized_label(value) for value in row}
        if any("участник" in label for label in labels):
            header_candidates.append((i, labels))
    header_index = next(
        (i for i, labels in header_candidates if required_prices <= labels),
        header_candidates[0][0] if header_candidates else None,
    )
    if header_index is None:
        _add(
            blockers,
            "свод КП",
            sheet.title,
            "В листе нет табличной структуры «Участник | Наименование | Лот | цены» из эталона.",
            "Собери таблицу строками: отдельная строка на каждого участника, с колонками «Участник», «Наименование», «Лот», «Цена с НДС», «Цена без НДС», «Сумма НДС».",
        )
        return
    rows = matrix[header_index:]
    headers = [_normalized_label(value) for value in rows[0]]
    participant_col = next((i for i, value in enumerate(headers) if "участник" in value), None)
    name_col = next((i for i, value in enumerate(headers) if "наименован" in value), None)
    if participant_col is None or name_col is None:
        _add(
            blockers,
            "свод КП по лотам",
            sheet.title,
            "В таблице нет раздельных колонок «Участник» и «Наименование».",
            "Добавь отдельные колонки «Участник» и «Наименование» по эталону.",
        )
        return
    lot_col = next((i for i, value in enumerate(headers) if value == "лот" or value.startswith("лот ")), None)
    if lot_col is None:
        _add(
            blockers,
            "свод КП по лотам",
            sheet.title,
            "В своде КП нет столбца «Лот».",
            "Сделай заголовки «Участник», «Наименование», «Лот», «Цена с НДС», «Цена без НДС», «Сумма НДС». Для строк участников укажи номер лота.",
        )
        return

    missing_prices = required_prices - set(headers)
    if missing_prices:
        _add(
            blockers,
            "свод КП",
            sheet.title,
            "В таблице не хватает денежных колонок: " + ", ".join(sorted(missing_prices)) + ".",
            "Добавь колонки «Цена с НДС», «Цена без НДС» и «Сумма НДС»; денежные ячейки запиши числами в русском финансовом формате.",
        )
        return

    _audit_offer_vat_totals(blockers, sheet, rows, header_index, headers)

    if style_sheet is not None:
        expected_colors = _lot_summary_price_highlights(style_sheet, header_index + 1, headers)
        mismatched = []
        for address, expected in expected_colors.items():
            if _lot_price_color(style_sheet[address]) != expected:
                mismatched.append(address)
        if mismatched:
            _add(
                blockers, "свод КП по лотам", sheet.title,
                "Неверная подсветка цен в ячейках: " + ", ".join(mismatched[:12]) + ".",
                "Сверь цены и статус допуска по источникам. Запиши подтверждённое значение через patch_sheet_cells. "
                "Инструмент пересчитает заливку всего листа, даже если числовое значение ячейки не меняется.",
                cells=mismatched[:20],
            )

    width = len(rows[0])
    lot_suffixes: set[str] = set()
    has_lot_headings = False
    has_unassigned_rows = False
    for row in rows[1:]:
        if not any(str(value).strip() for value in row):
            continue
        lot_value = row[lot_col] if lot_col < len(row) else ""
        name_value = row[name_col] if name_col < len(row) else ""
        if _lot_heading(name_value) and not str(lot_value).strip():
            has_lot_headings = True
            continue
        suffix = _lot_suffix(lot_value)
        if suffix is None:
            has_unassigned_rows = True
        else:
            lot_suffixes.add(_canonical_lot(suffix) or suffix.casefold())

    expected_lots = {_canonical_lot(value) or str(value).casefold() for value in (expected_lots or set())}
    if expected_lots:
        missing_lots = expected_lots - lot_suffixes
        unexpected_lots = lot_suffixes - expected_lots
        if missing_lots or unexpected_lots:
            details = []
            if missing_lots:
                details.append("отсутствуют " + ", ".join(f"Лот {item}" for item in sorted(missing_lots)))
            if unexpected_lots:
                details.append("не подтверждены листами ранжира " + ", ".join(f"Лот {item}" for item in sorted(unexpected_lots)))
            _add(
                blockers,
                "свод КП по лотам",
                sheet.title,
                "Состав лотов в своде КП не совпадает с отдельными листами ранжира: " + "; ".join(details) + ".",
                "Сверь список лотов по исходной документации и включи в «Свод КП» каждый подтверждённый лот. Не переноси строки между лотами по догадке.",
            )
            return

    if expected_lots and has_unassigned_rows:
        _add(
            blockers,
            "свод КП по лотам",
            sheet.title,
            "На листе ранжирования указан номер лота, но в «Своде КП» есть строки участников без номера.",
            "Сверь принадлежность каждой строки по документации и КП. Укажи номер лота в строках участников, для которых он подтверждён.",
        )
        return

    if len(lot_suffixes) <= 1:
        if has_lot_headings:
            _add(
                blockers,
                "свод КП по лотам",
                sheet.title,
                "Для единственного лота добавлены отдельные строки-заголовки лота.",
                "Оставь список участников одним блоком без строки «ЛОТ N»: отдельные блоки нужны, только когда лотов несколько.",
            )
        return

    if has_unassigned_rows:
        _add(
            blockers,
            "свод КП по лотам",
            sheet.title,
            "В своде нескольких лотов есть строка участника без номера лота.",
            "Укажи подтверждённый номер лота в каждой строке участника. Заголовок блока «ЛОТ N» помести в колонку «Наименование».",
        )
        return

    expected = _group_lot_summary(sheet.title, matrix)
    actual = [list(row[:width]) for row in matrix]
    if expected != actual:
        _add(
            blockers,
            "свод КП по лотам",
            sheet.title,
            "Участники в своде КП не собраны в отдельные блоки по лотам.",
            "Сгруппируй строки по номеру лота: строка «ЛОТ N» в «Наименование», ниже участники этого лота, затем пустая строка и следующий лот.",
        )


def audit_workbook(
    raw: str, *, docs: str | None = None, bids: str | None = None, require_assessment: bool = False,
) -> dict:
    path = Path(raw).expanduser().resolve()
    assert_readable(path)
    if not path.is_file() or path.suffix.lower() != ".xlsx":
        raise InputError("Аудит принимает файл свода .xlsx.")
    book = load_workbook(path, data_only=True)
    format_book = load_workbook(path, data_only=False)
    try:
        blockers: list[dict] = []
        ranking = _sheet(book, "ранжир")
        general = _named_sheet(book, "общие")
        qual = _named_sheet(book, "квалификац")
        combined = next(
            (sheet for sheet in book if _norm(sheet.title) in {"блок-факторы", "блок-факторы закупки", "бф"}),
            None,
        )
        if combined is None:
            combined = _named_sheet(book, "блок-фактор")
        if general is None and combined is not None:
            general = combined
        if qual is None and combined is not None:
            qual = combined
        rates = _sheet(book, "расцен")
        customers = _sheet(book, "заказчик")
        offer = _named_sheet(book, "свод кп") or _named_sheet(book, "свод коммерческ")
        _audit_money_formats(blockers, format_book, calculated_book=book)
        _audit_inn_format(blockers, book)
        if offer is None:
            _add(
                blockers,
                "свод КП",
                "нет листа",
                "В книге отсутствует лист «СВОД КП» с коммерческими предложениями участников.",
                "Добавь лист «СВОД КП» по референсу. Для нескольких лотов сгруппируй участников по лотам; для одного лота оставь общий список без искусственных блоков.",
            )
        else:
            _audit_lot_summary(blockers, offer, _lot_rank_ids(book), style_sheet=format_book[offer.title])
            _audit_assessment_prices(blockers, offer, book, required=require_assessment)
        ranking_rows = _rows(ranking) if ranking is not None else []
        if ranking_rows:
            for index, row in enumerate(ranking_rows[:20]):
                headers = _header_map(row)
                if _find_col(headers, "участник") is not None and (
                    _find_col(headers, "ранг") is not None or _find_col(headers, "цен") is not None
                ):
                    ranking_rows = ranking_rows[index:]
                    break
        general_rows = _rows(general) if general is not None else []
        qual_rows = _rows(qual) if qual is not None else []
        factor_rows = general_rows if general is qual else general_rows + qual_rows
        names = _participants(ranking_rows)
        whole = "\n".join(_blob(_rows(book[name])) for name in book.sheetnames)
        bids_exist = _folder_has_files(bids)

        lot_labels = [
            f"{sheet.title}!{cell.coordinate}"
            for sheet in (offer, ranking) if sheet is not None
            for row in sheet.iter_rows() for cell in row
            if re.match(r"^(?:лот|lot)\s*№?\s*\d", _norm(cell.value))
        ]
        if lot_labels and re.search(
            r"(?:количество лотов|номер лота) (?:в документации )?не (?:указан|задан|определ[её]н)"
            r"|в документации не (?:указаны|заданы)\s*:\s*(?:количество лотов|номер лота)",
            whole,
        ):
            _add(
                blockers, "свод КП по лотам", "вся книга",
                "Свод отмечает отсутствие номера или состава лотов, но содержит обозначения: " + ", ".join(lot_labels[:8]) + ".",
                "Проверь, откуда взят каждый номер. Если источник его не содержит, убери обозначения со всех листов. "
                "Если номера подтверждены, укажи источник и исправь противоречивое замечание.",
            )

        hypothetical_tax = re.search(r"\bпри\s+\d+(?:[,.]\d+)?\s*%\s*ндс\b", whole)
        if hypothetical_tax and re.search(r"ставка ндс (?:в кп )?не (?:указана|подтверждена|установлена)", whole):
            _add(
                blockers, "три цены", "вся книга",
                "При неподтверждённой ставке НДС в книге есть проверочный расчёт по предполагаемой ставке.",
                "Сопоставь только явно названные суммы из КП. Убери условный расчёт НДС или подтверди ставку и базу источником.",
            )

        if any(phrase in whole for phrase in ("заявки участников не прочитаны", "заявки не прочитаны", "участник не прочитан")) and bids_exist:
            _add(
                blockers,
                "заявки",
                "вся книга",
                "В книге написано, что заявки не прочитаны, хотя цены или файлы заявок уже есть.",
                "Открой папку заявок и оцени каждого участника по его файлам. Если прочитать не удалось, укажи конкретные пробелы и не заявляй о завершении проверки.",
            )
        ranking_headers = _header_map(ranking_rows[0]) if ranking_rows else {}
        compliance_col = _find_col(ranking_headers, "соответств")
        if compliance_col is not None and any(compliance_col < len(row) and "см. лист" in _norm(row[compliance_col]) for row in ranking_rows[1:]):
            _add(
                blockers,
                "соответствие",
                ranking.title if ranking is not None else "вся книга",
                "В колонке соответствия стоит отсылка «см. лист», а не итог проверки.",
                "Поставь «пройдены», «не пройдены» с коротким основанием или «не оценены» с именем непрочитанного файла.",
            )

        requirements, forms_by_requirement = _qualification_requirements(docs)
        if general is None and qual is None and requirements:
            _add(
                blockers,
                "общие требования",
                "нет листа",
                "В документации найдены требования, но лист с оценками не обнаружен.",
                "Представь требования и оценки по каждому участнику со ссылками на документы. Непроверенные оценки оставь неподтверждёнными.",
            )
        bidders = _bid_form_folders(bids, names)
        seen_factor_sheets = set()
        for sheet, rows in ((general, general_rows), (qual, qual_rows)):
            if sheet is None or sheet.title in seen_factor_sheets:
                continue
            seen_factor_sheets.add(sheet.title)
            _audit_factors(blockers, sheet, rows, names)
            _audit_exact_scores(blockers, sheet, rows, names, forms_by_requirement=forms_by_requirement, bidders=bidders)
        if factor_rows and requirements:
            _audit_qualification(blockers, _blob(factor_rows), requirements)
        _audit_expert_method(blockers, book, whole, docs)
        if general is not combined:
            _audit_form1(blockers, general, general_rows, names, bidders)
        _audit_payment_claim(blockers, general, docs, bidders)
        _audit_prices(blockers, ranking, ranking_rows, offer)
        _audit_offer_omission(blockers, ranking, ranking_rows, bids)
        _audit_offer_clarification_claim(blockers, qual, names, bids)
        _audit_rates(blockers, rates, names, _spec_item_rows(docs), _passed_participants(ranking_rows), bids=bids)
        _audit_reconciled_unit_rates(blockers, rates, names, bids)
        _audit_customers(blockers, customers, docs)
        savings_sheet = _sheet(book, "экономи")
        savings_text = _blob(_rows(savings_sheet)) if savings_sheet is not None else ""
        _audit_nmc_claim(blockers, savings_sheet, savings_text, docs)
        _audit_offer_count_claim(blockers, ranking, ranking_rows, savings_sheet)
        _audit_rank_admission(blockers, ranking, ranking_rows, qual)
        _audit_finish(blockers, ranking_rows, whole, factor_rows, _savings_present(book), savings_text)
        return {
            "path": str(path),
            "ready": not blockers,
            "blockers": blockers,
            "blocker_count": len(blockers),
            "instruction": (
                "Пока ready=false, файл пользователю не сдавай. "
                "Исправь каждый пункт через patch_sheet_cells или upsert_sheet и снова вызови audit_svod."
                if blockers
                else "Автоматическая проверка не нашла известных ошибок. Сверка содержания с источниками ещё необходима."
            ),
        }
    finally:
        book.close()
        format_book.close()


def _row_text(row: list[object]) -> list[str]:
    return [_norm(cell) for cell in row if not _is_dash(cell)]


def _audit_factors(blockers: list[dict], sheet, rows: list[list[object]], names: list[str]) -> None:
    if sheet is None:
        _add(blockers, "блок-факторы", "нет листа", "Листа блок-факторов нет.", "Собери лист по Приложению №2, отдельно общие и квалификационные требования.")
        return
    title = sheet.title
    for row in rows[1:]:
        texts = _row_text(row)
        if any(item in TITLE_ONLY for item in texts):
            _add(
                blockers,
                "заголовок",
                title,
                "Заголовок раздела стоит строкой проверки.",
                "Убери заголовок раздела из листа проверки. Оценки у него нет.",
            )
        if any(item.startswith("*") or "несоответствие хотя бы" in item for item in texts) and any(
            _evaluated(value) for value in row
        ):
            _add(
                blockers,
                "примечание",
                title,
                "Сноска про недопуск стоит строкой проверки.",
                "Перенеси её примечанием под таблицей, без столбцов оценки.",
            )
        expert = _is_expert_row(row)
        if expert:
            if any(item in {"да", "нет"} for item in texts):
                _add(
                    blockers,
                    "эксперт",
                    title,
                    "По документу заказчика стоит ДА или НЕТ.",
                    "Напиши дословно «требуется экспертная оценка» и не отклоняй заявку по этой строке.",
                )
            elif not any("требуется экспертная оценка" in item for item in texts):
                _add(
                    blockers,
                    "эксперт",
                    title,
                    "По документу заказчика нет текста «требуется экспертная оценка».",
                    "Поставь этот текст каждому участнику.",
                )
    matched = {name for name, _index in _score_columns(rows[0], names)} if rows else set()
    missing_names = [name for name in names if name not in matched]
    if missing_names:
        _add(
            blockers,
            "участники",
            title,
            "На листе блок-факторов не найден отдельный столбец для: " + ", ".join(missing_names[:10]) + ".",
            "Сделай столбец оценки на каждое имя из ранжира. Общий прочерк на всех не ставь.",
        )
    real_rows = []
    for row in rows[1:]:
        texts = _row_text(row)
        if any(item in TITLE_ONLY or item.startswith("*") or "несоответствие хотя бы" in item for item in texts):
            continue
        if _is_expert_row(row):
            continue
        real_rows.append(row)
    if real_rows and not any(_evaluated(cell) for row in real_rows for cell in row):
        _add(
            blockers,
            "оценка",
            title,
            "Настоящие блок-факторы без оценки по файлам заявок.",
            "По каждой строке и каждому участнику поставь ДА или НЕТ. Строка экспертной оценки — только «требуется экспертная оценка».",
        )


def _audit_exact_scores(
    blockers: list[dict], sheet, rows: list[list[object]], names: list[str],
    *, forms_by_requirement: dict[str, set[str]] | None = None,
    bidders: dict[str, dict] | None = None,
) -> None:
    if sheet is None or len(rows) < 2 or not names:
        return
    columns = _score_columns(rows[0], names)
    if not columns:
        return
    headers = _header_map(rows[0])
    requirement_column = _find_col(headers, "требован")
    if requirement_column is None:
        requirement_column = _find_col(headers, "блок-фактор")
    indices = [
        number for number, row in enumerate(sheet.iter_rows(values_only=True), start=1)
        if any(not _is_dash(cell) for cell in row)
    ]
    placeholders: dict[str, list[str]] = {}
    forms_by_requirement = forms_by_requirement or {}
    bidders = bidders or {}
    for number, row in zip(indices[1:], rows[1:]):
        if _skip_factor_row(row):
            continue
        expert = _is_expert_row(row)
        requirement = _norm(row[requirement_column]) if requirement_column is not None and requirement_column < len(row) else ""
        expected_forms = forms_by_requirement.get(requirement, set())
        named_forms = expected_forms or set(_FORM_REFERENCE.findall(requirement))
        for _name, index in columns:
            cell = row[index] if index < len(row) else ""
            text = _norm(cell)
            address = sheet.cell(number, index + 1).coordinate
            submitted_forms = bidders.get(_name, {}).get("forms", {})
            candidates = [path for num in sorted(named_forms, key=int) for path in submitted_forms.get(num, [])[:1]]
            if expected_forms and "1" not in expected_forms and re.search(
                r"\bбез форм[ы]\s*№?\s*1\b|\bформа\s*№?\s*1\s+(?:не представлен|отсутству)", text,
            ):
                numbers = ", ".join(sorted(expected_forms, key=int))
                _add(
                    blockers, "квалификация", sheet.title,
                    f"В ячейке {address} у {_name} отсутствие формы №1 служит основанием для оценки требования, для которого в документации указаны другие формы ({numbers}).",
                    f"Требование: {requirement[:300]}. Проверь указанные формы и иные подтверждения, затем укажи конкретный результат."
                    + (" Файлы для проверки: " + " | ".join(candidates) if candidates else ""),
                    cells=[address],
                )
            if requirement and re.search(r"\bпорядок оплаты\b", text) and not re.search(r"оплат|аванс|расч[её]т", requirement):
                _add(
                    blockers, "оценка", sheet.title,
                    f"В ячейке {address} у {_name} порядок оплаты приведён как причина оценки другого требования.",
                    f"Содержание требования: {requirement[:300]}. Проверь его по относящимся к нему источникам и укажи наблюдаемый факт.",
                    cells=[address],
                )
            if "образц" in requirement and "после окончания" in requirement and re.search(
                r"не (?:предоставил|представил|передал)\w*[^.;]{0,80}образц", text,
            ) and not re.search(r"протокол|журнал|акт при[её]м|уведомлени", text):
                _add(
                    blockers, "оценка", sheet.title,
                    f"В ячейке {address} у {_name} записано, что образцы не предоставлены после окончания приёма заявок, без источника о передаче.",
                    "Сверь документ о приёме образцов. Если сведения организатора недоступны, укажи, что факт передачи ещё требует проверки.",
                    cells=[address],
                )
            if text in {"не подтверждено с причиной", "не подтверждена с причиной"}:
                placeholders.setdefault(_name, []).append(address)
                continue
            if not expert and (text == "оценка не подтверждена" or "не исследован" in text or "не изучен" in text or "не оценен" in text or "не оценён" in text):
                _add(
                    blockers,
                    "оценка",
                    sheet.title,
                    f"У {_name} есть блок-фактор, который не подтверждён по документам.",
                    "Открой нужные документы заявки и проверь требование. Если сведений недостаточно, оставь оценку неподтверждённой и сообщи об этом в ревью.",
                    cells=[address],
                )
                continue

            if expert and text != "требуется экспертная оценка":
                _add(
                    blockers,
                    "эксперт",
                    sheet.title,
                    "В строке экспертной оценки стоит не та фраза.",
                    "Поставь каждому участнику дословно «требуется экспертная оценка». ДА и НЕТ в этой строке не ставь.",
                    cells=[address],
                )
                continue
            status = re.split(r"\s*[.:;(—]\s*", text, maxsplit=1)[0].strip()
            status = status.removesuffix(" с причиной").removesuffix(" с основанием")
            whole_row = _blob([row])
            if status in {"да", "подтверждено"} and re.search(r"форм[аеуы]\s*№?\s*13\b", whole_row) and (
                "содержание идентично" in whole_row or "дублирует форму" in whole_row
            ):
                _add(
                    blockers, "общие требования", sheet.title,
                    f"У {_name} форма №13 засчитана, хотя в той же строке описан дубликат другой формы.",
                    "Проверь содержание формы №13 и укажи действительное подтверждение или мотивированный статус «не подтверждено».",
                    cells=[address],
                )
                continue
            if not expert and status not in {
                "да", "нет", "подтверждено", "не соответствует", "не подтверждено",
                "не подтверждена", "не применимо", "сайт не доступен", "требуется экспертная оценка",
            }:
                _add(
                    blockers,
                    "оценка",
                    sheet.title,
                    f"Строка {number}, столбец {index + 1}, участник {_name}: статус отсутствует или не распознан ({str(cell)[:85]!r}).",
                    (f"Требование этой строки: {requirement[:300]}. " if requirement else "")
                    + (f"Текущее обоснование: {str(cell)[:520]}. " if cell else "")
                    + "Укажи подтверждение, несоответствие, отсутствие подтверждения или неприменимость с основанием. "
                    "В patch_sheet_cells передай status отдельно, затем в value опиши причину и источник. "
                    "Проверь подпись и применимость для каждого требования. "
                    "Где оценку делает заказчик — только «требуется экспертная оценка»."
                    + (" Файлы для проверки: " + " | ".join(candidates) if candidates else ""),
                    cells=[address],
                )
                continue

    for participant, addresses in placeholders.items():
        detail = ", ".join(addresses[:20])
        if len(addresses) > 20:
            detail += f" и ещё {len(addresses) - 20}"
        _add(
            blockers, "оценка", sheet.title,
            f"Участник {participant}: вместо конкретной причины стоит шаблон в ячейках {detail}.",
            "Укажи результат проверки по каждому требованию, проверенный документ или комплект и конкретное основание. "
            "Если источник не прочитан полностью, укажи это явно и не считай документ непредставленным.",
        )


def _bid_form_folders(bids: str | None, names: list[str]) -> dict[str, dict]:
    if not bids or not names:
        return {}
    try:
        listed = list_bid_forms(bids)
    except InputError:
        return {}
    folders = listed.get("participants") or []
    root = Path(bids).resolve()
    identity_folders = []
    for item in folders:
        paths = [*item.get("unnumbered_applications", []), *item.get("platform_application_parts", []),
                 *(path for paths in item.get("forms", {}).values() for path in paths)]
        relative = [part for path in paths if Path(path).is_relative_to(root)
                    for part in Path(path).relative_to(root).parts[:-1]]
        identity_folders.append((item, [_compact(part) for part in [item.get("folder"), *relative]]))
    matched = {}
    for name in names:
        token = _compact(name)
        matches = [item for item, parts in identity_folders if token and any(token in part for part in parts)]
        if not matches:
            alias = re.search(r"\((участник\s*№?\s*\d+)\)", _norm(name))
            if alias:
                matches = [item for item in folders if _compact(item.get("folder")) == _compact(alias.group(1))]
        if len(matches) == 1:
            matched[name] = matches[0]
    return matched


def _audit_form1(blockers: list[dict], sheet, rows: list[list[object]], names: list[str], bidders: dict[str, dict]) -> None:
    if sheet is None or len(rows) < 2 or not names:
        return
    headers = _header_map(rows[0])
    requirement_index = _find_col(headers, "требован")
    grounds_index = _find_col(headers, "основан")
    filename_only = [cell for row in sheet.iter_rows() for cell in row if "form1=false" in _norm(cell.value)]
    if filename_only:
        candidate_paths = []
        for cell in filename_only[:8]:
            name = str(sheet.cell(1, cell.column).value or "")
            candidate_paths.extend(bidders.get(name, {}).get("platform_application_parts", [])[:1])
        _add(
            blockers, "общие требования", sheet.title,
            "В обосновании непредставления формы №1 приведён поиск по имени файла (form1=false): "
            + ", ".join(_cell_location(sheet, cell) for cell in filename_only[:8]) + ".",
            "Сохрани установленные факты из прочитанных документов и убери служебные поля инструмента из ячейки. "
            "Прочитай текущую ячейку, затем используй replace в patch_sheet_cells для замены неверного фрагмента. "
            "Отсутствие формы устанавливай после проверки комплекта, включая анкеты, архивы и разъяснения. "
            "Если проверка формы ещё не завершена, укажи это явно."
            + (" Выгрузка заявки для сверки: " + " | ".join(dict.fromkeys(candidate_paths)) if candidate_paths else ""),
            cells=[cell.coordinate for cell in filename_only[:20]],
        )
    for name, index in _score_columns(rows[0], names):
        token = _compact(name)
        folder = bidders.get(name)
        if folder is None:
            continue
        has_form1 = bool(folder and folder.get("form1"))
        mismatched = False
        for row_number, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
            if _skip_factor_row(row) or _is_expert_row(row):
                continue
            cell = row[index] if index < len(row) else ""
            score = _norm(cell)
            if not has_form1 and score == "да":
                mismatched = True
            requirement = _norm(row[requirement_index]) if requirement_index is not None else ""
            if not ("согласие" in requirement and re.search(r"поставк|выполнен|оказани", requirement)):
                continue
            grounds = _norm(row[grounds_index]) if grounds_index is not None else ""
            address = sheet.cell(row_number, index + 1).coordinate
            platform_parts = folder.get("platform_application_parts") or []
            if platform_parts and (not has_form1 or re.match(
                r"требуется экспертная оценка$|не подтвержден[оа]|не соответствует|нет\b", score,
            )):
                platform_ref = any(_compact(Path(path).stem) in _compact(score) for path in platform_parts) or bool(
                    re.search(r"\bперв(?:ая|ой|ую) част[ьи](?: заявки)?\b|\bвыгрузк[аеиуы] этп\b", score),
                )
                form_checked = has_form1 or "1" in _FORM_REFERENCE.findall(score)
                if not (platform_ref and form_checked):
                    missing = "не указано, учтены ли сведения из выгрузки ЭТП" if not platform_ref else "не отражено отдельно, подтверждена ли форма №1"
                    _add(
                        blockers, "общие требования", sheet.title,
                        f"У {name} по согласию с условиями поставки в ячейке {address} {missing}.",
                        f"Проверь {platform_parts[0]} и зафиксируй содержание согласия. "
                        f"Для поиска формы №1 используй list_bid_forms с form_number=1 в {folder.get('folder_path')}. "
                        "Если проверка формы не завершена, укажи это отдельно.",
                        cells=[address],
                    )
            if has_form1 and token in _compact(grounds) and score in {"да", "подтверждено"} and re.search(
                r"\bформа\s*№?\s*1\s+(?:не представлен|отсутству)", grounds,
            ):
                path = (folder.get("forms", {}).get("1") or folder.get("unnumbered_applications") or [None])[0]
                grounds_cell = sheet.cell(row_number, grounds_index + 1).coordinate
                _add(
                    blockers, "общие требования", sheet.title,
                    f"У {name} согласие в {address} подтверждено, но в обосновании {grounds_cell} указано отсутствие формы №1.",
                    f"Сверь {path}. Если форма представлена, укажи это и запиши установленные сведения. Если извлечение текста не позволяет проверить подпись, отрази это отдельно и оставь её проверку закупщику. Согласуй статус и обоснование.",
                    cells=[grounds_cell, address],
                )
        if not mismatched:
            continue
        if not has_form1:
            _add(
                blockers,
                "общие требования",
                sheet.title,
                f"У {name} стоит ДА, но поиск по именам не обнаружил форму №1 в сопоставленной папке.",
                "Проверь документы заявки и подпись. Если подтвердить оценку не удалось, укажи «оценка не подтверждена»; наличие или отсутствие файла по имени само по себе не доказывает соответствие.",
            )


def _audit_offer_count_claim(blockers: list[dict], ranking, rows: list[list[object]], savings_sheet) -> None:
    if ranking is None or not rows:
        return
    headers = _header_map(rows[0])
    participant = _find_col(headers, "участник")
    gross = _find_col(headers, "цена", "с ндс")
    if participant is None or gross is None:
        return
    lot = _find_col(headers, "лот")
    if lot is not None and len({
        _canonical_lot(row[lot]) for row in rows[1:]
        if lot < len(row) and _canonical_lot(row[lot])
    }) > 1:
        return  # A single priced proposal in one lot may be correct.
    priced = {
        _compact(row[participant]) for row in rows[1:]
        if max(participant, gross) < len(row) and _number(row[gross]) is not None and _compact(row[participant])
    }
    if len(priced) < 2:
        return
    claim = re.compile(
        r"единственн[а-яё]* (?:представленн[а-яё]* ценов[а-яё]* предложени[а-яё]*|участник с ценой)",
    )
    for sheet in (ranking, savings_sheet):
        if sheet is None:
            continue
        addresses = [cell.coordinate for row in sheet.iter_rows() for cell in row if claim.search(_norm(cell.value))]
        if not addresses:
            continue
        _add(
            blockers, "три цены", sheet.title,
            "В таблице есть цены нескольких участников, а в пояснении указано единственное ценовое предложение. "
            "Ячейки с расхождением: " + ", ".join(addresses[:12]) + ".",
            "Согласуй пояснение с ценовыми строками. Если к сравнению допущена только часть предложений, укажи причину отдельно.",
        )


def _audit_rank_admission(blockers: list[dict], ranking, rows: list[list[object]], qualification=None) -> None:
    if ranking is None or not rows:
        return
    headers = _header_map(rows[0])
    participant_col = _find_col(headers, "участник")
    price_col = _find_col(headers, "цена", "с ндс")
    confirmed_requirements = {}
    if qualification is not None and participant_col is not None:
        names = [str(row[participant_col]) for row in rows[1:] if participant_col < len(row) and row[participant_col]]
        factor_rows = _rows(qualification)
        if factor_rows:
            for name, column in _score_columns(factor_rows[0], names):
                confirmed_requirements[_compact(name)] = [
                    line[column].coordinate for line in qualification.iter_rows(min_row=2)
                    if re.match(r"(?:да|подтверждено)\b", _norm(line[column].value))
                ]
    for row in ranking.iter_rows(min_row=2):
        text = _blob([list(cell.value for cell in row)])
        subject = str(row[participant_col].value or "") if participant_col is not None else ""
        confirmed = confirmed_requirements.get(_compact(subject))
        if confirmed:
            categorical = [cell.coordinate for cell in row if re.search(
                r"\bвсе(?:\s+\d+)?\s+квалификационн\w+\s+требовани\w+\s+не подтвержден", _norm(cell.value),
            )]
            if categorical:
                _add(
                    blockers, "соответствие", ranking.title,
                    f"В ранжире {subject} указано, что все квалификационные требования не подтверждены. На листе «{qualification.title}» подтверждения есть в {', '.join(confirmed[:8])}.",
                    "Согласуй итог с оценками отдельных требований. Назови конкретные незакрытые требования и оставь ранг предварительным, если оснований для итогового решения нет.",
                    cells=categorical,
                )
        meta_notes = [cell.coordinate for cell in row if re.search(
            r"повторен[оа] замечани\w* аудитор|требуется результат проверки участника|"
            r"\bв обосновании\b[^.]{0,160}\bне учтено исходное кп\b", _norm(cell.value),
        )]
        if meta_notes:
            price = _number(row[price_col].value) if price_col is not None else None
            case_facts = f"Участник строки: {subject[:100]}. " if subject else ""
            if price is not None:
                case_facts += f"В строке указана цена с НДС {fmt_money(price)}. "
            _add(blockers, "соответствие", ranking.title,
                 f"В строке {row[0].row} повторено замечание аудитора вместо результата проверки заявки.",
                 case_facts + "Сверь цену, блок-факторы и наличие решения комиссии. "
                 "Запиши установленные сведения о нём и статус допуска и ранга.",
                 cells=meta_notes)
        if not (re.search(r"к сравнени\w+ допущен[аоы]? (?:только|лишь)", text) and re.search(r"нет подтвержд[её]нн\w+ прохождени", text)):
            continue
        addresses = [cell.coordinate for cell in row if re.search(r"к сравнени\w+ допущен[аоы]? (?:только|лишь)", _norm(cell.value))]
        _add(
            blockers, "соответствие", ranking.title,
            f"В строке {row[0].row} одновременно утверждается допуск к сравнению и отсутствие подтверждённого прохождения блок-факторов.",
            "Укажи подтверждённое решение отдельно. Если доступна только предварительная оценка, укажи, что допуск, ранг и победитель не установлены.",
            cells=addresses,
        )


def _audit_nmc_claim(blockers: list[dict], sheet, savings_text: str, docs: str | None) -> None:
    if sheet is None or not docs or not re.search(
        r"\bнмц\b.{0,12}не (?:указан|установлен|найден|подтвержден)", savings_text,
    ):
        return
    root = Path(docs)
    if not root.is_dir():
        return
    detected: dict[float, str] = {}
    for path in root.iterdir():
        if path.suffix.casefold() not in {".docx", ".txt"} or not re.search(r"закупочн|извещен", path.stem, re.I):
            continue
        try:
            text, _warnings = document_text(path)
        except (OSError, ValueError, BadZipFile):
            continue
        for line in text.splitlines():
            if not re.match(r"^\s*(?:\d+\s*\|\s*)?(?:начальная\s*\(?максимальная\)?\s+цена|нмц\b)", line, re.I):
                continue
            price, _ = _nmc(line)
            if price is not None:
                detected[price] = path.name
    if len(detected) == 1:
        price, filename = next(iter(detected.items()))
        _add(
            blockers, "экономия", sheet.title,
            f"В своде НМЦ обозначена как отсутствующая, но в «{filename}» указана НМЦ {fmt_money(price)}.",
            "Сверь начальную цену с исходным документом и внеси её, даже если сумму экономии пока рассчитать нельзя.",
        )


def _audit_payment_claim(blockers: list[dict], sheet, docs: str | None, bidders: dict[str, dict]) -> None:
    if sheet is None or not docs or not Path(docs).is_dir():
        return
    unsupported_postpayment = re.compile(
        r"противоречит (?:услови|требован)\w* (?:\w+ )?постоплат|"
        r"не соответствует требовани\w* постоплатн\w* деклараци\w*",
    )
    cells = [cell for row in sheet.iter_rows() for cell in row if unsupported_postpayment.search(_norm(cell.value))]
    if not cells:
        return
    for path in sorted(Path(docs).iterdir()):
        if path.suffix.casefold() not in {".docx", ".txt"} or not re.search(r"техническ|договор", path.stem, re.I):
            continue
        try:
            text, _warnings = document_text(path)
        except (OSError, ValueError, BadZipFile):
            continue
        provision = re.search(
            r"(?:производит|осуществляет)\s+(?:предварительную оплату|предоплату|авансовый плат[её]ж)"
            r"[^.]{0,180}?\b\d{1,2}\s*(?:\([^)]{1,40}\)\s*)?(?:%|процент\w*)",
            _norm(text),
        )
        if provision:
            candidates = []
            for cell in cells[:8]:
                bidder = str(sheet.cell(1, cell.column).value or "")
                candidates.extend(bidders.get(bidder, {}).get("forms", {}).get("13", [])[:1])
            _add(
                blockers, "общие требования", sheet.title,
                f"В ячейках {', '.join(_cell_location(sheet, cell) for cell in cells[:8])} сделан вывод о постоплате. "
                f"В «{path.name}» предусмотрено: {provision.group(0)}.",
                f"Сопоставь {path} с правилами подачи декларации и её фактическим содержанием. Дай оценку с основанием в указанных ячейках."
                + (" Файлы формы для сверки: " + " | ".join(dict.fromkeys(candidates)) if candidates else ""),
                cells=[cell.coordinate for cell in cells[:20]],
            )
            return


def _offer_paths(root: Path):
    for path in root.rglob("*.xlsx"):
        label = path.stem.casefold().replace("_", " ")
        if re.search(r"коммерческ|\bформа\s+кп\b|\bкп\b", label):
            yield path


def _audit_offer_omission(blockers: list[dict], ranking, rows: list[list[object]], bids: str | None) -> None:
    if ranking is None or not rows or not bids:
        return
    participant_col = _find_col(_header_map(rows[0]), "участник")
    root = Path(bids)
    if participant_col is None or not root.is_dir():
        return
    for row in rows[1:]:
        if participant_col >= len(row):
            continue
        note = _blob([row])
        if not re.search(r"(?:ценовое|коммерческое) предложение (?:не представлено|не подано|отсутствует)", note):
            continue
        name = _compact(row[participant_col])
        if len(name) < 6:
            continue
        for path in _offer_paths(root):
            if not any(name in _compact(part) for part in path.relative_to(root).parts[:-1]):
                continue
            try:
                evidence = read_offer_rows(str(path), max_rows=10)
            except (InputError, OSError, ValueError, BadZipFile):
                continue
            priced = [
                (number, _number(item[-1]), _number(item[2]))
                for number, item in zip(evidence.get("row_numbers", []), evidence.get("rows", []))
                if _number(item[-1]) is not None or _number(item[2]) is not None
            ]
            if priced:
                number, total, unit = priced[0]
                example = (
                    f" В «{evidence['sheet']}», строка {number}, "
                    + (f"сумма строки с НДС {fmt_money(total)}" if total is not None else f"цена за единицу с НДС {fmt_money(unit)}")
                    + "."
                )
                _add(
                    blockers, "три цены", ranking.title,
                    f"В ранжире у {row[participant_col]} указано отсутствие КП, но найден файл с ценами: {path.name}." + example,
                    "Открой КП, сверь первоначальную заявку и разъяснения, сравни сумму или варианты, укажи источник и основание учёта. "
                    "Наличие цены само по себе не подтверждает допуск.",
                )
                break


def _audit_offer_clarification_claim(blockers: list[dict], sheet, names: list[str], bids: str | None) -> None:
    if sheet is None or not bids or not Path(bids).is_dir():
        return
    rows = _rows(sheet)
    if not rows:
        return
    root = Path(bids)
    initial_offers = [path for path in _offer_paths(root) if any(
        re.search(r"документ.*заявк", part.casefold()) for part in path.relative_to(root).parts[:-1]
    ) and not any("разъяснен" in part.casefold() for part in path.relative_to(root).parts[:-1])]
    clarification_files = [path for path in root.rglob("*.pdf") if any(
        "разъяснен" in part.casefold() for part in path.relative_to(root).parts[:-1]
    ) and re.search(r"коммерческ|(?:^|_)кп(?:_|$)|форм\w*[_\s-]*4(?:[_\s-]|$)", path.stem, re.I)]
    for name, index in _score_columns(rows[0], names):
        token = _compact(name)
        disputed = []
        for row in sheet.iter_rows(min_row=2):
            cell = row[index]
            note = _norm(cell.value)
            dated_clarification = re.search(r"разъяснен\w+\s*\(\s*\d{1,2}\.\d{1,2}\.\d{4}\s*\)", note)
            date_inferred_from_bid_folder = bool(re.search(r"\bдат[ауе] разъяснен", note) and re.search(r"по имени папки участника|по метаданным папки этп", note))
            if date_inferred_from_bid_folder or (dated_clarification and not re.search(r"\.(?:pdf|docx?|xlsx?|eml)\b", note[dated_clarification.end():])):
                candidates = [str(path) for path in clarification_files
                              if any(token in _compact(part) for part in path.relative_to(root).parts[:-1])]
                _add(
                    blockers, "квалификация", sheet.title,
                    f"В ячейке {cell.coordinate} указана дата разъяснения без ссылки на документ с реквизитом.",
                    "Сохрани подтверждённые сведения о КП. Для даты разъяснения укажи документ, где она приведена, или отмечай дату как неустановленную. "
                    + ("Файл разъяснений для сверки: " + candidates[0] if candidates else ""),
                    cells=[cell.coordinate],
                )
            technical_row = any(re.search(r"соответствие предложени\w+ техническ", _norm(item.value)) for item in row[:index])
            omitted_offer = re.search(r"(?:коммерческое предложение|\bкп\b)[^.]{0,100}только[^.]{0,40}разъяснен", note)
            copied_audit = re.search(r"\bобосновани\w*\b[^.]{0,160}\bне (?:учтен[оа]?|учитывает) исходное кп\b", note)
            unrelated_form = re.fullmatch(r"(?:нет|не подтвержден[оа])[: —-]+(?:нет|отсутствует) форма\s*№?\s*1\b[^.;]*", note)
            samples_only = "демонстрационн" in note and "образц" in note and not re.search(r"\bкп\b|коммерческ|концепци", note)
            if copied_audit or (omitted_offer and not re.search(r"подписан|\bpdf\b", note)) or (
                technical_row and (unrelated_form or samples_only or note.startswith("дата разъяснения"))
            ):
                disputed.append(cell.coordinate)
        if not disputed:
            continue
        for path in initial_offers:
            if not any(token in _compact(part) for part in path.relative_to(root).parts[:-1]):
                continue
            try:
                offer = read_offer_rows(str(path), max_rows=10)
            except (InputError, OSError, ValueError, BadZipFile):
                continue
            priced = next(((number, row) for number, row in zip(offer.get("row_numbers", []), offer.get("rows", []))
                           if _number(row[-1]) is not None or _number(row[2]) is not None), None)
            if not priced:
                continue
            number, row = priced
            _add(
                blockers, "квалификация", sheet.title,
                f"В первоначальной заявке {name} есть «{path.name}», лист «{offer['sheet']}», строка {number} «{row[0]}». "
                f"Цена позиции с НДС: {row[-1] or row[2]}.",
                f"Первоначальное КП для сверки: {path}. Укажи, что участник представил при подаче и что появилось в разъяснениях. "
                "Проверь требования к составу КП и формату подачи, затем приведи конкретную причину оценки.",
                cells=disputed,
            )
            break


def _audit_prices(blockers: list[dict], ranking, ranking_rows: list[list[object]], offer) -> None:
    unsupported_vat: set[tuple[str, float]] = set()
    if ranking is not None and ranking_rows:
        headers = _header_map(ranking_rows[0])
        net = _find_col(headers, "без ндс")
        tax = _find_col(headers, "сумма ндс")
        rate = _find_col(headers, "ставк")
        gross = _find_col(headers, "цена", "с ндс")
        participant = _find_col(headers, "участник")
        if rate is not None:
            for number, row in enumerate(ranking_rows[1:], start=2):
                if rate >= len(row) or not re.search(r"не (?:подтвержд|указан|установлен)", _norm(row[rate])):
                    continue
                if gross is not None and participant is not None and max(gross, participant) < len(row):
                    amount = _number(row[gross])
                    if amount is not None and all(col is None or col >= len(row) or _number(row[col]) is None for col in (net, tax)):
                        unsupported_vat.add((_compact(row[participant]), amount))
                if any(col is not None and col < len(row) and _number(row[col]) is not None for col in (net, tax)):
                    _add(
                        blockers, "три цены", ranking.title,
                        f"Строка {number}: ставка НДС не подтверждена, но даны числовые суммы НДС или без НДС.",
                        "Если суммы прямо указаны в КП, укажи источник и отметь это в графе ставки. "
                        "Если они вычислены по предполагаемой ставке, замени их прочерком.",
                    )
    if offer is not None and unsupported_vat:
        rows = _rows(offer)
        header = _header_map(rows[0]) if rows else {}
        gross = _find_col(header, "цена", "с ндс")
        participant = _find_col(header, "участник")
        tax_columns = [_find_col(header, "цена", "без ндс"), _find_col(header, "сумма ндс")]
        if gross is not None and participant is not None:
            for row in rows[1:]:
                if max(gross, participant) >= len(row):
                    continue
                key = (_compact(row[participant]), _number(row[gross]))
                if key in unsupported_vat and any(col is not None and col < len(row) and _number(row[col]) is not None for col in tax_columns):
                    _add(
                        blockers, "три цены", offer.title,
                        f"У {row[participant]} суммы НДС в КП не согласованы с ранжиром, где ставка не подтверждена.",
                        "Подтверди суммы по первичному КП на обоих листах или оставь в обоих прочерки с пояснением.",
                    )
    offer_rows = _rows(offer) if offer is not None else []
    if ranking is not None and offer is not None:
        def tax_by_offer(rows: list[list[object]]) -> dict[tuple[str, float], set[tuple[float | None, float | None]]]:
            headers = _header_map(rows[0]) if rows else {}
            columns = [
                _find_col(headers, "участник"), _find_col(headers, "цена", "с ндс"),
                _find_col(headers, "без ндс"), _find_col(headers, "сумма ндс"),
            ]
            found = {}
            if any(col is None for col in columns):
                return found
            participant, gross, net, tax = columns
            for row in rows[1:]:
                if max(columns) >= len(row):
                    continue
                name, amount = _compact(row[participant]), _number(row[gross])
                if name and amount is not None:
                    found.setdefault((name, amount), set()).add((_number(row[net]), _number(row[tax])))
            return found

        rank_values = tax_by_offer(ranking_rows)
        offers = tax_by_offer(offer_rows)
        if offer_rows:
            participant_col = _find_col(_header_map(offer_rows[0]), "участник")
            names_in_offer = {
                _compact(row[participant_col]): row[participant_col] for row in offer_rows[1:]
                if participant_col is not None and participant_col < len(row)
            }
            names_with_prices = {name for name, _ in offers}
            missing_prices = ({name for name, _ in rank_values} & names_in_offer.keys()) - names_with_prices
            for name in sorted(missing_prices):
                _add(
                    blockers, "три цены", offer.title,
                    f"В своде КП у {names_in_offer[name]} цена оставлена пустой, хотя в ранжировании указана сумма.",
                    "Сверь расхождение с оригиналом предложения. Если в КП есть варианты, покажи их цены отдельно и укажи основание учёта.",
                )
        for key in rank_values.keys() & offers.keys():
            earlier, current = rank_values[key], offers[key]
            if key not in unsupported_vat and len(earlier) == len(current) == 1 and earlier != current:
                _add(
                    blockers, "три цены", ranking.title,
                    f"Для предложения с ценой {fmt_money(key[1])} данные о НДС отличаются на листах «{ranking.title}» и «{offer.title}».",
                    "Сверь цену без НДС и сумму НДС по КП этого участника. Перенеси одни и те же подтверждённые значения на оба листа.",
                )
    for sheet, rows in ((ranking, ranking_rows), (offer, offer_rows)):
        if sheet is None or not rows:
            continue
        headers = " ".join(_norm(cell) for cell in rows[0])
        if "с ндс" not in headers or "без ндс" not in headers or "ндс" not in headers.replace("с ндс", "").replace("без ндс", ""):
            _add(
                blockers,
                "три цены",
                sheet.title,
                "Нет трёх столбцов: цена с НДС, цена без НДС, сумма НДС.",
                "Добавь три соседних столбца. Нет ставки и нет цены без НДС — в двух столбцах прочерк и фраза, чего не хватило.",
            )


def _audit_rates(
    blockers: list[dict], sheet, names: list[str], spec_items: int, passed_names: set[str], *, bids: str | None = None,
) -> None:
    rows = _rows(sheet) if sheet is not None else []
    if len(rows) < 2:
        if bids and Path(bids).is_dir():
            for path in list(_offer_paths(Path(bids)))[:8]:
                try:
                    offer = read_offer_rows(str(path), max_rows=10)
                except (InputError, OSError, ValueError, BadZipFile):
                    continue
                if any(row[0] and any((_number(value) or 0) > 0 for value in row[2:4]) for row in offer.get("rows", [])):
                    _add(
                        blockers, "расценки", sheet.title if sheet is not None else "нет листа",
                        f"В КП «{path.name}», лист «{offer['sheet']}», есть единичные цены. В своде отсутствуют строки сравнения.",
                        "Добавь единичные расценки из каждого КП и точные ссылки на позиции. "
                        "Разные концепции и составы покажи отдельно с пояснением сопоставимости. "
                        "Рассчитывай статистику только для сопоставимых цен допущенных участников.",
                    )
                    break
        return
    headers = [_norm(cell) for cell in rows[0]]
    header_blob = " ".join(headers)
    price_columns = [index for index, heading in enumerate(headers, 1)
                     if ("цен" in heading or "нмц" in heading) and ("с ндс" in heading or "без ндс" in heading)]
    quantities = [index for index, heading in enumerate(headers, 1)
                  if ("количеств" in heading or "тираж" in heading) and re.search(r"\bшт\b", heading)]
    wrong_prices, wrong_quantities = [], []
    for row in sheet.iter_rows(min_row=2):
        for index in price_columns:
            cell = row[index - 1]
            if not _is_dash(cell.value) and _number(cell.value) is None:
                wrong_prices.append(cell.coordinate)
        for index in quantities:
            cell = row[index - 1]
            number = _number(cell.value)
            if number is not None and (number < 0 or number % 1):
                wrong_quantities.append(cell.coordinate)
    for rule, cells, detail in (
        ("расценки", wrong_prices, "В денежных ячейках стоит текст. Перенеси отметки в примечание, оставь подтверждённую цену или прочерк."),
        ("расценки", wrong_quantities, "В количестве целых штук записана дробная сумма или отрицательное число. Сверь исходный тираж и восстанови количество."),
    ):
        if cells:
            _add(blockers, rule, sheet.title, detail + " Адреса: " + ", ".join(cells[:25]) + ".",
                 "Исправь эти ячейки по исходной форме КП.", cells=cells[:25])
    numbers = [_number(cell) for row in rows[1:] for cell in row]
    numeric = [number for number in numbers if number is not None]
    excuses = any(any(phrase in _norm(cell) for phrase in EXCUSE_RATES) for row in rows[1:] for cell in row)
    named = [name for name, _ in _score_columns(rows[0], names)]
    if excuses and not numeric:
        _add(
            blockers,
            "расценки",
            sheet.title,
            "На листе отговорка вместо позиций.",
            "Дочитай видимые листы формы КП и PDF. Каждая позиция — строка. Нет вложения — не останавливайся. Нет цены у участника — прочерк.",
        )
    elif len(names) >= 2 and not named:
        _add(
            blockers,
            "расценки",
            sheet.title,
            "Столбцы листа не названы именами участников.",
            "Столбец «имя с НДС» на каждого участника и отдельный столбец НМЦ за единицу.",
        )
    if spec_items >= 8 and len(numeric) < 3:
        _add(
            blockers,
            "расценки",
            sheet.title,
            "В спецификации есть позиции, а в сравнении расценок чисел почти нет.",
            "Перенеси позиции из формы КП и спецификации. Число копируй из ячейки, не выдумывай.",
        )
    empty_price = False
    for index, header in enumerate(headers):
        if "с ндс" not in header or "нмц" in header:
            continue
        if any(word in header for word in ("средн", "минимум", "максимум", "демпинг")):
            continue
        values = [row[index] for row in rows[1:] if index < len(row)]
        if values and not any(_number(value) is not None for value in values):
            empty_price = True
            break
    if not empty_price:
        for name in names:
            key = _norm(name)
            if len(key) < 4:
                continue
            for index, header in enumerate(headers):
                if key not in header or "нмц" in header:
                    continue
                if "без ндс" in header or "сумма ндс" in header:
                    continue
                if any(word in header for word in ("средн", "минимум", "максимум", "демпинг", "позици")):
                    continue
                values = [row[index] for row in rows[1:] if index < len(row)]
                if values and not any(_number(value) is not None for value in values):
                    empty_price = True
                    break
            if empty_price:
                break
    if empty_price:
        _add(
            blockers,
            "расценки",
            sheet.title,
            "В колонке участника нет ни одной цены с НДС.",
            "Поставь цену за единицу с НДС из КП этого участника или «—», если позиции у него нет. Пустую колонку не оставляй.",
        )
    if "демпинг" not in header_blob:
        _add(
            blockers,
            "расценки",
            sheet.title,
            "Нет столбца демпинга расценки.",
            "Добавь демпинг расценки и укажи прочерк, если сравнение невозможно. НМЦ за единицу указывай только по документации заказчика.",
        )
        return
    missing_stats = [
        name for name, short in (("среднее", "ср"), ("минимум", "мин"), ("максимум", "макс"))
        if not any(name in header or header.rstrip(".") == short for header in headers)
    ]
    if missing_stats:
        _add(
            blockers,
            "расценки",
            sheet.title,
            "Нет отдельных граф статистики расценок: " + ", ".join(missing_stats) + ".",
            "Добавь недостающие графы через patch_sheet_cells с append_headers и cells=[]. "
            "Заполни статистику по сопоставимым расценкам прошедших БФ. Если их нет, сохрани прочерки и поясни причину.",
        )
        return
    _audit_rate_marks(blockers, sheet, rows, passed_names)


def _audit_reconciled_unit_rates(blockers: list[dict], sheet, participants: list[str], bids: str | None) -> None:
    if sheet is None or not bids or not Path(bids).is_dir():
        return
    rows = _rows(sheet)
    if len(rows) < 2:
        return
    headers = _header_map(rows[0])
    title = next((index for text, index in headers.items() if "позици" in text or "наименован" in text), None)
    quantity = next((index for text, index in headers.items() if "количеств" in text or "тираж" in text), None)
    if title is None or quantity is None:
        return
    root = Path(bids)
    candidates = list(_offer_paths(root))
    for participant in participants:
        token = _compact(participant)
        gross = next((index for text, index in headers.items()
                      if token in _compact(text) and "с ндс" in text and "базов" not in text), None)
        net = next((index for text, index in headers.items()
                    if token in _compact(text) and "без ндс" in text and "базов" not in text), None)
        paths = [path for path in candidates if any(token in _compact(part) for part in path.relative_to(root).parts[:-1])]
        if gross is None or len(token) < 6 or len(paths) != 1:
            continue
        source = paths[0]
        try:
            offer = read_offer_rows(str(source), max_rows=120)
        except (InputError, OSError, ValueError, BadZipFile):
            continue
        source_rates = offer.get("unit_from_line_totals", {})
        expected: dict[tuple[str, float | None], list[tuple[int, list[float | None]]]] = {}
        for number, item in zip(offer.get("row_numbers", []), offer.get("rows", [])):
            if not item[0] or number not in source_rates or _number(item[2]) is not None:
                continue
            key = (_compact(item[0]), _number(item[1]))
            expected.setdefault(key, []).append((number, source_rates[number]))
        discrepancies = []
        replacements = {}
        for row_index, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
            actual = _number(row[gross]) if gross < len(row) else None
            if actual is None or max(title, quantity) >= len(row) or not row[title]:
                continue
            key = _compact(str(row[title])[:80])
            actual_quantity = _number(row[quantity])
            proven = expected.get((key, actual_quantity))
            invalid_quantity = actual_quantity is not None and actual_quantity % 1 and re.search(r"\bшт\b", _norm(rows[0][quantity]))
            if not proven and invalid_quantity:
                possible = [(count, rates) for (label, count), rates in expected.items() if label == key]
                if len(possible) == 1:
                    count, proven = possible[0]
                    replacements[sheet.cell(row_index, quantity + 1).coordinate] = count
            if proven and (invalid_quantity or all(abs(actual - rates[0]) > 0.01 for _number_row, rates in proven)):
                ref, (rate, net_rate) = proven[0]
                discrepancies.append(f"{row[title]}: {fmt_money(actual)}, из строки {ref} КП {fmt_money(rate)}")
                if len({tuple(rates) for _number_row, rates in proven}) == 1:
                    replacements[sheet.cell(row_index, gross + 1).coordinate] = rate
                    if net is not None and net_rate is not None:
                        replacements[sheet.cell(row_index, net + 1).coordinate] = net_rate
        if discrepancies:
            examples = ", ".join(f"{address}={price:g}" for address, price in list(replacements.items())[:32])
            _add(
                blockers, "расценки", sheet.title,
                f"У {participant} единичные цены с НДС расходятся с суммами строк и количеством в «{source.name}»: "
                + " | ".join(discrepancies[:3]),
                "Уточни состав суммы строки, включая комиссию и надбавки. Согласуй нетто и брутто за единицу с исходными "
                "колонками и количеством. Не смешивай базовую цену и стоимость с надбавкой. "
                + ("Контрольные значения количества и цен по исходным строкам КП: " + examples if examples else ""),
                cells=list(replacements)[:32],
            )


def _audit_rate_marks(blockers: list[dict], sheet, rows: list[list[object]], passed_names: set[str]) -> None:
    headers = _header_map(rows[0])
    dump_col = _find_col(headers, "демпинг")
    average_col = _find_col(headers, "среднее")
    minimum_col = _find_col(headers, "минимум")
    maximum_col = _find_col(headers, "максимум")
    if dump_col is None or average_col is None or minimum_col is None or maximum_col is None:
        return
    price_cols = [
        (header[: -len(" с ндс")], index)
        for header, index in headers.items()
        if header.endswith(" с ндс") and "нмц" not in header
    ]
    for rindex, row in enumerate(rows[1:], start=2):
        prices: list[tuple[str, float, int]] = []
        for header, index in price_cols:
            if index >= len(row):
                continue
            price = _number(row[index])
            if price is not None:
                prices.append((header, price, index))
        eligible = [(name, price) for name, price, _index in prices if " ".join(name.split()).casefold() in passed_names]
        eligible_values = [price for _name, price in eligible]
        expected_values = (
            (sum(eligible_values) / len(eligible_values), min(eligible_values), max(eligible_values))
            if eligible_values
            else (None, None, None)
        )
        for column, expected, label in (
            (average_col, expected_values[0], "среднее"),
            (minimum_col, expected_values[1], "минимум"),
            (maximum_col, expected_values[2], "максимум"),
        ):
            actual = _number(row[column]) if column < len(row) else None
            if (actual is None) != (expected is None) or (
                actual is not None and expected is not None and abs(actual - expected) > 0.005
            ):
                _add(
                    blockers,
                    "статистика расценок",
                    sheet.title,
                    f"Неверное значение «{label}» по участникам, прошедшим БФ, в строке {rindex}.",
                    "Перенеси цены участников через copy_offer_rates, передав актуальный список прошедших БФ.",
                )
                return

        expected_dumping = []
        for participant, price in eligible:
            others = [other_price for other_name, other_price in eligible if other_name != participant]
            if others and price < (sum(others) / len(others)) * 0.75:
                expected_dumping.append(participant)
        dump_text = _compact(row[dump_col]) if dump_col < len(row) else ""
        expected_text = ", ".join(expected_dumping) if expected_dumping else ("нет" if len(eligible) > 1 else "—")
        if dump_text != _compact(expected_text):
            _add(
                blockers,
                "демпинг расценки",
                sheet.title,
                f"В строке {rindex} признак демпинга не совпадает с расчётом по среднему остальных прошедших БФ участников.",
                "Обнови демпинг через copy_offer_rates; сравнивай только с другими прошедшими БФ, у которых есть эта позиция.",
            )
            return
        if len(prices) < 2:
            continue
        cheapest = min(price for _header, price, _index in prices)
        winners = [item for item in prices if item[1] == cheapest]
        if len(winners) != 1:
            continue
        _header, _price, index = winners[0]
        if not _pale_green(sheet.cell(rindex, index + 1)):
            _add(
                blockers,
                "расценки",
                sheet.title,
                "Расценка ниже конкурента по строке не залита бледно-зелёным.",
                "Залей ячейку с более низкой ценой с НДС. Это делает copy_offer_rates.",
            )
            return
def _docs_split_nmc(docs: str | None) -> tuple[str, tuple[str, ...]] | None:
    if not docs or not Path(docs).is_dir():
        return None
    for path in sorted(Path(docs).iterdir()):
        if path.suffix.casefold() not in {".docx", ".txt"} or not re.search(r"закупочн|извещен", path.stem, re.I):
            continue
        try:
            text, _warnings = document_text(path)
        except (OSError, ValueError, InputError, TypeError, BadZipFile):
            continue
        heading = re.search(
            r"^\s*(?:\d+\s*\|\s*)?(?:начальная\s*\(?максимальная\)?\s+цена\s+(?:закупки|договора)|нмц\b)",
            text, re.I | re.M,
        )
        if not heading:
            continue
        section = re.split(r"\n\s*(?:\d+\s*\||начальная\s*\(?максимальная\)?)", text[heading.end():heading.end() + 2000], maxsplit=1, flags=re.I)[0]
        lines: dict[str, str] = {}
        for line in section.splitlines():
            match = re.fullmatch(
                r"([^|]{3,160}?)[–—-]\s*\d[\d\s.,]*\s*руб\w*\.?\s+с\s+(?:уч[её]том\s+)?ндс[^|]*",
                line.strip(), re.I,
            )
            if match:
                lines[_norm(match.group(1))] = line.strip()
        if len(lines) >= 2:
            return path.name, tuple(lines.values())
    return None


def _audit_customers(blockers: list[dict], sheet, docs: str | None) -> None:
    rows = _rows(sheet) if sheet is not None else []
    split = _docs_split_nmc(docs)
    if split and len(rows) < len(split[1]) + 1:
        filename, lines = split
        _add(
            blockers, "заказчики", sheet.title if sheet is not None else "нет листа",
            f"В документе «{filename}» есть отдельные НМЦ, но детализация неполная: " + " | ".join(lines[:8]),
            "Добавь детализацию по каждому заказчику. Объёмы возьми из ТЗ или спецификации, НМЦ — из документации. "
            "Покажи НМЦ с НДС, без НДС и сумму НДС. Итоги победителя указывай после подтверждения решения.",
        )
        return
    if len(rows) < 2:
        return
    headers = _header_map(rows[0])
    header_blob = " ".join(headers)
    if "с ндс" in header_blob and ("без ндс" not in header_blob or header_blob.count("ндс") < 3):
        _add(
            blockers,
            "три цены",
            sheet.title,
            "У НМЦ по заказчикам нет трёх столбцов: с НДС, без НДС, сумма НДС.",
            "Покажи НМЦ и итоговую цену тремя столбцами. Ранжир и экономия считаются по цене с НДС.",
        )


def _audit_qualification(blockers: list[dict], whole: str, requirements: list[str]) -> None:
    if len(requirements) < 1:
        return
    missing: list[str] = []
    for text in requirements:
        key = _norm(text)[:60]
        if key and key in whole:
            continue
        missing.append(text)
    for text in requirements:
        norm = _norm(text)
        expert_source = ("экспертн" in norm and "групп" in norm) or (
            "подразделени" in norm and "заказчик" in norm
        )
        if not expert_source:
            continue
        needle = "экспертн" if "экспертн" in norm else "подразделени"
        pos = norm.find(needle)
        window = norm[max(0, pos - 24) : pos + 48]
        if window not in whole or "требуется экспертная оценка" not in whole:
            _add(
                blockers,
                "эксперт",
                "Блок-факторы",
                "Строка, которую оценивает заказчик, сокращена или без фразы «требуется экспертная оценка».",
                "Перенеси формулировку требования целиком, включая кто оценивает, и поставь каждому участнику дословно «требуется экспертная оценка». Пока эта строка открыта, итог «не пройдены», победителя нет, экономия «—».",
            )
            break
    if missing:
        examples = " | ".join(text[:105] for text in missing[:4])
        _add(
            blockers,
            "квалификация",
            "Блок-факторы",
            f"В своде не совпадает начало {len(missing)} из {len(requirements)} требований. Примеры: {examples}",
            "Перенеси формулировки Общих и Квалификационных требований из колонки требований, сохраняя исходные условия. Подтверждающие документы бери из соседней колонки.",
        )


def _audit_expert_method(blockers: list[dict], book, whole: str, docs: str | None) -> None:
    if not docs or not Path(docs).is_dir():
        return
    if any(fragment in whole for fragment in ("вес критери", "значимость критери", "вес показател")):
        return
    if _sheet(book, "экспертная оценка", "методика оценки") is not None:
        return
    for path in Path(docs).rglob("*.xlsx"):
        label = path.stem.casefold().replace("_", " ")
        if not re.search(r"методик\w*\s+оценк", label):
            continue
        try:
            source = load_workbook(path, read_only=True, data_only=True)
        except (OSError, ValueError, BadZipFile):
            continue
        try:
            for sheet in source:
                text = _blob([list(row) for row in sheet.iter_rows(max_row=30, max_col=12, values_only=True)])
                if "критери" not in text or "вес" not in text or "эксперт" not in text:
                    continue
                _add(
                    blockers, "эксперт", "нет описания методики",
                    f"В документации есть Методика оценки с весами и экспертными критериями: «{path.name}», лист «{sheet.title}».",
                    "Добавь критерии, веса, этапы и порядок расчёта из исходного листа. "
                    "Фактические баллы переноси из решения заказчика, а при его отсутствии пометь оценку ожидаемой.",
                )
                return
        finally:
            source.close()


def _savings_present(book) -> bool:
    for name in book.sheetnames:
        rows = _rows(book[name])
        if not rows:
            continue
        if "экономи" in _norm(name):
            for row in rows[1:]:
                if row and "экономи" in _norm(row[0]) and any(_number(value) is not None for value in row[1:]):
                    return True
        headers = _header_map(rows[0])
        columns = [index for header, index in headers.items() if "эконом" in header]
        for column in columns:
            for row in rows[1:]:
                if column < len(row) and _number(row[column]) is not None:
                    return True
    return False


def _audit_finish(
    blockers: list[dict],
    ranking_rows: list[list[object]],
    whole: str,
    factor_rows: list[list[object]],
    savings_present: bool,
    savings_text: str = "",
) -> None:
    if not ranking_rows:
        _add(blockers, "ранжир", "нет листа", "Листа ранжира нет.", "Собери ранжир по цене с НДС после оценки блок-факторов.")
        return
    headers = " ".join(_norm(cell) for cell in ranking_rows[0])
    expert_open = any(
        _is_expert_row(row) or any(_norm(cell) == "требуется экспертная оценка" for cell in row)
        for row in factor_rows
    )
    if expert_open and _someone_passed(ranking_rows):
        _add(
            blockers,
            "победитель",
            "Ранжир",
            "Есть строка экспертной оценки, а в ранжире стоит «пройдены».",
            "До решения заказчика укажи, что оценка не завершена; победителя и экономию не определяй.",
        )
    if expert_open and savings_present:
        _add(
            blockers,
            "экономия",
            "Экономия",
            "Экономия посчитана, хотя строку ещё оценивает заказчик.",
            "Победителя нет. В сумме экономии поставь «—».",
        )
    if savings_present and _winner_not_assigned(savings_text):
        _add(
            blockers, "экономия", "Экономия",
            "На листе есть числовая экономия и одновременно указано, что победитель не определён.",
            "Оставь сумму экономии прочерком до подтверждения решения о победителе.",
        )
    if "ранг" not in headers:
        _add(blockers, "ранг", "Ранжир", "В ранжире нет столбца ранга.", "Добавь ранг по цене с НДС среди прошедших блок-факторы. Пока оценки нет, ранг не назначай и пункт оставь незакрытым.")
    if "демпинг" not in headers and "демпинг" not in whole:
        _add(
            blockers,
            "демпинг",
            "Ранжир",
            "Признак демпинга итоговой цены нигде не показан.",
            "Добавь столбец демпинга по цене с НДС. Это отдельно от демпинга одной расценки.",
        )
    if not savings_present:
        explanation = _norm(savings_text)
        legacy_explanation = _norm(whole)
        if not explanation and "эконом" in legacy_explanation and not _someone_passed(ranking_rows):
            explanation = legacy_explanation
        if _winner_not_assigned(explanation) and any(
            reason in explanation for reason in (
                "не прошл", "не прошёл", "не пройден", "не подтвержден", "не подтверждён",
                "не представлен", "нет решения", "нет официального решения", "решение отсутств", "эксперт",
                "нет подтвержденного", "нет подтверждённого",
                "расхожден", "ожидает решения", "решение не", "оценивает заказчик",
                "до подтверждения решения",
            )
        ):
            return
        _add(
            blockers, "экономия", "Экономия",
            "Нет расчёта экономии или объяснения, почему она не рассчитана.",
            "Если есть подтверждённое решение о победителе, приведи расчёт. "
            "В противном случае поставь прочерк и укажи на листе причину, по которой победитель не определён.",
        )


def delivery_nudge(audit: dict) -> str | None:
    if audit.get("ready"):
        return None
    lines = [
        "Аудит свода не пройден. Пользователю этот файл не сдавай и не называй его готовым.",
        "Исправь каждый пункт инструментами записи и снова вызови audit_svod по тому же пути.",
    ]
    for item in audit.get("blockers") or []:
        lines.append(f"- {item.get('sheet')}: {item.get('what')} {item.get('fix')}")
    return "\n".join(lines)

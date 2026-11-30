from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from agent.analyze.models import Analysis, FactorCheck, Participant
from agent.format_ru import RU_MONEY_FORMAT, fmt_pct, plain


NAVY = "0E2A47"
BLUE = "1F4E79"
GREEN = "E5F6EC"
RED = "FDECEC"
GOLD = "FFF6DE"
INK = "1C2833"
MUTED = "5C6B7A"
LINE = "D5DEE8"
WHITE = "FFFFFF"

THIN = Border(
    left=Side(style="thin", color=LINE),
    right=Side(style="thin", color=LINE),
    top=Side(style="thin", color=LINE),
    bottom=Side(style="thin", color=LINE),
)
WRAP = Alignment(wrap_text=True, vertical="center")
CENTER = Alignment(wrap_text=True, vertical="center", horizontal="center")


def write_excel(analysis: Analysis, path: Path) -> None:
    book = Workbook()
    ranking = book.active
    ranking.title = "1. Ранжир"
    _ranking(ranking, analysis)
    _factors(book.create_sheet("БФ_Общие требования_"), analysis, "general", "общие требования")
    _factors(
        book.create_sheet("БФ_Квалификационные требования_"),
        analysis,
        "qualification",
        "квалификационные требования и качество",
    )
    _savings(book.create_sheet("Экономия"), analysis)
    if analysis.template == "svod2":
        _rates(book.create_sheet("Сравнение расценок"), analysis)
        _offers(book.create_sheet("СВОД КП"), analysis)
    path.parent.mkdir(parents=True, exist_ok=True)
    book.save(path)


def _header(cell, text: str) -> None:
    cell.value = plain(text, 500)
    cell.font = Font(name="Calibri", bold=True, color=WHITE, size=11)
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.alignment = CENTER
    cell.border = THIN


def _cell(
    cell,
    value,
    *,
    bold: bool = False,
    fill: str | None = None,
    center: bool = False,
    money: bool = False,
) -> None:
    if isinstance(value, float):
        cell.value = value
        cell.number_format = RU_MONEY_FORMAT if money else '#,##0.00'
    else:
        cell.value = value if isinstance(value, (int, float)) else plain(value, 4000)
        if money and isinstance(value, int) and not isinstance(value, bool):
            cell.number_format = RU_MONEY_FORMAT
    cell.font = Font(name="Calibri", bold=bold, color=INK, size=11)
    cell.alignment = CENTER if center else WRAP
    cell.border = THIN
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)


def _paint_flag(cell, value: str) -> None:
    fill = GREEN if value == "ДА" else RED if value == "НЕТ" else None
    text = "соответствует" if value == "ДА" else "не соответствует" if value == "НЕТ" else value
    _cell(cell, text, center=True, fill=fill, bold=True)


def _rank_sort_key(item: Participant) -> tuple[int, float, str]:
    if item.rank.isdigit():
        return (0, -int(item.rank), item.name)
    if item.bf_ok:
        return (1, 0.0, item.name)
    return (2, 0.0, item.name)


def _ranking(sheet: Worksheet, analysis: Analysis) -> None:
    headers = [
        "№",
        "Участник",
        "Соответствие БФ",
        "Цена договора, руб., с НДС",
        "Переторжка, руб. с НДС",
        "Отклонение от среднего без max и min, %",
        "Признаки демпинга",
        "Время поступления последнего КП",
        "Ранг",
        "Цена для экономии, руб. с НДС",
    ]
    if analysis.score_mode == "points":
        headers.extend(
            ["Балл: цена", "Балл: квалификация", "Балл: качество", "Итого баллов"]
        )
    for col, header in enumerate(headers, start=1):
        _header(sheet.cell(1, col), header)
    ordered = sorted(analysis.participants, key=_rank_sort_key)
    for index, item in enumerate(ordered, start=1):
        row = index + 1
        values: list[object] = [
            index,
            _person(item),
            "ДА" if item.bf_ok else "НЕТ",
            item.price,
            item.retorg_price if item.retorg_price is not None else "—",
            item.deviation_pct if item.deviation_pct is not None else "—",
            item.dumping,
            item.received_at or "—",
            item.rank,
            item.final_price if item.final_price is not None else "—",
        ]
        if analysis.score_mode == "points":
            values.extend(
                [
                    item.price_score if item.price_score is not None else "—",
                    item.qual_score if item.qual_score is not None else "—",
                    item.quality_score if item.quality_score is not None else "—",
                    item.total_score if item.total_score is not None else "—",
                ]
            )
        for col, value in enumerate(values, start=1):
            if col == 3:
                _paint_flag(sheet.cell(row, col), str(value))
            elif col == 7:
                fill = RED if value == "ДА" else GREEN if value == "НЕТ" else None
                _cell(sheet.cell(row, col), value, center=True, fill=fill, bold=True)
            else:
                fill = GOLD if item.rank == "1" else None
                _cell(sheet.cell(row, col), value, fill=fill, center=col in {1, 9}, money=col in {4, 5, 10})
        if item.comment:
            sheet.row_dimensions[row].height = 32
    foot = len(ordered) + 3
    _cell(sheet.cell(foot, 1), "Опорное среднее без max и min")
    _cell(sheet.cell(foot, 2), analysis.trimmed_mean if analysis.trimmed_mean is not None else "—", money=True)
    _cell(sheet.cell(foot + 1, 1), "Порог демпинга (25% ниже этого среднего)")
    _cell(
        sheet.cell(foot + 1, 2),
        analysis.dumping_threshold if analysis.dumping_threshold is not None else "—",
        money=True,
    )
    _cell(sheet.cell(foot + 2, 1), "Среднее цен заявок, соответствующих БФ")
    _cell(sheet.cell(foot + 2, 2), analysis.avg_bf if analysis.avg_bf is not None else "—", money=True)
    _cell(sheet.cell(foot + 3, 1), analysis.savings_note)
    sheet.merge_cells(start_row=foot + 3, start_column=1, end_row=foot + 3, end_column=6)
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(2, len(ordered) + 1)}"
    sheet.freeze_panes = "A2"
    _page(sheet)
    sheet.row_dimensions[1].height = 36
    _widths(sheet, [6, 36, 22, 24, 24, 28, 18, 28, 20, 24, 16, 20, 18, 16])


def _factors(sheet: Worksheet, analysis: Analysis, kind: str, title: str) -> None:
    factors = [
        factor
        for factor in analysis.docs.factors
        if factor.kind == kind or (kind == "qualification" and factor.kind == "quality")
    ]
    sheet["A1"] = plain(
        f"БЛОК-ФАКТОРЫ · {analysis.procedure} · {title}. {analysis.docs.subject}",
        500,
    )
    sheet["A1"].font = Font(name="Calibri", bold=True, size=14, color=NAVY)
    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
    base = ["№", "Блок-фактор", "Вариант оценки", "Подтверждающие документы"]
    for col, header in enumerate(base, start=1):
        _header(sheet.cell(3, col), header)
        _header(sheet.cell(4, col), header)
    people = analysis.participants
    for index, person in enumerate(people):
        start = 5 + index * 3
        _header(sheet.cell(3, start), _person(person))
        sheet.merge_cells(start_row=3, start_column=start, end_row=3, end_column=start + 2)
        for offset, subtitle in enumerate(
            (
                "Документы представлены",
                "Соответствует",
                "Комментарий",
            )
        ):
            _header(sheet.cell(4, start + offset), subtitle)
    if not factors:
        _cell(sheet.cell(5, 1), "—")
        _cell(sheet.cell(5, 2), "Такие блок-факторы в документации не выделены.")
        sheet.merge_cells(start_row=5, start_column=2, end_row=5, end_column=4)
    for row_index, factor in enumerate(factors, start=5):
        _cell(sheet.cell(row_index, 1), factor.number, center=True)
        _cell(sheet.cell(row_index, 2), factor.text)
        _cell(sheet.cell(row_index, 3), factor.evaluation, center=True)
        _cell(sheet.cell(row_index, 4), factor.confirm_docs or "—")
        sheet.row_dimensions[row_index].height = 48
        for index, person in enumerate(people):
            check = _find_check(person, factor.number)
            start = 5 + index * 3
            presented = check.presented if check else "—"
            complies = check.complies if check else "—"
            comment = check.comment if check else ""
            _cell(
                sheet.cell(row_index, start),
                presented,
                center=True,
                fill=GREEN if presented == "ДА" else RED if presented == "НЕТ" else None,
                bold=True,
            )
            _cell(
                sheet.cell(row_index, start + 1),
                complies,
                center=True,
                fill=GREEN if complies == "ДА" else RED if complies == "НЕТ" else None,
                bold=True,
            )
            _cell(sheet.cell(row_index, start + 2), comment or "—")
    note_row = 6 + len(factors)
    _cell(
        sheet.cell(note_row, 1),
        "Несоответствие хотя бы одному блок-фактору не допускает участника к ранжированию.",
    )
    sheet.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=4)
    sheet.freeze_panes = "E5"
    _page(sheet)
    widths = [8, 55, 16, 40]
    for _person_index in people:
        widths.extend([16, 16, 36])
    _widths(sheet, widths)
    sheet.row_dimensions[1].height = 30


def _savings(sheet: Worksheet, analysis: Analysis) -> None:
    sheet["A1"] = "Закупочная экономия"
    sheet["A1"].font = Font(name="Calibri", bold=True, size=16, color=NAVY)
    rows = [
        ("Процедура", analysis.procedure, False),
        ("Шаблон", analysis.template_label, False),
        ("НМЦ, руб. с НДС", analysis.docs.nmc if analysis.docs.nmc is not None else "не установлена", True),
        ("Среднее цен заявок, соответствующих БФ, руб. с НДС", analysis.avg_bf if analysis.avg_bf is not None else "—", True),
        ("Победитель", analysis.winner or "не определён", False),
        ("Цена победителя, руб. с НДС", analysis.winner_price if analysis.winner_price is not None else "—", True),
        ("Закупочная экономия, руб. с НДС", analysis.savings_amount if analysis.savings_amount is not None else "—", True),
        ("Закупочная экономия, %", fmt_pct(analysis.savings_percent), False),
        ("Как посчитано", analysis.savings_note, False),
        ("Бюджетная экономия", "не рассчитывается и не выводится", False),
    ]
    for index, (label, value, is_money) in enumerate(rows, start=3):
        _cell(sheet.cell(index, 1), label, bold=True, fill="F4F7FB")
        fill = GOLD if "Закупочная экономия, руб" in label else None
        _cell(sheet.cell(index, 2), value, fill=fill, money=is_money)
    head = 15
    for col, header in enumerate(("Участник, соответствующий БФ", "Цена заявки, руб. с НДС"), start=1):
        _header(sheet.cell(head, col), header)
    row = head + 1
    any_row = False
    for item in analysis.participants:
        if not item.bf_ok or item.price is None:
            continue
        any_row = True
        _cell(sheet.cell(row, 1), _person(item), fill=GOLD if item.rank == "1" else None)
        _cell(sheet.cell(row, 2), item.price, fill=GOLD if item.rank == "1" else None, money=True)
        row += 1
    if not any_row:
        _cell(sheet.cell(row, 1), "Нет заявок, соответствующих блок-факторам.")
    _widths(sheet, [62, 55])
    _page(sheet)


def _rates(sheet: Worksheet, analysis: Analysis) -> None:
    sheet["A1"] = plain(f"Сравнение расценок · {analysis.procedure} · {analysis.docs.subject}", 400)
    sheet["A1"].font = Font(name="Calibri", bold=True, size=14, color=NAVY)
    sheet["A2"] = (
        "Цены по позициям — стоимость за единицу (набор/концепцию) с НДС из формы КП; "
        "итоговая цена заявки — на листе «Свод коммерческих предложений»."
    )
    sheet["A2"].font = Font(name="Calibri", italic=True, size=10, color="666666")
    headers = ["№", "Раздел", "Наименование"]
    compared = [item for item in analysis.participants if item.bf_ok]
    if not compared:
        compared = list(analysis.participants)
    headers.extend(item.name for item in compared)
    headers.append("Средняя расценка, руб. с НДС")
    for col, header in enumerate(headers, start=1):
        _header(sheet.cell(3, col), header)
    catalog: list[tuple[str, str]] = []
    seen: set[str] = set()
    for person in compared:
        for item in person.line_items:
            key = item.name.strip().lower()
            if key in seen:
                continue
            seen.add(key)
            catalog.append((item.section, item.name))
    if not catalog:
        _cell(sheet.cell(4, 1), "—")
        _cell(sheet.cell(4, 2), "Позиции коммерческих предложений в файлах заявок не выделены.")
        sheet.merge_cells(start_row=4, start_column=2, end_row=4, end_column=4)
    for index, (section, name) in enumerate(catalog, start=1):
        row = index + 3
        _cell(sheet.cell(row, 1), index, center=True)
        _cell(sheet.cell(row, 2), section or "—")
        _cell(sheet.cell(row, 3), name)
        prices: list[float] = []
        for offset, person in enumerate(compared):
            price = _item_price(person, name)
            if price is None:
                _cell(sheet.cell(row, 4 + offset), "нет в КП", center=True, fill=RED)
            else:
                prices.append(price)
                _cell(sheet.cell(row, 4 + offset), price, money=True)
        average = sum(prices) / len(prices) if prices else None
        _cell(sheet.cell(row, 4 + len(compared)), average if average is not None else "—", money=True)
    _widths(sheet, [6, 28, 55] + [22] * max(1, len(compared)) + [24])
    sheet.freeze_panes = "D4"
    sheet.auto_filter.ref = f"A3:{get_column_letter(len(headers))}{max(4, 3 + len(catalog))}"
    _page(sheet)


def _offers(sheet: Worksheet, analysis: Analysis) -> None:
    sheet["A1"] = plain(f"СВОД коммерческих предложений · {analysis.docs.subject}", 400)
    sheet["A1"].font = Font(name="Calibri", bold=True, size=14, color=NAVY)
    _header(sheet.cell(3, 1), "Наименование")
    col = 2
    for person in analysis.participants:
        _header(sheet.cell(3, col), person.name)
        sheet.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col + 1)
        _header(sheet.cell(4, col), "руб. с НДС")
        _header(sheet.cell(4, col + 1), "руб. без НДС")
        col += 2
    sections: list[str] = []
    for person in analysis.participants:
        for item in person.line_items:
            if item.section and item.section not in sections:
                sections.append(item.section)
    rows = sections or ["Итого за комплекс"]
    for index, section in enumerate(rows):
        row = 5 + index
        _cell(sheet.cell(row, 1), section, bold=True)
        col = 2
        for person in analysis.participants:
            with_vat, without_vat = _section_sum(person, section, use_total=not sections)
            _cell(sheet.cell(row, col), with_vat if with_vat is not None else "—", money=True)
            _cell(sheet.cell(row, col + 1), without_vat if without_vat is not None else "—", money=True)
            col += 2
    total_row = 5 + len(rows)
    _cell(sheet.cell(total_row, 1), "Итого цена заявки", bold=True, fill=GOLD)
    col = 2
    for person in analysis.participants:
        _cell(sheet.cell(total_row, col), person.price if person.price is not None else "—", fill=GOLD, bold=True, money=True)
        _cell(
            sheet.cell(total_row, col + 1),
            person.price_ex_vat if person.price_ex_vat is not None else "—",
            fill=GOLD,
            money=True,
        )
        col += 2
    _widths(sheet, [42] + [18, 18] * max(1, len(analysis.participants)))
    _page(sheet)


def _person(item: Participant) -> str:
    if item.inn:
        return f"{item.name}, ИНН {item.inn}"
    return item.name


def _find_check(person: Participant, number: str) -> FactorCheck | None:
    for check in person.checks:
        if check.number == number:
            return check
    return None


def _item_price(person: Participant, name: str) -> float | None:
    key = name.strip().lower()
    for item in person.line_items:
        if item.name.strip().lower() == key:
            return item.price
    return None


def _section_sum(person: Participant, section: str, *, use_total: bool) -> tuple[float | None, float | None]:
    if use_total:
        return person.price, person.price_ex_vat
    prices = [item.price for item in person.line_items if item.section == section and item.price is not None]
    if not prices:
        return None, None
    return float(sum(prices)), None


def _page(sheet: Worksheet) -> None:
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True


def _widths(sheet: Worksheet, widths: list[int]) -> None:
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width

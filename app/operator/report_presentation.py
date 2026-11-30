from __future__ import annotations

from io import BytesIO

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.util import Inches, Pt

from agent.format_ru import fmt_money
from app.operator.workbook_tools import RU_MONEY_FORMAT, _lot_heading, _normalized_label


def _section_order(title: str) -> int:
    title = title.casefold()
    if "квалификац" in title:
        return 1
    if "бф" in title or "блок-фактор" in title:
        return 0
    if "ранжир" in title:
        return 2
    if "экономи" in title:
        return 3
    return 4


def _display_value(cached, original) -> str:
    value = cached.value
    if cached.data_type == "e":
        return f"Ошибка Excel ({value})"
    if value is None:
        return "Не рассчитано в Excel" if original.data_type == "f" else ""
    if cached.number_format == RU_MONEY_FORMAT and isinstance(value, (int, float)):
        return fmt_money(value) + " ₽"
    return str(value)


def _is_offer_summary(title: str) -> bool:
    return "свод кп" in title or "свод коммерческ" in title


def _table_header(rows, title: str) -> int:
    for index, (_, row) in enumerate(rows):
        labels = {_normalized_label(value) for value in row}
        if "ранжир" in title and "участник" in labels:
            if any("цена" in label or "ранг" in label for label in labels):
                return index
        if _is_offer_summary(title) and {"участник", "наименование", "лот", "цена с ндс"} <= labels:
            return index
    return 0


def _table_sections(title: str, header: list[str], body):
    labels = [_normalized_label(value) for value in header]
    if not _is_offer_summary(title) or not {"лот", "наименование"} <= set(labels):
        return [("", body)]
    name_column = labels.index("наименование")
    sections = []
    current_name, current_rows = "", []
    for row_number, values in body:
        if _lot_heading(values[name_column]) and not any(
            value for index, value in enumerate(values) if index != name_column
        ):
            if current_rows:
                sections.append((current_name, current_rows))
            current_name, current_rows = values[name_column], []
        else:
            current_rows.append((row_number, values))
    if current_rows:
        sections.append((current_name, current_rows))
    return sections or [("", [])]


def _column_pages(columns: list[int], anchor: int):
    if len(columns) <= 6:
        yield columns
        return
    detail_columns = [column for column in columns if column != anchor]
    for start in range(0, len(detail_columns), 5):
        yield [anchor, *detail_columns[start:start + 5]]


def build_report_presentation(workbook: bytes, procedure: str) -> BytesIO:
    """Build slides from the exact reviewed workbook without another model call."""
    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)
    cover = presentation.slides.add_slide(presentation.slide_layouts[0])
    cover.shapes.title.text = f"Свод закупки {procedure}"
    cover.placeholders[1].text = "По проверенной версии Excel-свода"
    book = load_workbook(BytesIO(workbook), read_only=True, data_only=True)
    original_book = None
    try:
        original_book = load_workbook(BytesIO(workbook), read_only=True, data_only=False)
        for sheet in sorted(book, key=lambda page: _section_order(page.title)):
            title = _normalized_label(sheet.title)
            if not any(term in title for term in (
                "ранжир", "свод кп", "свод коммерческ", "бф", "блок-фактор", "квалификац",
                "замечан", "экономи", "эксперт", "методик", "детализац", "расцен",
            )):
                continue
            rows = []
            original_sheet = original_book[sheet.title]
            row_pairs = zip(sheet.iter_rows(), original_sheet.iter_rows(), strict=True)
            for row_number, (cached_row, original_row) in enumerate(row_pairs, 1):
                values = [_display_value(cell, original) for cell, original in zip(cached_row, original_row, strict=True)]
                if any(values):
                    rows.append((row_number, values))
            if not rows:
                continue
            header_row, *body = rows[_table_header(rows, title):]
            header = header_row[1]
            labels = [_normalized_label(label) for label in header]
            for section, section_rows in _table_sections(title, header, body):
                columns = [i for i, label in enumerate(header) if label or any(row[i] for _, row in section_rows)]
                anchor = next((i for label in ("наименование", "участник") for i in columns if labels[i] == label), columns[0])
                for group in _column_pages(columns, anchor):
                    for offset in range(0, max(1, len(section_rows)), 6):
                        page = [header_row, *section_rows[offset:offset + 6]]
                        slide = presentation.slides.add_slide(presentation.slide_layouts[5])
                        slide.shapes.title.text = f"{sheet.title} — {section}" if section else sheet.title
                        table = slide.shapes.add_table(
                            len(page), len(group), Inches(0.55), Inches(1.45), Inches(12.2), Inches(0.8 * len(page))
                        ).table
                        for row_index, (row_number, values) in enumerate(page):
                            for col_index, column in enumerate(group):
                                value = values[column]
                                cell = table.cell(row_index, col_index)
                                address = f"{get_column_letter(column + 1)}{row_number}"
                                cell.text = value if len(value) <= 150 else f"{value[:120]}… (Excel {address})"
                                cell.text_frame.word_wrap = True
                                for paragraph in cell.text_frame.paragraphs:
                                    paragraph.font.size = Pt(11)
    finally:
        book.close()
        if original_book is not None:
            original_book.close()
    output = BytesIO()
    presentation.save(output)
    output.seek(0)
    return output

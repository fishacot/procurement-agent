from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from agent.analyze.models import Analysis, Participant
from agent.format_ru import fmt_money, fmt_pct, plain, plural


NAVY = RGBColor(0x0E, 0x2A, 0x47)
INK = RGBColor(0x1C, 0x28, 0x33)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREEN = RGBColor(0x1B, 0x7F, 0x4E)
RED = RGBColor(0xB4, 0x23, 0x18)
GOLD = RGBColor(0x8A, 0x6A, 0x12)
PAPER = RGBColor(0xF4, 0xF7, 0xFB)
LINE = RGBColor(0xD5, 0xDE, 0xE8)


def write_pptx(analysis: Analysis, path: Path) -> None:
    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)
    _title_slide(presentation, analysis)
    _factor_slides(presentation, analysis)
    _rank_slide(presentation, analysis)
    path.parent.mkdir(parents=True, exist_ok=True)
    presentation.save(path)


def _blank(presentation: Presentation):
    return presentation.slides.add_slide(presentation.slide_layouts[6])


def _box(slide, left, top, width, height, fill: RGBColor):
    shape = slide.shapes.add_shape(1, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    return shape


def _text(slide, left, top, width, height, content: str, *, size=18, bold=False, color=INK, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(left, top, width, height)
    frame = box.text_frame
    frame.word_wrap = True
    lines = plain(content, 1200).split("\n") or [""]
    for index, line in enumerate(lines):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.alignment = align
        run = paragraph.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
        run.font.name = "Calibri"
    return box


def _title_slide(presentation: Presentation, analysis: Analysis) -> None:
    slide = _blank(presentation)
    _box(slide, 0, 0, presentation.slide_width, presentation.slide_height, NAVY)
    _box(slide, 0, 0, Inches(0.18), presentation.slide_height, RGBColor(0xC4, 0xA3, 0x5A))
    kind = {
        "RFI": "RFI",
        "переторжка": "Переторжка",
    }.get(analysis.docs.procedure_kind, "Конкурентная закупка")
    _text(slide, Inches(0.6), Inches(0.45), Inches(8), Inches(0.4), analysis.event_date, size=16, color=WHITE)
    _text(slide, Inches(0.6), Inches(1.5), Inches(12), Inches(0.5), f"{kind}:", size=20, color=RGBColor(0xD6, 0xE2, 0xF0))
    _text(
        slide,
        Inches(0.6),
        Inches(2.1),
        Inches(12),
        Inches(2.2),
        f"«{analysis.docs.subject}»",
        size=28,
        bold=True,
        color=WHITE,
    )
    _text(slide, Inches(0.6), Inches(5.3), Inches(6), Inches(0.4), f"Исполнитель: {analysis.executor}", size=16, color=WHITE)
    _text(slide, Inches(0.6), Inches(5.8), Inches(6), Inches(0.4), f"Инициатор: {analysis.initiator}", size=16, color=WHITE)
    _box(slide, Inches(8.4), Inches(0.35), Inches(4.4), Inches(0.6), RGBColor(0xC4, 0xA3, 0x5A))
    _text(
        slide,
        Inches(8.4),
        Inches(0.42),
        Inches(4.4),
        Inches(0.45),
        analysis.procedure,
        size=18,
        bold=True,
        color=NAVY,
        align=PP_ALIGN.CENTER,
    )
    _text(
        slide,
        Inches(0.6),
        Inches(6.55),
        Inches(12),
        Inches(0.4),
        f"{analysis.template_label} · локальный разбор, запросы участникам не отправляются",
        size=14,
        color=RGBColor(0xD6, 0xE2, 0xF0),
    )


def _factor_slides(presentation: Presentation, analysis: Analysis) -> None:
    factors = list(analysis.docs.factors)
    people = list(analysis.participants)
    if not factors:
        slide = _blank(presentation)
        _footer_bar(slide, presentation, "Соответствие участников блок-факторам")
        _text(
            slide,
            Inches(0.4),
            Inches(1.2),
            Inches(12),
            Inches(1),
            "Блок-факторы в документации не выделены. Комплектность смотрите в Excel и в черновиках.",
            size=20,
        )
        _bid_count(slide, analysis)
        return
    factor_chunks = [factors[index : index + 4] for index in range(0, len(factors), 4)]
    people_chunks = [people[index : index + 5] for index in range(0, max(len(people), 1), 5)] or [[]]
    part = 1
    total = len(factor_chunks) * len(people_chunks)
    for group in people_chunks:
        for chunk in factor_chunks:
            slide = _blank(presentation)
            _footer_bar(slide, presentation, f"Соответствие участников блок-факторам — {part}")
            part += 1
            _matrix(slide, chunk, group)
            _bid_count(slide, analysis)
            _text(
                slide,
                Inches(0.4),
                Inches(6.85),
                Inches(9),
                Inches(0.35),
                f"Дополнительные материалы: Excel, листы БФ. Часть {part - 1} из {total}.",
                size=12,
                color=RGBColor(0x5C, 0x6B, 0x7A),
            )


def _matrix(slide, factors, people: list[Participant]) -> None:
    rows = 1 + len(factors)
    cols = 2 + len(people)
    table_shape = slide.shapes.add_table(rows, cols, Inches(0.35), Inches(1.15), Inches(12.6), Inches(5.3))
    table = table_shape.table
    table.columns[0].width = Inches(0.5)
    table.columns[1].width = Inches(6.2 if len(people) <= 3 else 4.6)
    rest = Inches(12.6) - table.columns[0].width - table.columns[1].width
    each = int(rest / max(len(people), 1))
    for index in range(len(people)):
        table.columns[2 + index].width = each
    headers = ["№", "Блок-факторы", *[person.name for person in people]]
    for col, header in enumerate(headers):
        _set_cell(table.cell(0, col), header, fill=NAVY, color=WHITE, bold=True, size=11)
    for row_index, factor in enumerate(factors, start=1):
        _set_cell(table.cell(row_index, 0), factor.number, bold=True, size=12)
        _set_cell(table.cell(row_index, 1), factor.text, size=11)
        for col_index, person in enumerate(people):
            check = next((item for item in person.checks if item.number == factor.number), None)
            mark = "✓" if check and check.complies == "ДА" else "✕"
            color = GREEN if mark == "✓" else RED
            _set_cell(table.cell(row_index, 2 + col_index), mark, bold=True, size=18, color=color)


def _rank_slide(presentation: Presentation, analysis: Analysis) -> None:
    slide = _blank(presentation)
    _footer_bar(slide, presentation, "Ход закупки · ценовые предложения")
    people = analysis.participants[:8]
    headers = ["Участник", "БФ", "Короткий список", "Цена, руб. с НДС", "Откл., %", "Демпинг", "Ранг"]
    if analysis.score_mode == "points":
        headers.append("Баллы")
    rows = 1 + max(len(people), 1)
    cols = len(headers)
    table_shape = slide.shapes.add_table(rows, cols, Inches(0.3), Inches(1.05), Inches(8.7), Inches(4.8))
    table = table_shape.table
    for col, header in enumerate(headers):
        _set_cell(table.cell(0, col), header, fill=NAVY, color=WHITE, bold=True, size=10)
    if not people:
        _set_cell(table.cell(1, 0), "Заявок нет", size=12)
    for index, person in enumerate(people, start=1):
        values = [
            person.name,
            "ДА" if person.bf_ok else "НЕТ",
            "ДА" if person.shortlist else "НЕТ",
            fmt_money(person.final_price),
            fmt_pct(person.deviation_pct),
            person.dumping,
            person.rank,
        ]
        if analysis.score_mode == "points":
            values.append(fmt_money(person.total_score).replace("—", "—") if person.total_score is None else f"{person.total_score:.2f}")
        for col, value in enumerate(values):
            color = INK
            if col in {1, 2, 5}:
                color = GREEN if value == "ДА" or value == "НЕТ" and col == 5 else INK
                if value == "ДА" and col == 5:
                    color = RED
                elif value == "ДА":
                    color = GREEN
                elif value == "НЕТ" and col != 5:
                    color = RED
            fill = RGBColor(0xFF, 0xF6, 0xDE) if person.rank == "1" else None
            _set_cell(table.cell(index, col), value, size=11, color=color, bold=person.rank == "1", fill=fill)
    _box(slide, Inches(9.15), Inches(1.05), Inches(3.85), Inches(4.8), PAPER)
    lines = [
        "РАСЧЁТ ЭКОНОМИИ",
        "",
        f"НМЦ: {fmt_money(analysis.docs.nmc) if analysis.docs.nmc is not None else 'не установлена'}",
        f"Среднее цен, соответствующих БФ:",
        fmt_money(analysis.avg_bf),
        f"Цена победителя:",
        fmt_money(analysis.winner_price),
        f"Закупочная экономия:",
        fmt_money(analysis.savings_amount),
        fmt_pct(analysis.savings_percent),
        "",
        "Бюджетная экономия не показывается.",
    ]
    _text(slide, Inches(9.35), Inches(1.2), Inches(3.5), Inches(4.5), "\n".join(lines), size=14, color=NAVY)
    winner = analysis.winner or "не определён"
    _text(
        slide,
        Inches(0.35),
        Inches(6.15),
        Inches(8.6),
        Inches(0.9),
        f"Победитель: {winner}. {plain(analysis.savings_note, 280)}",
        size=13,
    )


def _footer_bar(slide, presentation: Presentation, title: str) -> None:
    _box(slide, 0, 0, presentation.slide_width, Inches(0.78), NAVY)
    _text(slide, Inches(0.4), Inches(0.16), Inches(10), Inches(0.48), title, size=22, bold=True, color=WHITE)


def _bid_count(slide, analysis: Analysis) -> None:
    count = len(analysis.participants)
    word = plural(count, "заявка", "заявки", "заявок")
    _text(
        slide,
        Inches(9.3),
        Inches(6.55),
        Inches(3.6),
        Inches(0.4),
        f"Подано {count} {word}",
        size=14,
        bold=True,
        color=NAVY,
        align=PP_ALIGN.RIGHT,
    )


def _set_cell(cell, text, *, fill=None, color=INK, bold=False, size=12) -> None:
    cell.text = plain(text, 700)
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    else:
        cell.fill.background()
    for paragraph in cell.text_frame.paragraphs:
        paragraph.alignment = PP_ALIGN.CENTER if len(plain(text, 700)) < 12 else PP_ALIGN.LEFT
        for run in paragraph.runs:
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.color.rgb = color
            run.font.name = "Calibri"
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Emu(60000)
    cell.margin_right = Emu(60000)
    _shade_border(cell)


def _shade_border(cell) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        line = tc_pr.find(qn(f"a:{edge}"))
        if line is None:
            line = cell._tc.makeelement(qn(f"a:{edge}"))
            tc_pr.append(line)
        line.set("w", "6350")
        solid = line.find(qn("a:solidFill"))
        if solid is None:
            solid = cell._tc.makeelement(qn("a:solidFill"))
            line.append(solid)
        srgb = solid.find(qn("a:srgbClr"))
        if srgb is None:
            srgb = cell._tc.makeelement(qn("a:srgbClr"))
            solid.append(srgb)
        srgb.set("val", "D5DEE8")

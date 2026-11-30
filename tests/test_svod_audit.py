import json
import tempfile
import uuid
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

from app.config import ROOT
from app.operator.harness.runner import _delivery_block
from app.operator.prompts import build_system_prompt
from app.operator.svod_audit import _audit_customers, _audit_lot_summary, _audit_offer_count_claim, _audit_rates, audit_workbook, delivery_nudge
from app.operator.tools import execute_tool
from app.operator.workbook_tools import write_xlsx


def _clean_book(path: Path) -> None:
    write_xlsx(
        str(path),
        [
            {
                "name": "БФ_Общие требования",
                "rows": [
                    ["№", "Блок-фактор", "ООО Альфа", "ООО Бета", "Примечание"],
                    ["1", "Участник не является офшорной компанией", "ДА", "ДА", "форма №1"],
                ],
            },
            {
                "name": "БФ_Квалификационные требования",
                "rows": [
                    ["№", "Блок-фактор", "ООО Альфа", "ООО Бета", "Примечание"],
                    ["1", "Наличие опыта поставки не менее чем по одному договору", "ДА", "НЕТ", "форма №6"],
                    ["2", "Заключение экспертной группы заказчика", "требуется экспертная оценка", "требуется экспертная оценка", "не отклоняет заявку"],
                ],
            },
            {
                "name": "Ранжир",
                "rows": [
                    ["Участник", "Соответствие", "Цена с НДС", "Цена без НДС", "Сумма НДС", "Ранг", "Демпинг"],
                    ["ООО Альфа", "не пройдены: строку оценивает заказчик", 100, 83.33, 16.67, "—", "НЕТ"],
                    ["ООО Бета", "не пройдены: нет формы 6", 90, 75, 15, "—", "НЕТ"],
                ],
            },
            {
                "name": "Свод КП",
                "rows": [
                    ["Участник", "Наименование", "Лот", "Цена с НДС", "Цена без НДС", "Сумма НДС"],
                    ["ООО Альфа", "КП", 1, 100, 83.33, 16.67],
                    ["ООО Бета", "КП", 1, 90, 75, 15],
                ],
            },
            {
                "name": "Сравнение расценок",
                "rows": [
                    ["Позиция", "НМЦ с НДС", "ООО Альфа с НДС", "ООО Бета с НДС", "Среднее", "Минимум", "Максимум", "Демпинг расценки"],
                    ["Папка", 8, 10, 12, "—", "—", "—", "—"],
                    ["Степлер", 4, 5, "—", "—", "—", "—", "—"],
                ],
            },
            {
                "name": "Детализация по заказчикам",
                "rows": [
                    ["Заказчик", "Объём", "НМЦ с НДС", "НМЦ без НДС", "Сумма НДС", "Итоговая цена с НДС", "Итоговая цена без НДС", "Сумма НДС цены", "Экономия"],
                    ["АО Север", 10, 60, 50, 10, 40, 33.33, 6.67, "—"],
                    ["ООО Юг", 5, 40, 33.33, 6.67, 60, 50, 10, "—"],
                    ["Итого", "—", "—", "—", "—", "—", "—", "—", "Победитель не назначен: строку оценивает заказчик"],
                ],
            },
        ],
    )
    book = load_workbook(path)
    book["Сравнение расценок"]["C2"].fill = PatternFill("solid", fgColor="C6EFCE")
    book.save(path)
    book.close()


class SvodAuditTests(unittest.TestCase):
    def test_explicit_customer_limits_require_detail(self):
        with tempfile.TemporaryDirectory() as raw:
            path = Path(raw) / "Закупочная документация.txt"
            path.write_text(
                "5 | Начальная (максимальная) цена закупки | 300 000 руб с НДС\n\n"
                "АО Альфа – 200 000 руб с НДС (166 666,67 руб без НДС)\n"
                "ООО Бета – 100 000 руб с НДС (83 333,33 руб без НДС)\n"
                "6 | Порядок оплаты | По договору\n",
                encoding="utf-8",
            )
            blockers = []
            _audit_customers(blockers, None, raw)
            self.assertEqual([item["rule"] for item in blockers], ["заказчики"])
            self.assertIn("ООО Бета", blockers[0]["what"])

            book = Workbook()
            self.addCleanup(book.close)
            sheet = book.active
            sheet.append(["Заказчик", "НМЦ с НДС", "НМЦ без НДС", "Сумма НДС"])
            sheet.append(["АО Альфа", 200000, 166666.67, 33333.33])
            sheet.append(["ООО Бета", 100000, 83333.33, 16666.67])
            blockers.clear()
            _audit_customers(blockers, sheet, raw)
            self.assertEqual(blockers, [])

    def test_false_single_offer_claim_reports_cell_in_savings(self):
        book = Workbook()
        self.addCleanup(book.close)
        ranking = book.active
        ranking.title = "Ранжир"
        ranking.append(["Участник", "Лот", "Цена с НДС"])
        ranking.append(["Альфа", "Лот 1", 100])
        ranking.append(["Бета", "Лот 1", 200])
        savings = book.create_sheet("Экономия")
        savings["C2"] = "Единственный участник с ценой — Альфа"

        blockers = []
        _audit_offer_count_claim(blockers, ranking, list(ranking.values), savings)
        self.assertEqual([item["sheet"] for item in blockers], ["Экономия"])
        self.assertIn("C2", blockers[0]["what"])

        ranking["B3"] = "Лот 2"
        blockers.clear()
        _audit_offer_count_claim(blockers, ranking, list(ranking.values), savings)
        self.assertEqual(blockers, [])

    def test_rates_require_statistics_among_passed_participants(self):
        book = Workbook()
        sheet = book.active
        sheet.title = "Сравнение расценок"
        for row in [
            ["Позиция", "ООО Альфа с НДС", "ООО Бета с НДС", "Демпинг расценки"],
            ["Товар", 100, 200, "ООО альфа"],
        ]:
            sheet.append(row)
        blockers = []
        _audit_rates(blockers, sheet, ["ООО Альфа", "ООО Бета"], 1, {"ооо альфа", "ооо бета"})
        self.assertTrue(any("Нет отдельных граф статистики расценок" in item["what"] for item in blockers))
        book.close()

    def test_rate_statistics_are_recomputed_from_eligible_participants(self):
        book = Workbook()
        sheet = book.active
        sheet.title = "Сравнение расценок"
        for row in [
            ["Позиция", "ООО Альфа с НДС", "ООО Бета с НДС", "Среднее", "Минимум", "Максимум", "Демпинг расценки"],
            ["Товар", 100, 200, 150, 100, 200, "ооо альфа"],
        ]:
            sheet.append(row)
        sheet["B2"].fill = PatternFill("solid", fgColor="C6EFCE")
        blockers = []
        _audit_rates(blockers, sheet, ["ООО Альфа", "ООО Бета"], 1, {"ооо альфа", "ооо бета"})
        self.assertEqual(blockers, [])

        sheet["D2"] = 200
        blockers = []
        _audit_rates(blockers, sheet, ["ООО Альфа", "ООО Бета"], 1, {"ооо альфа", "ооо бета"})
        self.assertIn("статистика расценок", {item["rule"] for item in blockers})
        book.close()

    def test_audit_requires_svod_kp_sheet(self):
        folder = ROOT / "data" / "proc" / "COM99999999001" / "output"
        dest = folder / f"Свод_без_КП_{uuid.uuid4().hex}.xlsx"
        write_xlsx(
            str(dest),
            [{
                "name": "1. Ранжир",
                "rows": [["Участник", "Цена с НДС", "Цена без НДС", "Сумма НДС", "Ранг", "Демпинг"], ["Альфа", 100, 83.33, 16.67, 1, "НЕТ"]],
            }],
        )
        try:
            audit = audit_workbook(str(dest))
            self.assertIn("свод КП", {item["rule"] for item in audit["blockers"]})
        finally:
            dest.unlink(missing_ok=True)

    def test_audit_detects_a_lot_missing_from_kp_summary(self):
        with tempfile.TemporaryDirectory() as tmp:
            dest = Path(tmp) / "incomplete_lots.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "Свод КП"
            for row in [
                ["Участник", "Наименование", "Лот", "Цена с НДС", "Цена без НДС", "Сумма НДС"],
                ["Альфа", "КП", "Лот 1", 100, 83.33, 16.67],
            ]:
                sheet.append(row)
            book.create_sheet("Лот 1 ранжир")
            book.create_sheet("Лот 2 ранжир")
            book.save(dest)
            book.close()
            with patch("app.operator.svod_audit.assert_readable"):
                audit = audit_workbook(str(dest))
        lot_findings = [item["what"] for item in audit["blockers"] if item["rule"] == "свод КП по лотам"]
        self.assertTrue(any("отсутствуют Лот 2" in finding for finding in lot_findings), lot_findings)

    def test_one_lot_without_official_number_does_not_need_fake_block(self):
        book = Workbook()
        sheet = book.active
        for row in [
            ["Участник", "Наименование", "Лот", "Цена с НДС", "Цена без НДС", "Сумма НДС"],
            ["Альфа", "КП", "", 100, 83.33, 16.67],
            ["Бета", "КП", "", 90, 75, 15],
        ]:
            sheet.append(row)
        blockers = []
        _audit_lot_summary(blockers, sheet)
        book.close()
        self.assertEqual(blockers, [])

    def test_multilot_summary_requires_each_participant_lot(self):
        book = Workbook()
        sheet = book.active
        for row in [
            ["Участник", "Наименование", "Лот", "Цена с НДС", "Цена без НДС", "Сумма НДС"],
            ["", "ЛОТ 1", "", "", "", ""],
            ["Альфа", "КП", 1, 100, 83.33, 16.67],
            ["", "ЛОТ 2", "", "", "", ""],
            ["Бета", "КП", 2, 90, 75, 15],
            ["Гамма", "КП", "", 80, 66.67, 13.33],
        ]:
            sheet.append(row)
        blockers = []
        _audit_lot_summary(blockers, sheet)
        book.close()
        self.assertIn("В своде нескольких лотов есть строка участника без номера лота.", {item["what"] for item in blockers})

    def test_single_lot_does_not_keep_lot_heading_rows(self):
        book = Workbook()
        sheet = book.active
        for row in [
            ["Участник", "Наименование", "Лот", "Цена с НДС", "Цена без НДС", "Сумма НДС"],
            ["", "ЛОТ 1", "", "", "", ""],
            ["Альфа", "КП", 1, 100, 83.33, 16.67],
            ["Бета", "КП", 1, 90, 75, 15],
        ]:
            sheet.append(row)
        blockers = []
        _audit_lot_summary(blockers, sheet)
        book.close()
        self.assertIn("Для единственного лота добавлены отдельные строки-заголовки лота.", {item["what"] for item in blockers})

    def test_clean_book_is_ready(self):
        proc = ROOT / "data" / "proc"
        proc.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=proc) as folder:
            dest = Path(folder) / "output" / "Свод_чисто.xlsx"
            _clean_book(dest)
            audit = audit_workbook(str(dest))
            self.assertTrue(audit["ready"], audit["blockers"])
            self.assertIsNone(delivery_nudge(audit))
            self.assertIsNone(_delivery_block(str(dest), docs=None, bids=None))

    def test_old_scores_and_rate_columns_are_not_ready(self):
        dest = ROOT / "data" / "proc" / "COM00000000024" / "output" / "Свод_старый.xlsx"
        if dest.exists():
            dest.unlink()
        write_xlsx(
            str(dest),
            [
                {
                    "name": "БФ_Общие требования",
                    "rows": [
                        ["№", "Блок-фактор", "ООО Альфа", "ООО Бета"],
                        ["1", "Участник не является офшорной компанией", "оценка не подтверждена", "оценка не подтверждена"],
                    ],
                },
                {
                    "name": "БФ_Квалификационные требования",
                    "rows": [
                        ["№", "Блок-фактор", "ООО Альфа", "ООО Бета"],
                        ["1", "Наличие опыта поставки", "ДА", "НЕТ"],
                    ],
                },
                {
                    "name": "Ранжир",
                    "rows": [
                        ["Участник", "Соответствие", "Цена с НДС", "Цена без НДС", "Сумма НДС", "Ранг", "Демпинг"],
                        ["ООО Альфа", "не оценены", 100, 83, 17, "—", "НЕТ"],
                        ["ООО Бета", "не оценены", 90, 75, 15, "—", "НЕТ"],
                    ],
                },
                {
                    "name": "Сравнение расценок",
                    "rows": [
                        ["Позиция", "ООО Альфа с НДС", "ООО Альфа без НДС", "ООО Бета с НДС"],
                        ["Папка", 10, 8, 12],
                    ],
                },
            ],
        )
        audit = audit_workbook(str(dest))
        rules = {item["rule"] for item in audit["blockers"]}
        self.assertFalse(audit["ready"])
        self.assertIn("оценка", rules)
        self.assertIn("расценки", rules)
        self.assertIsNotNone(delivery_nudge(audit))
        dest.unlink()
        dest.parent.rmdir()
        dest.parent.parent.rmdir()

    def test_write_tool_returns_audit(self):
        dest = ROOT / "data" / "proc" / "COM00000000021" / "output" / "Свод_черновик.xlsx"
        if dest.exists():
            dest.unlink()
        raw = execute_tool(
            "write_xlsx",
            {
                "path": str(dest),
                "sheets": [{"name": "Ранжир", "rows": [["Участник", "Цена с НДС"], ["Альфа", 100]]}],
            },
        )
        payload = json.loads(raw)
        self.assertFalse(payload["audit"]["ready"])
        checked = json.loads(execute_tool("audit_svod", {"path": str(dest)}))
        self.assertFalse(checked["ready"])
        dest.unlink()
        dest.parent.rmdir()
        dest.parent.parent.rmdir()

    def test_pipeline_is_blocked_when_folders_are_given(self):
        raw = execute_tool(
            "start_procedure_analysis",
            {"procedure": "COM00000000020", "docs": "x", "bids": "y"},
            context={"docs": "C:/docs", "bids": "C:/bids"},
        )
        self.assertIn("не вызывай", raw)

    def test_prompt_mentions_audit_before_delivery(self):
        text = build_system_prompt(20)
        self.assertIn("audit_svod", text)
        self.assertIn("ready=true", text)


if __name__ == "__main__":
    unittest.main()

import io
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from agent.storage import InputError
from agent.format_ru import RU_MONEY_FORMAT
from app.operator.harness.history import trim_messages
from app.config import ROOT
import docx

from app.operator.prompts import build_system_prompt
from app.operator.workbook_tools import (
    _group_lot_summary,
    assert_writable_xlsx,
    copy_offer_rates,
    list_bid_forms,
    list_folder,
    patch_sheet_cells,
    read_embedded_xlsx,
    read_offer_rows,
    read_text,
    read_xlsx,
    sheet_sums,
    unpack_zip,
    upsert_sheet,
    write_xlsx,
)


class WorkbookRightsTests(unittest.TestCase):
    def test_patch_appends_named_columns_without_rewriting_rows(self):
        with tempfile.TemporaryDirectory() as temporary, patch("app.operator.workbook_tools.assert_writable_xlsx"):
            path = Path(temporary) / "Свод.xlsx"
            write_xlsx(str(path), [{"name": "Расценки", "rows": [["Позиция", "Цена"], ["Папка", 100]]}])
            result = patch_sheet_cells(str(path), "Расценки", [{"address": "C1", "value": "Среднее"}])
            self.assertEqual(result["updated_addresses"], ["C1"])
            before = path.read_bytes()
            with self.assertRaises(InputError):
                patch_sheet_cells(str(path), "Расценки", [{"address": "E2", "value": 100}])
            self.assertEqual(path.read_bytes(), before)
            book = load_workbook(path)
            self.addCleanup(book.close)
            self.assertEqual(list(book["Расценки"].values), [("Позиция", "Цена", "Среднее"), ("Папка", 100, "—")])

    def test_factor_report_pivots_statuses_and_keeps_each_source(self):
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / "Свод.xlsx"
            with patch("app.operator.workbook_tools.assert_writable_xlsx"):
                write_xlsx(str(path), [{"name": "Квалификационные требования", "rows": [
                    ["Участник", "Требование", "Статус", "Основание"],
                    ["Альфа", "Опыт поставки", "ДА", "Акт 1"],
                    ["Бета", "Опыт поставки", "НЕТ", "В заявке нет акта"],
                ]}])
            book = load_workbook(path)
            try:
                self.assertEqual(list(book.active.values), [
                    ("Требование", "Альфа", "Бета", "Основания по участникам"),
                    ("Опыт поставки", "ДА", "НЕТ", "Альфа: Акт 1\nБета: В заявке нет акта"),
                ])
            finally:
                book.close()

    def test_patch_writes_factor_status_and_source_together(self):
        with tempfile.TemporaryDirectory() as temporary, patch("app.operator.workbook_tools.assert_writable_xlsx"):
            path = Path(temporary) / "Свод.xlsx"
            title = "Блок-факторы"
            write_xlsx(str(path), [{"name": title, "rows": [["Требование", "Альфа"], ["Опыт", "—"]]}])
            patch_sheet_cells(str(path), title, [{"address": "B2", "status": "не подтверждено", "value": "акт.pdf, стр. 2"}])
            patch_sheet_cells(str(path), title, [{"address": "B2", "replace": "стр. 2", "value": "стр. 3"}])
            with self.assertRaises(InputError):
                patch_sheet_cells(str(path), title, [{"address": "B2", "replace": "стр. 2", "value": "стр. 4"}])
            book = load_workbook(path)
            try:
                self.assertEqual(book[title]["B2"].value, "не подтверждено: акт.pdf, стр. 3")
            finally:
                book.close()

    def test_factor_upsert_can_consolidate_participants_without_removing_requirements(self):
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / "Свод.xlsx"
            title = "Блок-факторы общие"
            with patch("app.operator.workbook_tools.assert_writable_xlsx"):
                write_xlsx(str(path), [{"name": title, "rows": [
                    ["Требование", "Участник", "Оценка"],
                    ["Согласие с условиями договора", "Альфа", "ДА"],
                    ["Согласие с условиями договора", "Бета", "НЕТ"],
                ]}])
                upsert_sheet(str(path), {"name": title, "rows": [
                    ["Требование", "Альфа", "Бета"],
                    ["Согласие с условиями договора", "ДА", "НЕТ"],
                ]})
                with self.assertRaisesRegex(InputError, "Замена удалит строки требований"):
                    upsert_sheet(str(path), {"name": title, "rows": [
                        ["Требование", "Альфа", "Бета"], ["Другое требование", "—", "—"],
                    ]})

    def test_rejects_script_and_foreign_folder(self):
        with self.assertRaises(InputError):
            assert_writable_xlsx(ROOT / "app" / "operator" / "tools.py")
        with self.assertRaises(InputError):
            assert_writable_xlsx(Path(r"C:\Windows\Temp\svod.xlsx"))

    def test_writes_sheet_in_procedure_output(self):
        dest = ROOT / "data" / "proc" / "COM00000000018" / "output" / "Свод_тест.xlsx"
        if dest.exists():
            dest.unlink()
        saved = write_xlsx(
            str(dest),
            [{"name": "Ранжир", "rows": [["Участник", "Цена с НДС"], ["Альфа", 120000.0]]}],
        )
        self.assertEqual(saved["sheets"], ["Ранжир"])
        book = load_workbook(dest)
        self.assertEqual(book.active["B2"].value, 120000)
        self.assertEqual(book.active["B2"].number_format, RU_MONEY_FORMAT)
        book.close()
        upsert_sheet(
            str(dest),
            {"name": "Детализация по заказчикам", "rows": [["Заказчик", "НМЦ"], ["Север", 10]]},
        )
        book = load_workbook(dest, data_only=True)
        self.assertIn("Детализация по заказчикам", book.sheetnames)
        book.close()
        dest.unlink()
        dest.parent.rmdir()
        dest.parent.parent.rmdir()


class ReadWindowTests(unittest.TestCase):
    def test_declaration_does_not_count_as_form_one(self):
        with tempfile.TemporaryDirectory() as temporary, patch("app.operator.workbook_tools.assert_readable"):
            root = Path(temporary)
            a, b = root / "Участник 1", root / "Участник 2"
            a.mkdir()
            b.mkdir()
            (a / "Декларация о конфиденциальности.pdf").touch()
            export = a / "Первая часть.docx"
            export.touch()
            application = b / "Заявка на участие.pdf"
            application.touch()
            experience = b / "Форма 8.pdf"
            experience.touch()

            first, second = list_bid_forms(str(root))["participants"]
            self.assertFalse(first["form1"])
            self.assertEqual(first["platform_application_parts"], [str(export)])
            self.assertTrue(second["form1"])
            self.assertEqual(second["unnumbered_applications"], [str(application)])
            filtered = list_bid_forms(str(root), form_number=8)["participants"][1]
            self.assertEqual(filtered["forms"], {"8": [str(experience)]})

    def test_xlsx_tells_the_next_row_and_empty_embedding(self):
        dest = ROOT / "data" / "proc" / "COM00000000019" / "output" / "чтение.xlsx"
        if dest.exists():
            dest.unlink()
        rows = [["Позиция", "Цена"]] + [[f"позиция {index}", index] for index in range(1, 31)]
        write_xlsx(str(dest), [{"name": "КП", "rows": rows}, {"name": "Спецификация", "rows": [["Объём"], [5]]}])
        first = read_xlsx(str(dest), sheet="КП", max_rows=10, max_cols=4)
        self.assertTrue(first["truncated"])
        self.assertGreater(first["next_start_row"], 10)
        self.assertIn("Спецификация", {item["sheet"] for item in first["other_sheets"]})
        second = read_xlsx(str(dest), sheet="КП", start_row=first["next_start_row"], max_rows=80, max_cols=4)
        self.assertFalse(second["truncated"])
        self.assertIn("позиция 30", " ".join(" ".join(row) for row in second["rows"]))
        empty = read_embedded_xlsx(str(dest))
        self.assertIn("видимые листы", empty["note"])
        dest.unlink()
        dest.parent.rmdir()
        dest.parent.parent.rmdir()

    def test_folder_offset_and_text_continuation(self):
        folder = ROOT / "data" / "_readtest19"
        folder.mkdir(parents=True, exist_ok=True)
        for name in ("a.txt", "b.txt", "c.txt"):
            (folder / name).write_text(name, encoding="utf-8")
        page = list_folder(str(folder), limit=2, offset=0)
        self.assertTrue(page["truncated"])
        self.assertEqual(page["next_offset"], 2)
        rest = list_folder(str(folder), limit=2, offset=page["next_offset"])
        self.assertEqual(rest["shown"], 1)
        self.assertFalse(rest["truncated"])
        compact = list_folder(str(folder), limit=2, offset=page["next_offset"], compact=True)
        self.assertTrue(compact["paths_relative"])
        self.assertEqual(compact["files"], [{"path": "c.txt"}])
        note = folder / "long.docx"
        document = docx.Document()
        document.add_paragraph("А" * 2500)
        document.add_paragraph("хвост-документа")
        document.save(note)
        opened = read_text(str(note), start=0, max_chars=800)
        self.assertTrue(opened["truncated"])
        followed = read_text(str(note), start=opened["next_start"], max_chars=5000)
        self.assertIn("хвост-документа", followed["text"])
        found = read_text(str(note), find="ХВОСТ-ДОКУМЕНТА")
        self.assertTrue(found["search_only"])
        self.assertIn("хвост-документа", found["text"])
        self.assertGreater(found["match_start"], opened["next_start"])
        missing = read_text(str(note), start=found["next_match_start"], find="хвост-документа")
        self.assertIsNone(missing["match_start"])
        self.assertTrue(missing["search_only"])
        for child in folder.iterdir():
            child.unlink()
        folder.rmdir()


class TrimHistoryTests(unittest.TestCase):
    def test_does_not_start_from_orphan_tool_result(self):
        messages: list[dict] = [{"role": "system", "content": "s"}, {"role": "user", "content": "u"}]
        for index in range(12):
            messages.append(
                {
                    "role": "assistant",
                    "content": None,
                    "tool_calls": [{"id": f"c{index}", "type": "function", "function": {"name": "list_folder", "arguments": "{}"}}],
                }
            )
            messages.append({"role": "tool", "tool_call_id": f"c{index}", "content": "x"})
        trimmed = trim_messages(messages)
        rest = [item for item in trimmed if item["role"] != "system"]
        self.assertNotEqual(rest[0]["role"], "tool")
        known: set[str] = set()
        for item in rest:
            if item["role"] == "assistant":
                known.update(call["id"] for call in item.get("tool_calls") or [])
            if item["role"] == "tool":
                self.assertIn(item["tool_call_id"], known)


                self.assertIn(item["tool_call_id"], known)


class OfferCopyTests(unittest.TestCase):
    def test_reads_abbreviated_unit_and_gross_columns_without_using_nmc(self):
        book = Workbook()
        book.active.append([
            "Наименование товара", "Тираж, шт.", "НМЦ стоимость за ед. с учетом НДС",
            "Цена за ед., руб, без НДС", "Ставка НДС %", "Цена за ед., руб, с НДС",
            "Итого, с учетом НДС, в руб.",
        ])
        book.active.append(["Набор", 3, 150, 100, 20, 120, 360])
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / "КП.xlsx"
            book.save(path)
            book.close()
            with patch("app.operator.workbook_tools.READ_ROOTS", (path.parent,)):
                page = read_offer_rows(str(path))
                sums = sheet_sums(str(path))
        self.assertEqual(page["rows"][0], ["Набор", 3, 120, 100, "", 360])
        self.assertEqual(sums["sheets"][0]["line_with_vat"]["total"], 360)

    def _offer(self, path: Path) -> None:
        book = Workbook()
        sheet = book.active
        sheet.title = "Лист лица"
        sheet["A8"] = "Наименование товара"
        sheet["B8"] = "Плановая потребность"
        sheet["C8"] = "Стоимость за единицу товара, руб. с НДС"
        sheet["D8"] = "Стоимость за единицу товара, руб., без НДС"
        sheet["E8"] = "Сумма НДС, руб."
        sheet["F8"] = "Стоимость за весь объем товаров, руб., без НДС"
        sheet["G8"] = "Стоимость за весь объем товаров, руб., с НДС"
        sheet["H8"] = "НМЦ за единицу товара, руб., с НДС"
        sheet["A9"] = "Папка"
        sheet["B9"] = 10
        sheet["C9"] = 220.20849999999996
        sheet["D9"] = 183.5070833333333
        sheet["E9"] = 36.70141666666666
        sheet["F9"] = 1835.070833333333
        sheet["G9"] = 2202.084999999999
        sheet["H9"] = 250
        sheet["A10"] = "Итого"
        sheet["G10"] = 999999
        book.save(path)
        book.close()

    def test_sums_and_rates_come_from_cells(self):
        procedure_root = ROOT / "data" / "proc"
        procedure_root.mkdir(parents=True, exist_ok=True)
        temporary_root = tempfile.TemporaryDirectory(dir=procedure_root)
        self.addCleanup(temporary_root.cleanup)
        folder = Path(temporary_root.name) / "output"
        folder.mkdir()
        offer = folder / "кп.xlsx"
        svod = folder / "Свод_тест.xlsx"
        self._offer(offer)
        sums = sheet_sums(str(offer))
        self.assertEqual(sums["sheets"][0]["quantity"][0]["total"], 10)
        self.assertEqual(sums["sheets"][0]["line_with_vat"]["total"], 2202.085)
        self.assertNotEqual(sums["sheets"][0]["line_with_vat"]["total"], 999999)
        page = read_offer_rows(str(offer), max_rows=10)
        self.assertEqual(page["rows"][0][2], 220.2085)
        other = folder / "кп-бета.xlsx"
        beta = Workbook()
        beta_sheet = beta.active
        beta_sheet.title = "Лист лица"
        beta_sheet["A8"] = "Наименование товара"
        beta_sheet["C8"] = "Стоимость за единицу товара, руб. с НДС"
        beta_sheet["H8"] = "НМЦ за единицу товара, руб., с НДС"
        beta_sheet["A9"] = "Папка"
        beta_sheet["C9"] = 100
        beta_sheet["H9"] = 250
        beta.save(other)
        beta.close()
        write_xlsx(str(svod), [{"name": "Ранжир", "rows": [["Участник"], ["Альфа"]]}])
        copied = copy_offer_rates(str(svod), str(offer), "Альфа", passed=["Альфа"])
        copy_offer_rates(str(svod), str(other), "Бета", passed=["Альфа", "Бета"])
        self.assertEqual(copied["rows"], 1)
        book = load_workbook(svod, data_only=True)
        rates = book["Сравнение расценок"]
        headers = [rates.cell(1, col).value for col in range(1, 9)]
        self.assertEqual(rates["A2"].value, "Лист лица | Папка")
        self.assertEqual(headers, ["Позиция", "НМЦ с НДС", "Альфа с НДС", "Бета с НДС", "Среднее", "Минимум", "Максимум", "Демпинг расценки"])
        self.assertEqual(rates["B2"].value, "—")
        self.assertEqual(rates["C2"].value, 220.2085)
        self.assertEqual(rates["D2"].value, 100)
        self.assertAlmostEqual(rates["E2"].value, (220.2085 + 100) / 2)
        for cell in ("C2", "D2", "E2", "F2", "G2"):
            self.assertEqual(rates[cell].number_format, RU_MONEY_FORMAT, cell)
        self.assertEqual(rates["H2"].value, "Бета")
        self.assertTrue(str(rates["D2"].fill.fgColor.rgb).upper().endswith("C6EFCE"))
        self.assertFalse(str(rates["C2"].fill.fgColor.rgb or "").upper().endswith("C6EFCE"))
        self.assertNotIn("без НДС", " ".join(str(item) for item in headers))
        book.close()

    def test_copy_rates_preserves_existing_prices_and_vat_columns(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            offer, svod = folder / "offer.xlsx", folder / "svod.xlsx"
            self._offer(offer)
            book = Workbook()
            sheet = book.active
            sheet.title = "Сравнение расценок"
            sheet.append(["Позиция", "НМЦ с НДС", "Старый с НДС", "Старый без НДС", "Старый сумма НДС", "Демпинг расценки"])
            sheet.append(["Лист лица | Папка", 333, 120, 100, 20, "—"])
            book.save(svod)
            book.close()
            with patch("app.operator.workbook_tools.assert_readable"), patch("app.operator.workbook_tools.assert_writable_xlsx"):
                copy_offer_rates(str(svod), str(offer), "Альфа", passed=["Альфа", "Старый"])
            book = load_workbook(svod, data_only=True)
            sheet = book["Сравнение расценок"]
            values = {sheet.cell(1, col).value: sheet.cell(2, col).value for col in range(1, sheet.max_column + 1)}
            book.close()
            self.assertEqual(values["НМЦ с НДС"], 333)
            self.assertEqual(values["Старый с НДС"], 120)
            self.assertEqual(values["Старый без НДС"], 100)
            self.assertEqual(values["Старый сумма НДС"], 20)
            self.assertEqual(values["Альфа с НДС"], 220.2085)

    def test_unpack_skips_parent_path(self):
        folder = ROOT / "data" / "proc" / "COM00000000023" / "output"
        folder.mkdir(parents=True, exist_ok=True)
        archive_path = folder / "формы.zip"
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w") as archive:
            archive.writestr("форма.txt", "заявка")
            archive.writestr("../вне.txt", "секрет")
        archive_path.write_bytes(buffer.getvalue())
        saved = unpack_zip(str(archive_path))
        self.assertEqual(saved["shown"], 1)
        self.assertTrue(saved["truncated"])
        self.assertEqual(saved["skipped_entries"], 1)
        self.assertTrue(saved["files"][0].endswith("форма.txt"))
        self.assertFalse((folder / "вне.txt").exists())
        unpacked = folder / "формы_unpacked"
        for child in unpacked.iterdir():
            child.unlink()
        unpacked.rmdir()
        archive_path.unlink()
        folder.rmdir()
        folder.parent.rmdir()

    def test_prompt_tells_to_copy_prices(self):
        text = build_system_prompt(22)
        self.assertIn("sheet_sums", text)
        self.assertIn("copy_offer_rates", text)
        self.assertIn("БФ_Общие требования", text)
        self.assertIn("75%", text)
        self.assertIn("ready=true", text)

    def test_lot_summary_keeps_a_single_lot_flat(self):
        rows = [
            ["Участник", "Наименование", "Лот", "Цена с НДС"],
            ["Альфа", "КП", 1, 100],
            ["Бета", "КП", 1, 90],
        ]
        self.assertEqual(_group_lot_summary("Свод КП", rows), rows)

    def test_lot_summary_groups_multiple_lots_with_separator_rows(self):
        rows = [
            ["Участник", "Наименование", "Лот", "Цена с НДС"],
            ["Альфа", "КП", 1, 100],
            ["Бета", "КП", 2, 90],
        ]
        self.assertEqual(
            _group_lot_summary("Свод КП", rows),
            [
                rows[0],
                ["", "ЛОТ 1", "", ""],
                rows[1],
                ["", "", "", ""],
                ["", "ЛОТ 2", "", ""],
                rows[2],
            ],
        )


if __name__ == "__main__":
    unittest.main()

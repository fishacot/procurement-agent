import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from agent.format_ru import RU_MONEY_FORMAT
from app.operator.harness.runner import SiteAgentHarness
from app.operator.llm import LlmError
from app.operator.quality_review import RUBRIC, _bounded_tool_result, _fingerprint, _has_complete_folder_inventory, _inspect_money_formats, _reviewer_messages, _run_reviewer, _validate_checks, build_review, save_review
from app.operator.svod_audit import _audit_exact_scores, _audit_form1, _audit_lot_summary, _audit_money_formats, _qualification_requirements, audit_workbook
from app.operator.workbook_tools import _write_sheet
from app.web import create_app


class WorkbookQualityTests(unittest.TestCase):
    def test_platform_consent_checks_the_required_form_separately(self):
        summary = Workbook()
        self.addCleanup(summary.close)
        sheet = summary.active
        name = "ООО Пример"
        sheet.append(["Требование", name])
        sheet.append(["Согласие на поставку товаров", "Подтверждено: согласие указано в первой части заявки"])
        bidder = {name: {"form1": False, "platform_application_parts": ["Первая часть.docx"], "folder_path": "Заявки"}}
        blockers = []
        _audit_form1(blockers, sheet, list(sheet.values), [name], bidder)
        self.assertIn("подтверждена ли форма №1", blockers[0]["what"])
        sheet["B2"] = "Не подтверждено: согласие указано в первой части заявки; форма №1 требует проверки"
        blockers.clear()
        _audit_form1(blockers, sheet, list(sheet.values), [name], bidder)
        self.assertEqual(blockers, [])

    def test_qualification_checks_every_row_against_its_documented_forms(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Workbook()
            sheet = source.active
            sheet.title = "Квалификационные требования"
            sheet.append(["Блок-фактор", "Подтверждающие документы"])
            requirement = "Необходим подтверждённый опыт выполнения работ"
            sheet.append([requirement, "Справка об опыте работ (Форма 8)"])
            source.save(Path(directory) / "Требования.xlsx")
            source.close()

            requirements, forms = _qualification_requirements(directory)
            self.assertEqual(requirements, [requirement])
            summary = Workbook()
            sheet = summary.active
            sheet.append(["Требование", "ООО Пример"])
            sheet.append(["Техническое соответствие предложения", "Отсутствует оценка"])
            sheet.append([requirement, "Не подтверждено: без формы №1 нельзя оценить опыт"])
            blockers = []
            _audit_exact_scores(blockers, sheet, list(sheet.values), ["ООО Пример"], forms_by_requirement=forms)
            summary.close()

            self.assertEqual([blocker["cells"] for blocker in blockers], [["B2"], ["B3"]])
            self.assertIn("(8)", blockers[1]["what"])

    def test_lot_blocks_keep_title_and_all_participants(self):
        book = Workbook()
        _write_sheet(book, {"name": "Свод КП", "rows": [
            ["Свод коммерческих предложений"],
            ["Участник", "Наименование", "Лот", "Цена с НДС", "Цена без НДС", "Сумма НДС"],
            ["", "Бета", "Лот 2", 234.5, 195.42, 39.08],
            ["", "Альфа", "Лот 1", 1234.5, 1028.75, 205.75],
            ["", "Бета", "Лот 1", 1500, 1250, 250],
        ]}, replace_active=True)
        sheet = book.active
        self.assertEqual(sheet["A1"].value, "Свод коммерческих предложений")
        self.assertEqual(sheet["B3"].value, "ЛОТ 1")
        self.assertEqual([sheet["B4"].value, sheet["B5"].value], ["Альфа", "Бета"])
        self.assertIn(sheet["B6"].value, (None, ""))
        self.assertEqual(sheet["B7"].value, "ЛОТ 2")
        self.assertEqual(sheet["B8"].value, "Бета")
        self.assertEqual(sheet["D4"].number_format, RU_MONEY_FORMAT)
        blockers = []
        _audit_lot_summary(blockers, sheet)
        self.assertEqual(blockers, [])
        book.close()

    def test_audit_does_not_ignore_lot_table_without_name_column(self):
        book = Workbook()
        sheet = book.active
        sheet.title = "Свод КП"
        sheet.append(["Участник", "Лот", "Цена с НДС"])
        sheet.append(["Альфа", "Лот 1", 100])
        blockers = []
        _audit_lot_summary(blockers, sheet)
        self.assertTrue(any(item["rule"] == "свод КП по лотам" for item in blockers))
        book.close()

    def test_money_formulas_and_price_statistics_are_formatted_but_percent_is_not(self):
        book = Workbook()
        _write_sheet(book, {"name": "Сравнение расценок", "rows": [
            ["Позиция", "Альфа с НДС", "Бета без НДС", "Среднее", "Минимум", "Максимум", "Ставка НДС %", "ИНН"],
            ["Товар", "1 234,50 ₽", 2000, "=B2+C2", 1234.5, 2000, 20, "0123456789"],
        ]}, replace_active=True)
        sheet = book.active
        self.assertEqual(sheet["B2"].value, 1234.5)
        for column in "BCDEF":
            self.assertEqual(sheet[f"{column}2"].number_format, RU_MONEY_FORMAT)
        self.assertNotEqual(sheet["G2"].number_format, RU_MONEY_FORMAT)
        self.assertNotEqual(sheet["H2"].number_format, RU_MONEY_FORMAT)
        sheet["D2"].number_format = "General"
        blockers = []
        _audit_money_formats(blockers, book)
        self.assertTrue(any("D2" in item["what"] for item in blockers), blockers)
        book.close()

    def test_combined_factor_sheet_keeps_unconfirmed_status_as_problem(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "book.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "Ранжир"
            sheet.append(["Участник", "Соответствие", "Цена с НДС", "Цена без НДС", "Сумма НДС", "Ранг", "Демпинг"])
            sheet.append(["Альфа", "не оценены", 100, 83.33, 16.67, "—", "—"])
            factors = book.create_sheet("Блок-факторы")
            factors.append(["№", "Требование", "Альфа"])
            factors.append(["1", "Требование", "оценка не подтверждена"])
            book.save(path)
            book.close()
            with patch("app.operator.svod_audit.assert_readable"):
                audit = audit_workbook(str(path))
            rules = {item["rule"] for item in audit["blockers"]}
            self.assertIn("оценка", rules)
            self.assertNotIn("блок-факторы", rules)
            self.assertNotIn("расценки", rules)

    def test_format_inspector_reports_numeric_cells_and_formulas(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "book.xlsx"
            book = Workbook()
            _write_sheet(book, {"name": "Ранжир", "rows": [["Участник", "Цена с НДС"], ["Альфа", 100], ["Бета", "=B2"]]}, replace_active=True)
            book.active["B3"].number_format = "General"
            book.save(path)
            book.close()
            inspected = _inspect_money_formats(path)
            self.assertEqual(inspected["sheets"][0]["money_cells_detected"], 2)
            self.assertEqual(inspected["sheets"][0]["incorrect_examples"][0]["cell"], "B3")


class IndependentReviewTests(unittest.TestCase):
    def test_reviewer_distinguishes_confirmed_missing_bidder_data_from_incomplete_search(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            messages = _reviewer_messages(root / "Свод.xlsx", root / "docs", root / "bids", {"ready": True, "blockers": []})
        system = messages[0]["content"]
        self.assertIn("Ставь issue, когда свод упустил или исказил установленный факт", system)
        self.assertIn("требует официального решения текущей процедуры", system)
        self.assertIn("архив не просмотрен", system)
        self.assertIn("PDF извлечён не полностью", system)
        self.assertIn("OCR охватил только часть скана", system)
        self.assertIn("сбой доступа не доказывает отсутствие документа", system)
        self.assertIn("перечисли docs и bids постранично до truncated=false", system)

    def test_absence_claim_requires_complete_bid_inventory(self):
        first_page = json.dumps({"offset": 0, "shown": 2, "truncated": True, "next_offset": 2, "files": [{"name": "offer.xlsx"}, {"name": "form.xlsx"}]})
        last_page = json.dumps({"offset": 2, "shown": 1, "truncated": False, "next_offset": None, "files": [{"name": "letter.pdf"}]})
        self.assertFalse(_has_complete_folder_inventory([first_page]))
        self.assertTrue(_has_complete_folder_inventory([first_page, last_page]))
        skipped_range = json.dumps({"offset": 0, "shown": 2, "truncated": True, "next_offset": 8, "files": [{"name": "offer.xlsx"}, {"name": "form.xlsx"}]})
        page_after_gap = json.dumps({"offset": 8, "shown": 1, "truncated": False, "next_offset": None, "files": [{"name": "letter.pdf"}]})
        self.assertFalse(_has_complete_folder_inventory([skipped_range, page_after_gap]))
        missing_files = json.dumps({"offset": 0, "shown": 0, "truncated": False, "next_offset": None})
        self.assertFalse(_has_complete_folder_inventory([missing_files]))
        display_cut = json.dumps({"offset": 2, "shown": 1, "truncated": False, "next_offset": None, "files": [{"name": "letter.pdf"}], "display_truncated": True})
        self.assertFalse(_has_complete_folder_inventory([first_page, display_cut]))

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            docs, bids = root / "docs", root / "bids"
            docs.mkdir()
            bids.mkdir()
            doc, book = docs / "requirement.txt", root / "result.xlsx"
            doc.write_text("Участник обязан представить сертификат.", encoding="utf-8")
            book.write_text("result", encoding="utf-8")
            receipts = {
                doc: [json.dumps({"text": "Участник обязан представить сертификат."}, ensure_ascii=False)],
                bids: [first_page],
                book: [json.dumps({"rows": [["Участник", "Сертификат", "не подтверждено"]]}, ensure_ascii=False)],
            }
            finding = {
                "qualification": {
                    "status": "issue",
                    "absence_claim": True,
                    "note": "Участник не представил обязательный документ.",
                    "evidence": [
                        {"path": str(doc), "location": "п. 3", "finding": "Требование о сертификате", "quote": "представить сертификат"},
                        {"path": str(bids), "location": "list_folder offset=0", "finding": "Первая страница заявок", "quote": "offer.xlsx"},
                        {"path": str(book), "location": "лист Ранжир", "finding": "Поле оставлено неподтверждённым", "quote": "не подтверждено"},
                    ],
                }
            }
            result = _validate_checks(finding, receipts, docs, bids, book)
            self.assertEqual(result[3]["status"], "unverified")
            finding["qualification"].pop("absence_claim")
            result = _validate_checks(finding, receipts, docs, bids, book)
            self.assertEqual(result[3]["status"], "unverified")
            receipts[bids] = [first_page, last_page]
            result = _validate_checks(finding, receipts, docs, bids, book)
            self.assertEqual(result[3]["status"], "issue")

    def test_source_inventory_folder_receipts_can_verify_source_coverage(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            docs, bids = root / "docs", root / "bids"
            docs.mkdir()
            bids.mkdir()
            (docs / "spec.pdf").write_text("doc", encoding="utf-8")
            (bids / "offer.xlsx").write_text("bid", encoding="utf-8")
            workbook = root / "Свод.xlsx"
            workbook.write_text("book", encoding="utf-8")
            receipts = {
                docs: [json.dumps({"path": str(docs), "offset": 0, "shown": 1, "truncated": False, "next_offset": None, "files": [{"name": "spec.pdf"}]}, ensure_ascii=False)],
                bids: [json.dumps({"path": str(bids), "offset": 0, "shown": 1, "truncated": False, "next_offset": None, "files": [{"name": "offer.xlsx"}]}, ensure_ascii=False)],
                workbook: [json.dumps({"sheet": "Ранжир", "rows": [["Участник"]]}, ensure_ascii=False)],
            }
            fingerprints = {path: _fingerprint(path) for path in receipts}
            self.assertTrue(all(fingerprints.values()))
            raw = {
                "sources": {
                    "status": "verified",
                    "note": "Папки перечислены, книга сверена.",
                    "evidence": [
                        {"path": str(docs), "location": "list_folder offset=0", "finding": "Документация перечислена", "quote": "spec.pdf"},
                        {"path": str(bids), "location": "list_folder offset=0", "finding": "Заявки перечислены", "quote": "offer.xlsx"},
                        {"path": str(workbook), "location": "лист Ранжир", "finding": "Лист прочитан", "quote": "Ранжир"},
                    ],
                }
            }
            checked = _validate_checks(raw, receipts, docs, bids, workbook)
            self.assertEqual(checked[0]["id"], "sources")
            self.assertEqual(checked[0]["status"], "verified")
            self.assertEqual(len(checked[0]["evidence"]), 3)

    def test_sources_cannot_be_verified_without_complete_docs_and_bids_inventories(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            docs, bids = root / "docs", root / "bids"
            docs.mkdir()
            bids.mkdir()
            doc, bid, workbook = docs / "spec.pdf", bids / "offer.pdf", root / "Свод.xlsx"
            for path in (doc, bid, workbook):
                path.write_text("источник", encoding="utf-8")
            raw = {"sources": {
                "status": "verified",
                "note": "Папки и книга проверены.",
                "evidence": [
                    {"path": str(doc), "location": "документ", "finding": "документация", "quote": "источник"},
                    {"path": str(bid), "location": "файл заявки", "finding": "заявка", "quote": "источник"},
                    {"path": str(workbook), "location": "лист", "finding": "свод", "quote": "источник"},
                ],
            }}
            receipts = {
                doc: [json.dumps({"text": "источник"}, ensure_ascii=False)],
                bid: [json.dumps({"text": "источник"}, ensure_ascii=False)],
                workbook: [json.dumps({"rows": [["источник"]]}, ensure_ascii=False)],
            }
            checked = _validate_checks(raw, receipts, docs, bids, workbook)
            self.assertEqual(checked[0]["status"], "unverified")
            self.assertIn("полного постраничного перечня", checked[0]["note"])

    def test_source_inventory_directory_outside_current_sources_is_rejected(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            docs, bids, other = root / "docs", root / "bids", root / "other"
            docs.mkdir()
            bids.mkdir()
            other.mkdir()
            workbook = root / "Свод.xlsx"
            workbook.write_text("book", encoding="utf-8")
            receipts = {
                other: [json.dumps({"files": [{"name": "foreign.pdf"}]}, ensure_ascii=False)],
                bids: [json.dumps({"files": [{"name": "offer.xlsx"}]}, ensure_ascii=False)],
                workbook: [json.dumps({"sheet": "Ранжир"}, ensure_ascii=False)],
            }
            raw = {
                "sources": {
                    "status": "verified",
                    "note": "Всё проверено.",
                    "evidence": [
                        {"path": str(other), "location": "list_folder", "finding": "чужой источник", "quote": "foreign.pdf"},
                        {"path": str(bids), "location": "list_folder", "finding": "заявка", "quote": "offer.xlsx"},
                        {"path": str(workbook), "location": "лист Ранжир", "finding": "свод", "quote": "Ранжир"},
                    ],
                }
            }
            checked = _validate_checks(raw, receipts, docs, bids, workbook)
            self.assertEqual(checked[0]["status"], "unverified")

    def test_reviewer_collects_stable_directory_inventory_receipts(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            docs, bids = root / "docs", root / "bids"
            docs.mkdir()
            bids.mkdir()
            (docs / "spec.pdf").write_text("doc", encoding="utf-8")
            (bids / "offer.xlsx").write_text("bid", encoding="utf-8")
            workbook = root / "Свод.xlsx"
            workbook.write_text("book", encoding="utf-8")

            def tool_call(name, path, call_id):
                return {
                    "id": call_id,
                    "type": "function",
                    "function": {"name": name, "arguments": json.dumps({"path": str(path)})},
                }

            response_with_calls = {
                "choices": [{
                    "message": {
                        "role": "assistant",
                        "content": None,
                        "tool_calls": [
                            tool_call("list_folder", docs, "docs"),
                            tool_call("list_folder", bids, "bids"),
                            tool_call("read_xlsx", workbook, "book"),
                        ],
                    }
                }]
            }
            final_checks = {"checks": [{
                "id": "sources",
                "status": "verified",
                "note": "Полнота источников подтверждена списками и сводом.",
                "evidence": [
                    {"path": str(docs), "location": "list_folder offset=0", "finding": "Документация перечислена", "quote": "spec.pdf"},
                    {"path": str(bids), "location": "list_folder offset=0", "finding": "Заявки перечислены", "quote": "offer.xlsx"},
                    {"path": str(workbook), "location": "лист Ранжир", "finding": "Лист свода прочитан", "quote": "Ранжир"},
                ],
            }]}
            final_response = {"choices": [{"message": {"role": "assistant", "content": json.dumps(final_checks, ensure_ascii=False)}}]}
            tool_results = {
                ("list_folder", str(docs)): {"path": str(docs), "offset": 0, "shown": 1, "truncated": False, "next_offset": None, "files": [{"name": "spec.pdf"}]},
                ("list_folder", str(bids)): {"path": str(bids), "offset": 0, "shown": 1, "truncated": False, "next_offset": None, "files": [{"name": "offer.xlsx"}]},
                ("read_xlsx", str(workbook)): {"path": str(workbook), "sheet": "Ранжир", "rows": [["Ранжир"]]},
            }

            def execute(name, args, context=None):
                return json.dumps(tool_results[(name, args["path"])], ensure_ascii=False)

            with patch("app.operator.quality_review.chat_completion", side_effect=[response_with_calls, final_response, final_response, final_response]), \
                 patch("app.operator.quality_review.execute_tool", side_effect=execute):
                checks, _model, error, _usage, calls = _run_reviewer(
                    workbook, docs, bids, {"ready": True, "blockers": []}
                )

            self.assertIsNone(error)
            self.assertEqual(calls, 4)
            self.assertEqual(checks[0]["id"], "sources")
            self.assertEqual(checks[0]["status"], "verified", checks[0])
            self.assertEqual(len(checks[0]["evidence"]), 3, checks[0])

    def test_submitted_review_evidence_survives_provider_failure(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            docs, bids = root / "docs", root / "bids"
            docs.mkdir()
            bids.mkdir()
            workbook = root / "Свод.xlsx"
            book = Workbook()
            book.active.title = "Цены"
            book.active.append(["Цена с НДС"])
            book.active.append([10])
            book.active["A2"].number_format = RU_MONEY_FORMAT
            book.save(workbook)
            book.close()

            def response(name, args):
                return {"choices": [{"message": {"role": "assistant", "tool_calls": [{
                    "id": name, "type": "function", "function": {"name": name, "arguments": json.dumps(args)},
                }]}}]}

            inspect = response("inspect_money_formats", {"path": str(workbook)})
            submit = response("submit_review_checks", {"checks": [{
                "id": "money_format", "status": "verified", "note": "Проверена единственная денежная ячейка.",
                "evidence": [{"path": str(workbook), "location": "Цены!A2", "finding": "Денежный формат", "quote": "money_format"}],
            }]})
            state = {}
            with patch("app.operator.quality_review.chat_completion", side_effect=[inspect, submit, LlmError("quota")]):
                checks, _model, error, _usage, calls = _run_reviewer(workbook, docs, bids, {"ready": True}, state)

            self.assertEqual(calls, 2)
            self.assertIn("quota", error)
            self.assertIn("money_format", state["submitted"])
            self.assertEqual(next(check["status"] for check in checks if check["id"] == "money_format"), "verified")

    def test_reviewer_collects_archive_and_bid_form_read_receipts(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            docs, bids = root / "docs", root / "bids"
            docs.mkdir()
            bids.mkdir()
            archive = docs / "docs.zip"
            archive.write_bytes(b"archive")
            (bids / "offer.pdf").write_text("offer", encoding="utf-8")
            workbook = root / "Свод.xlsx"
            workbook.write_bytes(b"book")

            def call(name, args, call_id):
                return {"id": call_id, "type": "function", "function": {"name": name, "arguments": json.dumps(args)}}

            tool_response = {"choices": [{"message": {"role": "assistant", "content": None, "tool_calls": [
                call("inspect_archive", {"zip_path": str(archive)}, "archive"),
                call("list_bid_forms", {"path": str(bids)}, "forms"),
                call("read_xlsx", {"path": str(workbook)}, "book"),
            ]}}]}
            final = {"checks": [{"id": "general_factors", "status": "verified", "note": "Сверено по трём источникам.", "evidence": [
                {"path": str(archive), "location": "архив", "finding": "Состав документации проверен", "quote": "spec.pdf"},
                {"path": str(bids), "location": "формы", "finding": "Наличие формы проверено", "quote": "form1"},
                {"path": str(workbook), "location": "лист Общие требования", "finding": "Свод проверен", "quote": "Свод"},
            ]}]}
            final_response = {"choices": [{"message": {"role": "assistant", "content": json.dumps(final, ensure_ascii=False)}}]}
            outputs = {
                ("inspect_archive", str(archive)): {"zip_path": str(archive), "archive_kind": "docs", "files_total": 1, "files": [{"path": "spec.pdf", "size": 10}]},
                ("list_bid_forms", str(bids)): {"path": str(bids), "participants": [{"folder": "Участник1", "form1": True, "forms": {"1": ["Форма 1.pdf"]}}]},
                ("read_xlsx", str(workbook)): {"path": str(workbook), "sheet": "Общие требования", "rows": [["Свод"]]},
            }

            def execute(name, args, context=None):
                key = (name, args.get("zip_path") or args.get("path"))
                return json.dumps(outputs[key], ensure_ascii=False)

            with patch("app.operator.quality_review.chat_completion", side_effect=[tool_response, final_response, final_response, final_response]), \
                 patch("app.operator.quality_review.execute_tool", side_effect=execute):
                checks, _model, error, _usage, _calls = _run_reviewer(workbook, docs, bids, {"ready": True, "blockers": []})

            self.assertIsNone(error)
            self.assertEqual(checks[1]["id"], "general_factors")
            self.assertEqual(checks[1]["status"], "verified", checks[1])
            self.assertEqual(len(checks[1]["evidence"]), 3, checks[1])

    def test_unverified_review_blocks_delivery_even_when_agent_says_ready(self):
        procedure = "COM12345678901"
        output = str(Path(__file__).resolve().parents[1] / "data" / "proc" / procedure / "output" / f"Свод_{procedure}.xlsx")
        final = str(Path.home() / "Desktop" / f"Свод_{procedure}.xlsx")

        def call(name, args, number):
            return {"choices": [{"message": {"role": "assistant", "content": None, "tool_calls": [{"id": str(number), "type": "function", "function": {"name": name, "arguments": json.dumps(args)}}]}}]}

        no_calls = {"choices": [{"message": {"role": "assistant", "content": "Свод полностью готов."}}]}
        responses = [
            call("write_xlsx", {"path": output}, 1),
            call("copy_xlsx", {"path": final, "source": output}, 2),
            call("complete_svod_review", {"path": final}, 3),
            no_calls,
            no_calls,
        ]

        def fake_tool(name, args, context=None):
            if name == "write_xlsx":
                return json.dumps({"path": output})
            if name == "copy_xlsx":
                return json.dumps({"path": final, "copied_from": output, "bytes": 100})
            return json.dumps({"path": final, "ready": True, "audit_ready": True})

        quality = {"ready": False, "counts": {"unverified": 1}, "checks": [{"title": "Источники", "status": "unverified", "note": "Заявка не проверена"}]}
        with patch("app.operator.harness.runner.chat_completion", side_effect=responses), \
             patch("app.operator.harness.runner.execute_tool", side_effect=fake_tool), \
             patch("app.operator.harness.runner._fingerprint", return_value="unchanged-fingerprint"), \
             patch("app.operator.harness.runner._delivery_block", return_value=None), \
             patch("app.operator.harness.runner.build_review", return_value=quality) as build, \
             patch("app.operator.harness.runner.save_review", return_value={"url": "/review", "html": "review.html"}):
            agent = SiteAgentHarness([], {"procedure": procedure, "docs": str(Path(__file__).parent), "bids": str(Path(__file__).parent / "fixtures")}, 38)
            result = agent.run_turn("Разобрать")
        self.assertIn("требует доработки", result.reply)
        self.assertNotIn("полностью готов", result.reply)
        self.assertFalse(result.review["ready"])
        self.assertEqual(build.call_count, 1)
        self.assertEqual(result.llm_calls, 3)

    def test_large_tool_output_remains_json_and_reports_unread_rows(self):
        result = {"sheet": "КП", "rows": [["позиция " + str(i) + "x" * 200] for i in range(1, 90)], "row_numbers": list(range(1, 90)), "truncated": False}
        bounded = json.loads(_bounded_tool_result(result, limit=1200))
        self.assertTrue(bounded["truncated"])
        self.assertTrue(bounded["display_truncated"])
        self.assertEqual(bounded["next_start_row"], len(bounded["rows"]) + 1)
        self.assertEqual(len(bounded["rows"]), len(bounded["row_numbers"]))

    def test_claims_need_real_read_receipts_and_all_required_source_types(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            docs, bids = root / "docs", root / "bids"
            docs.mkdir()
            bids.mkdir()
            doc, bid, book = docs / "rules.txt", bids / "offer.txt", root / "result.xlsx"
            for file in (doc, bid, book):
                file.write_text("fixture", encoding="utf-8")
            raw = {"prices_vat_rebids": {"status": "verified", "note": "Цены сверены", "evidence": [
                {"path": str(doc), "location": "строка 1", "finding": "требование", "quote": "документация"},
                {"path": str(bid), "location": "строка 1", "finding": "цена", "quote": "цена 100"},
                {"path": str(book), "location": "Лист!A1", "finding": "цена", "quote": "цена 100"},
            ]}}
            receipts = {doc: ["документация"], bid: ["цена 100"], book: ["цена 100"]}
            check = next(c for c in _validate_checks(raw, receipts, docs, bids, book) if c["id"] == "prices_vat_rebids")
            self.assertEqual(check["status"], "verified")
            receipts[bid] = ["другая сумма"]
            check = next(c for c in _validate_checks(raw, receipts, docs, bids, book) if c["id"] == "prices_vat_rebids")
            self.assertEqual(check["status"], "unverified")

    def test_missing_independent_review_never_gives_full_score(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            doc, bids, book = root / "docs", root / "bids", root / "book.xlsx"
            doc.mkdir()
            bids.mkdir()
            book.write_bytes(b"fixture")
            with patch("app.operator.quality_review.audit_workbook", return_value={"ready": True, "blockers": []}):
                review = build_review(procedure="COM12345678901", workbook=str(book), docs=str(doc), bids=str(bids), use_llm=False)
            self.assertFalse(review["ready"])
            self.assertEqual(review["counts"]["unverified"], len(RUBRIC))
            self.assertEqual(review["counts"]["verified"], 0)

    def test_financial_format_cannot_be_verified_from_values_only(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            docs, bids = root / "docs", root / "bids"
            docs.mkdir()
            bids.mkdir()
            book = root / "book.xlsx"
            book.write_text("fixture", encoding="utf-8")
            raw = {"money_format": {"status": "verified", "note": "Формат проверен", "evidence": [
                {"path": str(book), "location": "Ранжир!B2", "finding": "стоимость", "quote": "цена 100"}
            ]}}
            checks = _validate_checks(raw, {book: ["цена 100"]}, docs, bids, book)
            check = next(c for c in checks if c["id"] == "money_format")
            self.assertEqual(check["status"], "unverified")

    def test_review_cannot_confirm_format_when_inspection_finds_wrong_cells(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            docs, bids, book = root / "docs", root / "bids", root / "book.xlsx"
            docs.mkdir()
            bids.mkdir()
            workbook = Workbook()
            workbook.active.append(["Цена с НДС"])
            workbook.active.append([100])
            workbook.save(book)
            workbook.close()
            receipts = {book: [json.dumps(_inspect_money_formats(book), ensure_ascii=False)]}
            item = {"status": "verified", "note": "Формат проверен", "evidence": [
                {"path": str(book), "location": "Sheet!A2", "finding": "Денежная ячейка", "quote": "General"}
            ]}
            for status in ("verified", "not_applicable", "issue"):
                with self.subTest(status=status):
                    item["status"] = status
                    checks = _validate_checks({"money_format": item}, receipts, docs, bids, book)
                    check = next(c for c in checks if c["id"] == "money_format")
                    self.assertEqual(check["status"], "issue" if status == "issue" else "unverified")

    def test_issue_and_not_applicable_need_relevant_source_evidence(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            docs, bids = root / "docs", root / "bids"
            docs.mkdir()
            bids.mkdir()
            doc, book = docs / "rules.txt", root / "book.xlsx"
            doc.write_text("поставка канцелярии", encoding="utf-8")
            book.write_text("победитель не назначен", encoding="utf-8")
            raw = {
                "ranking_winner": {"status": "issue", "note": "Победитель не назначен", "evidence": [
                    {"path": str(book), "location": "Ранжир!A2", "finding": "нет победителя", "quote": "победитель не назначен"}]},
                "lots": {"status": "not_applicable", "note": "Лоты отсутствуют", "evidence": [
                    {"path": str(doc), "location": "строка 1", "finding": "предмет", "quote": "поставка канцелярии"}]},
            }
            checks = {x["id"]: x for x in _validate_checks(raw, {doc: ["поставка канцелярии"], book: ["победитель не назначен"]}, docs, bids, book)}
            self.assertEqual(checks["ranking_winner"]["status"], "unverified")
            self.assertEqual(checks["lots"]["status"], "unverified")

    def test_html_report_escapes_model_output_and_is_available_from_site(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            with patch("app.operator.quality_review.REVIEW_DIR", root / "data" / "reviews"), patch("app.web.DATA_ROOT", root / "data"), patch("app.web.ROOT", root):
                review = build_review(procedure="<script>alert(1)</script>", workbook=None, docs=None, bids=None, use_llm=False)
                saved = save_review(review)
                app = create_app()
                with app.test_client() as client:
                    response = client.get(saved["url"])
                    self.assertEqual(response.status_code, 404)
                    page = client.get("/agent")
                    import re
                    from app.operator.service import get_session
                    session_id = re.search(rb'window\.AGENT_SESSION = "([0-9a-f]{32})"', page.data).group(1).decode()
                    owner_id = get_session(session_id).owner_id
                    app.extensions["review_owners"][review["id"]] = owner_id
                    response = client.get(saved["url"])
                    text = response.get_data(as_text=True)
                    response.close()
                self.assertEqual(response.status_code, 200)
                self.assertNotIn("<script>alert(1)</script>", text)
                self.assertIn("&lt;script&gt;", text)

    def test_agent_error_still_returns_an_incomplete_review(self):
        result_review = {"ready": False, "counts": {"unverified": 13}, "checks": []}
        with patch("app.operator.harness.runner.chat_completion", side_effect=LlmError("ошибка модели")), \
             patch("app.operator.harness.runner.build_review", return_value=result_review) as build, \
             patch("app.operator.harness.runner.save_review", return_value={"url": "/review", "html": "review.html"}):
            agent = SiteAgentHarness([], {"docs": "docs", "bids": "bids"}, 38)
            result = agent.run_turn("Разобрать")
        self.assertEqual(result.error, "llm_error")
        self.assertFalse(result.review["ready"])
        self.assertFalse(build.call_args.kwargs["use_llm"])

    def test_interrupted_workbook_is_remembered_for_continuation(self):
        result_review = {"ready": False, "counts": {"unverified": 13}, "checks": []}
        with tempfile.TemporaryDirectory() as directory:
            book = Path(directory) / "draft.xlsx"
            book.write_bytes(b"draft")
            with patch("app.operator.harness.runner.chat_completion", side_effect=LlmError("ошибка модели")), \
                 patch("app.operator.harness.runner.build_review", return_value=result_review) as build, \
                 patch("app.operator.harness.runner.save_review", return_value={"url": "/review", "html": "review.html"}):
                agent = SiteAgentHarness([], {"docs": "docs", "bids": "bids", "pending_svod_path": str(book)}, 38)
                agent.run_turn("Продолжи")
            self.assertEqual(build.call_args.kwargs["workbook"], str(book))
            self.assertEqual(agent.context["pending_svod_path"], str(book))

    def test_failed_write_does_not_count_as_a_created_workbook(self):
        result_review = {"ready": False, "counts": {"unverified": 13}, "checks": []}
        failed_call = {"choices": [{"message": {"role": "assistant", "content": None, "tool_calls": [{"id": "1", "type": "function", "function": {"name": "write_xlsx", "arguments": json.dumps({"path": "no-such.xlsx"})}}]}}]}
        with patch("app.operator.harness.runner.chat_completion", side_effect=[failed_call, LlmError("ошибка модели")]), \
             patch("app.operator.harness.runner.execute_tool", return_value=json.dumps({"error": "нет доступа"})), \
             patch("app.operator.harness.runner.build_review", return_value=result_review) as build, \
             patch("app.operator.harness.runner.save_review", return_value={"url": "/review", "html": "review.html"}):
            agent = SiteAgentHarness([], {"docs": "docs", "bids": "bids"}, 38)
            agent.run_turn("Разобрать")
        self.assertIsNone(build.call_args.kwargs["workbook"])


if __name__ == "__main__":
    unittest.main()

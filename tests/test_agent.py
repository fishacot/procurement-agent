import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

import agent.storage as storage
from agent.analyze.documentation import parse_documentation
from agent.analyze.money import labeled_amount, parse_number
from agent.analyze.ranking import normalize_weights, procurement_savings, trimmed_mean
from agent.storage import InputError, local_directory, normalize_procedure


class MoneyTests(unittest.TestCase):
    def test_russian_formats(self):
        self.assertEqual(parse_number("1 234 567,89"), Decimal("1234567.89"))
        self.assertEqual(parse_number("59 986 820.60"), Decimal("59986820.60"))
        self.assertIsNone(parse_number("не установлена"))

    def test_label_skips_small_numbers(self):
        text = "НМЦ договора: 12 от 03.10.2026, сумма 1500000 руб."
        self.assertEqual(labeled_amount(text, ("нмц",)), Decimal("1500000"))


class RankingTests(unittest.TestCase):
    def test_savings_without_nmc(self):
        savings = procurement_savings(None, [Decimal("100000"), Decimal("140000")], Decimal("100000"))
        self.assertEqual(savings.base, "avg_bf")
        self.assertEqual(savings.amount, 20000.0)
        self.assertNotIn("бюджет", savings.base)

    def test_savings_from_nmc(self):
        savings = procurement_savings(Decimal("200000"), [Decimal("100000"), Decimal("140000")], Decimal("100000"))
        self.assertEqual(savings.base, "nmc")
        self.assertEqual(savings.amount, 100000.0)

    def test_no_budget_when_nobody_passed(self):
        savings = procurement_savings(Decimal("200000"), [], Decimal("100000"))
        self.assertIsNone(savings.amount)

    def test_trimmed_mean_drops_edges(self):
        value = trimmed_mean([Decimal("10"), Decimal("40"), Decimal("50"), Decimal("100")])
        self.assertEqual(value, Decimal("45"))

    def test_weights_keep_price(self):
        weights = normalize_weights({"qualification": Decimal("40"), "quality": Decimal("20")})
        self.assertEqual(weights["price"], 40.0)
        self.assertEqual(weights["qualification"], 40.0)
        self.assertEqual(weights["quality"], 20.0)


class DocumentationTests(unittest.TestCase):
    def test_parses_notice(self):
        info = parse_documentation(
            """
            Предмет закупки: Поставка бумаги офисной
            НМЦ не установлена.
            Критерий цена — 60%
            Критерий квалификация участников — 25%
            Критерий качество предложений — 15%
            Состав заявки:
            1. Заявка по форме 1
            2. Справка об опыте
            Блок-факторы:
            1. Согласие с условиями технического задания. Подтверждающий документ: заявка по форме 1.
            2. Наличие опыта поставок не менее двух договоров. Подтверждающий документ: справка об опыте.
            """
        )
        self.assertIsNone(info.nmc)
        self.assertEqual(info.subject, "Поставка бумаги офисной")
        codes = {item.code: item.weight for item in info.criteria}
        self.assertEqual(codes["price"], 60.0)
        self.assertEqual(codes["qualification"], 25.0)
        self.assertEqual(codes["quality"], 15.0)
        self.assertEqual(len(info.factors), 2)
        self.assertEqual(info.factors[1].kind, "qualification")
        self.assertIn("Заявка по форме 1", info.required_docs)
        self.assertTrue(all("Согласие с условиями" not in item for item in info.required_docs))


class StorageTests(unittest.TestCase):
    def test_procedure_and_url(self):
        self.assertEqual(normalize_procedure(" com12345678901 "), "COM12345678901")
        with self.assertRaises(InputError):
            normalize_procedure("COM123")
        with self.assertRaises(InputError):
            local_directory("https://etp.example/procedure", "Папка заявок")


class PipelineTests(unittest.TestCase):
    def test_local_case_builds_svod_without_budget_column(self):
        from openpyxl import load_workbook

        from agent.pipeline import ProcLogger, run_analysis

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            previous = storage.DATA_ROOT
            storage.DATA_ROOT = root / "proc"
            docs = root / "docs"
            bids = root / "bids"
            docs.mkdir()
            (docs / "извещение.txt").write_text(
                "Предмет закупки: Поставка бумаги офисной\n"
                "НМЦ не установлена.\n"
                "Состав заявки:\n"
                "1. Заявка по форме 1\n"
                "2. Справка об опыте\n"
                "Блок-факторы:\n"
                "1. Согласие с условиями технического задания. Подтверждающий документ: заявка по форме 1.\n"
                "2. Наличие опыта поставок не менее двух договоров. Подтверждающий документ: справка об опыте.\n",
                encoding="utf-8",
            )
            self._bid(
                bids / "ООО Альфа",
                "ООО Альфа согласна с условиями технического задания. Форма 1.",
                "Справка об опыте. Договор поставки бумаги один. Договор поставки бумаги два.",
                "100000",
            )
            self._bid(
                bids / "ООО Бета",
                "ООО Бета согласна с условиями технического задания. Форма 1.",
                "",
                "80000",
            )
            self._bid(
                bids / "ООО Гамма",
                "ООО Гамма согласна с условиями технического задания. Форма 1.",
                "Справка об опыте. Договор первый. Договор второй.",
                "140000",
            )
            messages: list[str] = []
            try:
                analysis = run_analysis(
                    procedure="COM12345678901",
                    docs_src=docs,
                    bids_src=bids,
                    template_mode="auto",
                    executor="Иванова",
                    initiator="Петров",
                    event_date="05.10.2026",
                    logger=ProcLogger(storage.DATA_ROOT / "COM12345678901" / "log" / "run.log", messages.append),
                )
            finally:
                storage.DATA_ROOT = previous
            self.assertEqual(analysis.template, "svod1")
            self.assertEqual(analysis.winner, "ООО Альфа")
            self.assertEqual(analysis.savings_base, "avg_bf")
            self.assertEqual(analysis.savings_amount, 20000.0)
            self.assertTrue(any(item.name == "ООО Бета" and item.rank == "Заявка отклонена" for item in analysis.participants))
            self.assertTrue(analysis.drafts)
            output = root / "proc" / "COM12345678901" / "output"
            self.assertTrue((output / "Свод_COM12345678901.xlsx").is_file())
            self.assertTrue((output / "Презентация_Свод_COM12345678901.pptx").is_file())
            self.assertTrue((output / "Свод_COM12345678901.html").is_file())
            book = load_workbook(output / "Свод_COM12345678901.xlsx")
            self.assertEqual(
                book.sheetnames,
                ["1. Ранжир", "БФ_Общие требования_", "БФ_Квалификационные требования_", "Экономия"],
            )
            blob = []
            for sheet in book.worksheets:
                for row in sheet.iter_rows(values_only=True):
                    blob.extend(str(value) for value in row if value is not None)
            self.assertNotIn("Экономия от БЮДЖЕТА", " ".join(blob))
            self.assertIn("не рассчитывается и не выводится", " ".join(blob))

    def _bid(self, folder: Path, application: str, experience: str, price: str) -> None:
        folder.mkdir(parents=True)
        (folder / "заявка.txt").write_text(application, encoding="utf-8")
        if experience:
            (folder / "справка об опыте.txt").write_text(experience, encoding="utf-8")
        (folder / "kp.csv").write_text(
            f"Наименование;Цена\nБумага;{price}\nИтого с НДС;{price}\n",
            encoding="utf-8",
        )


class Appendix2Tests(unittest.TestCase):
    def test_parses_moex_appendix2_shape(self):
        from agent.analyze.appendix2 import factors_from_appendix2

        dump = Path(__file__).resolve().parent / "fixtures" / "_appendix2_dump.json"
        if not dump.is_file():
            self.skipTest("fixture missing")
        import json
        from openpyxl import Workbook

        payload = json.loads(dump.read_text(encoding="utf-8"))
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Приложение_2_блок-факторы.xlsx"
            book = Workbook()
            book.remove(book.active)
            for sheet_name, rows in payload.items():
                sheet = book.create_sheet(sheet_name)
                for row in rows:
                    sheet.append(row)
            book.save(path)
            factors = factors_from_appendix2(path)
        self.assertGreaterEqual(len(factors), 10)
        self.assertLessEqual(len(factors), 20)
        self.assertTrue(any("Согласие на поставку" in item.text for item in factors))


class GroupingTests(unittest.TestCase):
    def test_etp_folder_names(self):
        from agent.analyze.grouping import _parse_etp_folder

        self.assertEqual(
            _parse_etp_folder("Участник1_ООО__АВРОРА_ГИФТС__13072026_09-45"),
            "Аврора Гифтс",
        )
        self.assertEqual(
            _parse_etp_folder("Участник2_ООО__Трикотта__13072026_15-44"),
            "ООО Трикотта",
        )
        self.assertEqual(
            _parse_etp_folder("Участник3_ООО__РИЦ__13072026_15-44"),
            "ООО РИЦ",
        )
        self.assertEqual(
            _parse_etp_folder("Участник4_ИП_Лифанов_Роман_Валерьевич_17072026_20-16"),
            "ИП_Лифанов_Роман_Валерьевич",
        )

    def test_only_participant_slots_are_bundled(self):
        from agent.analyze.grouping import bundles
        from agent.analyze.participants import ParsedFile

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "Участник 1").mkdir()
            (root / "Участник 2").mkdir()
            (root / "_unpacked" / "Опыт").mkdir(parents=True)
            (root / "Участник 1" / "a.txt").write_text("x", encoding="utf-8")
            (root / "_unpacked" / "Опыт" / "b.txt").write_text("y", encoding="utf-8")
            parsed = [
                ParsedFile(root / "Участник 1" / "a.txt", "Участник 1/a.txt", "x"),
                ParsedFile(root / "_unpacked" / "Опыт" / "b.txt", "_unpacked/Опыт/b.txt", "y"),
            ]
            groups = bundles(root, parsed)
        self.assertEqual([name for name, _ in groups], ["Участник 1"])
        self.assertEqual(len(groups[0][1]), 1)


class PriceAndDateTests(unittest.TestCase):
    def test_etp_submission_timestamp(self):
        from agent.analyze.grouping import submission_received_at

        paths = [
            r"Участник 1\Участник1_ООО__АВРОРА_ГИФТС__13072026_09-45\Документы_заявки\a.pdf",
        ]
        self.assertEqual(submission_received_at(paths), "13.07.2026 09:45")
        ip_paths = [
            r"Участник 4\Участник4_ИП_Лифанов_Роман_Валерьевич_17072026_20-16\a.pdf",
        ]
        self.assertEqual(submission_received_at(ip_paths), "17.07.2026 20:16")
        noisy = [
            r"Участник 4\Участник4_ИП_Лифанов_Роман_Валерьевич_17072026_20-16\Документы_заявки\rmsp_771965123369_309774608501379_20260713_155425.pdf",
        ]
        self.assertEqual(submission_received_at(noisy), "17.07.2026 20:16")

    def test_line_items_skip_anketa_agent(self):
        from agent.analyze.participants import ParsedFile, extract_line_items

        anketa = ParsedFile(
            Path("a.xlsx"),
            "Форма_3_-_anketa-agent.xlsx",
            "",
            tables=[
                [
                    ["Наименование", "Цена"],
                    ["ИНН", "7811398201"],
                ]
            ],
        )
        kp = ParsedFile(
            Path("b.xlsx"),
            "Приложение_3_-_Форма_КП.xlsx",
            "",
            tables=[
                [
                    ["Наименование", "Стоимость, руб. с НДС"],
                    ["Подарочный набор MOEX", "1 170 000,00"],
                ]
            ],
        )
        items = extract_line_items([anketa, kp])
        self.assertEqual(len(items), 1)
        self.assertIn("набор", items[0]["name"].lower())

    def test_rejects_inn_as_price(self):
        from decimal import Decimal

        from agent.analyze.participants import _is_plausible_contract_price

        self.assertFalse(_is_plausible_contract_price(Decimal("7811398201"), Decimal("11700000")))
        self.assertTrue(_is_plausible_contract_price(Decimal("11349000"), Decimal("11700000")))


class ComplianceTests(unittest.TestCase):
    def test_anketa_agent_table_not_flagged_when_inn_present(self):
        from agent.analyze.compliance import blank_fields_from_rows

        rows = [
            ["Наименование:", "", "ООО Трикотта"],
            ["ИНН:", "", "7726204413"],
        ]
        self.assertEqual(
            blank_fields_from_rows("Форма_3_anketa-agent.xlsx", rows),
            [],
        )

    def test_without_appendix2_factors_bf_not_ok(self):
        from agent.analyze.compliance import assess_participant
        from agent.analyze.models import DocsInfo, Participant

        person = Participant(name="Тест", folder="Участник 1", files=[])
        docs = DocsInfo(factors=[], required_docs=[])
        assess_participant(person, docs.factors, docs.required_docs, "", [], [])
        self.assertFalse(person.bf_ok)

    def test_registry_absence_is_not_a_negative(self):
        from agent.analyze.compliance import _check_factor
        from agent.analyze.models import Factor

        factor = Factor(
            number="7",
            kind="general",
            text="Отсутствие сведений об Участнике закупки в Реестре недобросовестных поставщиков",
            confirm_docs="",
        )
        haystack = (
            "сведения о ООО «Аврора Гифтс» отсутствуют в реестре недобросовестных поставщиков "
            "по 44-ФЗ и 223-ФЗ"
        )
        check = _check_factor(factor, haystack, [])
        self.assertEqual(check.complies, "ДА")

    def test_contract_form_declaration_from_text(self):
        from agent.analyze.compliance import _check_factor
        from agent.analyze.models import Factor

        factor = Factor(
            number="3",
            kind="general",
            text="Согласие с предложенной Московской Биржей формой договора",
            confirm_docs="",
        )
        haystack = "Участник подтверждает согласие с формой договора, приложенной к документации."
        check = _check_factor(factor, haystack, [])
        self.assertEqual(check.complies, "ДА")

    def test_form1_in_bid_satisfies_all_general_factors(self):
        from agent.analyze.compliance import assess_participant
        from agent.analyze.models import Factor, Participant

        factors = [
            Factor(
                number="1",
                kind="general",
                text="Согласие с техническим заданием",
                confirm_docs='Декларация в Форме №1 "Заявка на закупку"',
            ),
            Factor(
                number="4",
                kind="general",
                text="Выписка из ЕГРЮЛ не старше 30 дней",
                confirm_docs="Выписка ЕГРЮЛ",
            ),
            Factor(
                number="12",
                kind="qualification",
                text="Опыт поставки бумаги",
                confirm_docs="Договоры и акты",
            ),
        ]
        person = Participant(name="ООО КОМУС", folder="Участник2", files=[])
        files = ["Участник2/Форма 1 - Заявка на участие в закупке.docx"]
        assess_participant(person, factors, [], "", files, [])
        general = [item for item in person.checks if item.kind == "general"]
        qualification = [item for item in person.checks if item.kind == "qualification"]
        self.assertTrue(all(item.complies == "ДА" for item in general))
        self.assertEqual(qualification[0].complies, "НЕТ")
        self.assertFalse(person.bf_ok)

    def test_form11_filename_is_not_form1(self):
        from agent.analyze.compliance import _check_factor
        from agent.analyze.models import Factor

        factor = Factor(
            number="2",
            kind="general",
            text="Готовность работать на условиях постоплаты",
            confirm_docs="",
        )
        check = _check_factor(factor, "", ["Участник/Форма 11 - Письмо.docx"])
        self.assertEqual(check.complies, "НЕТ")

    def test_form13_filename_covers_arrest_factor(self):
        from agent.analyze.compliance import _check_factor
        from agent.analyze.models import Factor

        factor = Factor(
            number="9",
            kind="general",
            text="Участником закупки не может являться лицо, имущество которого находится под арестом",
            confirm_docs="",
        )
        files = ["Участник 3/Форма_13_-_Декларация.pdf"]
        check = _check_factor(factor, "", files)
        self.assertEqual(check.complies, "ДА")

    def test_portfolio_files_satisfy_qualification_twelve(self):
        from agent.analyze.compliance import _check_factor
        from agent.analyze.models import Factor

        factor = Factor(
            number="12",
            kind="qualification",
            text="Опыт производства подарочных наборов «под ключ»",
            confirm_docs="Портфолио/фото проектов в формате pdf",
        )
        files = [
            "Участник 1/Портфолио общее.pdf",
            "Участник 1/Аврора Гифтс пример 1 (для ф8).pdf",
            "Участник 1/Счет-фактура и УПД 01.01.25.pdf",
        ]
        check = _check_factor(factor, "", files)
        self.assertEqual(check.complies, "ДА")

    def test_factor_twelve_without_upd_is_not_compliant(self):
        from agent.analyze.compliance import _check_factor
        from agent.analyze.models import Factor

        factor = Factor(
            number="12",
            kind="qualification",
            text="Опыт производства подарочных наборов «под ключ»",
            confirm_docs="Портфолио и акты/УПД",
        )
        files = [
            "Участник 1/Портфолио общее.pdf",
            "Участник 1/Аврора Гифтс пример 1 (для ф8).pdf",
        ]
        check = _check_factor(factor, "", files)
        self.assertEqual(check.complies, "НЕТ")

    def test_factor_twelve_form8_and_portfolio_without_upd_filename(self):
        from agent.analyze.compliance import _check_factor
        from agent.analyze.models import Factor

        factor = Factor(
            number="12",
            kind="qualification",
            text="Опыт производства подарочных наборов «под ключ»",
            confirm_docs="Портфолио и акты/УПД",
        )
        files = [
            "Участник 2/Портфолио общее.pdf",
            "Участник 2/Пример 1 (для ф8).pdf",
            "Участник 2/Форма 8 - Справка об опыте.pdf",
        ]
        check = _check_factor(factor, "", files)
        self.assertEqual(check.complies, "ДА")
        self.assertIn("форма 8", check.comment.lower())

    def test_factor_thirteen_uses_presentation_not_portfolio_only(self):
        from agent.analyze.compliance import _check_factor
        from agent.analyze.models import Factor

        factor = Factor(
            number="13",
            kind="qualification",
            text="2.Представить креативные концепции подарочных наборов в соответствии с требованиями ТЗ",
            confirm_docs="Презентация и коммерческое предложение",
        )
        files = [
            "Участник 3/РИЦ_портфолио.pdf",
            "Участник 3/РИЦ_портфолио_28.07.pdf",
            "Участник 3/Презентация_MOEX.pptx",
            "Участник 3/Коммерческое_предложение.pdf",
        ]
        check = _check_factor(factor, "", files)
        self.assertEqual(check.complies, "ДА")
        self.assertIn("Креативные концепции", check.comment)
        self.assertNotIn("Портфолио/примеры", check.comment)

    def test_missing_docs_skips_procurement_appendices(self):
        from agent.analyze.compliance import _missing

        required = [
            "Приложение№1 - Техническое задание",
            "Копии актов/УПД, подтверждающих фактическую реализацию проектов",
        ]
        files = ["Участник 3/Счет-фактура и УПД 05.12.25.pdf"]
        missing = _missing(required, "", files)
        self.assertEqual(missing, [])


class WebTests(unittest.TestCase):
    def test_agent_config_exposes_local_ocr_readiness(self):
        from unittest.mock import patch
        from app.web import create_app

        with patch("app.web.ocr_capability", return_value={
            "image_ready": False, "pdf_ready": False, "languages": [], "reason": "Tesseract отсутствует",
        }), patch("app.web.fetch_model_ids", return_value=[]):
            response = create_app().test_client().get("/api/agent/config")
        self.assertEqual(response.status_code, 200)
        self.assertFalse(response.json["ocr"]["pdf_ready"])
        self.assertEqual(response.json["ocr"]["reason"], "Tesseract отсутствует")

    def test_home_opens_without_login(self):
        from app.web import create_app

        client = create_app().test_client()
        response = client.get("/")
        self.assertEqual(response.status_code, 200)
        text = response.get_data(as_text=True)
        self.assertIn("Procurement Agent v4", text)
        self.assertIn("Выполнить на сайте", text)
        self.assertNotIn("password", text.lower())
        self.assertNotIn("пароль", text.lower())

    def test_site_address_is_rejected(self):
        from app.web import create_app

        client = create_app().test_client()
        response = client.post(
            "/analyze",
            data={
                "procedure": "COM12345678901",
                "docs": "https://etp.example/docs",
                "bids": "C:\\Заявки",
                "template": "auto",
            },
        )
        self.assertEqual(response.status_code, 400)
        self.assertIn("только через ИИ-оператор", response.get_data(as_text=True))


class OfflineTests(unittest.TestCase):
    def test_offline_document_pipeline_does_not_call_network_libraries(self):
        root = Path(__file__).resolve().parents[1]
        banned = (
            "import requests",
            "from requests",
            "urlopen",
            "playwright",
            "selenium",
            "flask_login",
            "import httpx",
            "urllib.request",
        )
        offenders = []
        for path in (root / "agent").rglob("*.py"):
            if any(part in {".venv", "site-packages", "_template_dump", "__pycache__"} for part in path.parts):
                continue
            if path.name == "test_agent.py" or "_template_dump" in path.parts:
                continue
            if "scripts" in path.relative_to(root).parts[:1]:
                continue  # утилиты разработчика (site_chat.py, probe_*) — не часть приложения
            text = path.read_text(encoding="utf-8")
            for token in banned:
                if token in text:
                    offenders.append(f"{path.name}: {token}")
        self.assertEqual(offenders, [])


if __name__ == "__main__":
    unittest.main()

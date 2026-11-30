import json
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

import openpyxl
from docx import Document

import app.operator.inbox_report as report_mod
import app.operator.tools as tools_mod
from agent.archives import classify_entries
from agent.storage import _extract_zip
from app.operator.prompts import build_system_prompt
from app.operator.tools import TOOL_DEFINITIONS, execute_tool

PROC = "COM31032600131"
BID_FOLDER = "Участник5_ООО_МИСТЕРКОМ_29042026_11-09"


def _docx_bytes(path: Path, text: str) -> None:
    doc = Document()
    doc.add_paragraph(text)
    doc.save(str(path))


def _make_docs_zip(tmp: Path) -> Path:
    src = tmp / "d.docx"
    _docx_bytes(src, "Закупочная документация на поставку офисной бумаги для биржи. Бумага офисная.")
    path = tmp / "procedure_documents_1.zip"
    with zipfile.ZipFile(path, "w") as zf:
        zf.write(src, "Закупочная_документация_бумага.docx")
        zf.writestr("Приложение_2_-_Блок-факторы.xlsx", b"x")
    return path


def _make_bids_zip(tmp: Path) -> Path:
    kp = tmp / "kp.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Форма КП: замена турникетов PERCo, монтаж турникетов СКУД"])
    wb.save(str(kp))
    opis = tmp / "opis.xlsx"
    wb = openpyxl.Workbook()
    wb.active["A1"] = "Опись_документов"
    wb.save(str(opis))
    path = tmp / "bids.zip"
    with zipfile.ZipFile(path, "w") as zf:
        zf.write(kp, f"{BID_FOLDER}/Переторжка №1/Форма_КП_Турникеты.xlsx")
        zf.write(opis, f"{BID_FOLDER}/Требуемые_документы/Опись_документов.xlsx")
    return path


class ClassifyTests(unittest.TestCase):
    def test_extracts_legacy_cyrillic_member_name(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            archive = root / "forms.zip"
            with zipfile.ZipFile(archive, "w") as package:
                package.writestr("abcde.docx", b"reference document")
            archive.write_bytes(archive.read_bytes().replace(b"abcde.docx", "Форма.docx".encode("cp866")))
            destination = root / "output"
            _extract_zip(archive, destination)
            self.assertEqual((destination / "Форма.docx").read_bytes(), b"reference document")

    def test_kinds(self):
        bids = [{"path": f"{BID_FOLDER}/a.xlsx", "size": 1}]
        docs = [{"path": "Приложение_1_-_ТЗ.docx", "size": 1}]
        self.assertEqual(classify_entries(bids)["kind"], "bids")
        self.assertEqual(classify_entries(docs)["kind"], "docs")
        self.assertEqual(classify_entries(bids + docs)["kind"], "mixed")
        self.assertEqual(classify_entries([{"path": "x.bin", "size": 1}])["kind"], "unknown")


class ToolFlowTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = Path(self._tmp.name)
        self.inbox = self.tmp / "inbox"
        self.inbox.mkdir()
        for mod in (tools_mod, report_mod):
            patcher = mock.patch.object(mod, "INBOX_ROOT", self.inbox)
            patcher.start()
            self.addCleanup(patcher.stop)
        self.addCleanup(self._tmp.cleanup)
        self.docs_zip = _make_docs_zip(self.tmp)
        self.bids_zip = _make_bids_zip(self.tmp)

    def _call(self, name: str, **args):
        return json.loads(execute_tool(name, args))

    def test_wrong_tool_for_archive_is_refused(self):
        res = self._call("unpack_bids_zip", procedure=PROC, zip_path=str(self.docs_zip))
        self.assertIn("error", res)
        self.assertFalse((self.inbox / PROC / "bids").exists())
        res = self._call("unpack_docs_zip", procedure=PROC, zip_path=str(self.bids_zip))
        self.assertIn("error", res)

    def test_inspect_archive_hint(self):
        res = self._call("inspect_archive", zip_path=str(self.docs_zip))
        self.assertEqual(res["kind"], "docs")
        self.assertIn("unpack_docs_zip", res["hint"])

    def test_full_flow_detects_mismatch_gaps_and_empty_opis(self):
        self._call("unpack_docs_zip", procedure=PROC, zip_path=str(self.docs_zip))
        self._call("unpack_bids_zip", procedure=PROC, zip_path=str(self.bids_zip))
        res = self._call("inspect_inbox", procedure=PROC)
        self.assertEqual(res["participant_numbers"], [5])
        self.assertEqual(res["missing_numbers"], [1, 2, 3, 4])
        part = res["participants"][0]
        self.assertEqual(part["received_at"], "29.04.2026 11:09")
        self.assertTrue(part["inventory"]["empty"])
        self.assertEqual(part["rebid_dirs"], ["Переторжка №1"])
        self.assertTrue(res["subject_cross_check"]["mismatch_suspected"])
        joined = " ".join(res["warnings"])
        self.assertIn("пуст", joined)
        self.assertIn("РАЗНЫЙ", joined)

    def test_analysis_blocked_on_mismatch_until_confirmed(self):
        self._call("unpack_docs_zip", procedure=PROC, zip_path=str(self.docs_zip))
        self._call("unpack_bids_zip", procedure=PROC, zip_path=str(self.bids_zip))
        args = {
            "procedure": PROC,
            "docs": str(self.inbox / PROC / "docs"),
            "bids": str(self.inbox / PROC / "bids"),
        }
        res = self._call("start_procedure_analysis", **args)
        self.assertIn("confirm_subject_match", res.get("error", ""))

    def test_analysis_blocked_when_docs_empty(self):
        self._call("unpack_bids_zip", procedure=PROC, zip_path=str(self.bids_zip))
        docs = self.inbox / PROC / "docs"
        docs.mkdir(parents=True)
        res = self._call(
            "start_procedure_analysis",
            procedure=PROC,
            docs=str(docs),
            bids=str(self.inbox / PROC / "bids"),
        )
        self.assertIn("пуста", res.get("error", ""))


class PromptV7Tests(unittest.TestCase):
    def test_v7_has_rules_and_tools_are_declared(self):
        text = build_system_prompt(7)
        for needle in ("unpack_docs_zip", "inspect_inbox", "confirm_subject_match", "missing_numbers"):
            self.assertIn(needle, text)
        names = {t["function"]["name"] for t in TOOL_DEFINITIONS}
        self.assertTrue({"inspect_archive", "unpack_docs_zip", "inspect_inbox"} <= names)


if __name__ == "__main__":
    unittest.main()

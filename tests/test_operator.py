import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from app.operator.prompts import build_system_prompt
from app.operator.tools import execute_tool


class OperatorPromptTests(unittest.TestCase):
    def test_system_prompt_includes_site(self):
        text = build_system_prompt(4)
        self.assertIn("127.0.0.1:8443", text)
        self.assertIn("wait_for_job", text)


class OperatorToolTests(unittest.TestCase):
    def test_list_procedures_json(self):
        raw = execute_tool("list_procedures", {})
        data = json.loads(raw)
        self.assertIn("procedures", data)

    def test_get_procedure_summary_missing(self):
        raw = execute_tool("get_procedure_summary", {"procedure": "COM99999999999"})
        data = json.loads(raw)
        self.assertIn("error", data)

    def test_get_procedure_summary_demo_fields(self):
        from agent.storage import procedure_dir

        procedure = "COM99999999001"
        with tempfile.TemporaryDirectory() as directory, patch("agent.storage.DATA_ROOT", Path(directory)):
            output = procedure_dir(procedure) / "output"
            output.mkdir(parents=True)
            (output / "analysis.json").write_text(json.dumps({
                "procedure": procedure,
                "template_label": "Тестовый шаблон",
                "docs": {"subject": "Демо предмет", "nmc": 100},
                "participants": [{
                    "name": "ООО Демо", "folder": "Участник 1", "price": 90,
                    "received_at": "2026-01-01T10:00:00", "dumping": "НЕТ", "rank": "1",
                    "checks": [{"number": "12", "complies": "НЕТ"}],
                }],
                "winner": "ООО Демо", "winner_price": 90,
            }), encoding="utf-8")
            raw = execute_tool("get_procedure_summary", {"procedure": procedure})
            data = json.loads(raw)
        self.assertEqual(data.get("procedure"), "COM99999999001")
        rows = data.get("participants") or []
        self.assertGreaterEqual(len(rows), 1)
        first = rows[0]
        self.assertIn("received_at", first)
        self.assertIn("dumping", first)
        self.assertIn("bf_failed", first)
        self.assertIn("artifacts", data)

    def test_unpack_bids_zip(self):
        with tempfile.TemporaryDirectory() as tmp:
            import zipfile

            zpath = Path(tmp) / "bids.zip"
            with zipfile.ZipFile(zpath, "w") as zf:
                zf.writestr('Участник1_ООО_"Тест"_01012026/file.txt', b"ok")
            dest_parent = Path(tmp) / "inbox"
            import app.operator.tools as tools_mod

            orig = tools_mod.INBOX_ROOT
            tools_mod.INBOX_ROOT = dest_parent
            try:
                raw = execute_tool(
                    "unpack_bids_zip",
                    {"procedure": "COM12345678901", "zip_path": str(zpath)},
                )
                data = json.loads(raw)
                self.assertGreaterEqual(data.get("extracted_files", 0), 1)
                self.assertTrue((dest_parent / "COM12345678901" / "bids").is_dir())
            finally:
                tools_mod.INBOX_ROOT = orig


if __name__ == "__main__":
    unittest.main()

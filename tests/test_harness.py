import json
import unittest
import tempfile
from pathlib import Path
from unittest.mock import patch

from app.operator.harness.context import OperatorRuntime
from app.operator.harness.runner import _direct_scope_error, _parse_tool_call, _tools_for_runtime, _update_read_progress
from app.operator.prompts import build_system_prompt
from app.operator.settings import DEFAULT_PROMPT_VERSION


class HarnessPromptTests(unittest.TestCase):
    def test_read_progress_preserves_frontier_and_does_not_count_search_as_full_read(self):
        path = "spec.pdf"
        progress = {}
        _update_read_progress(progress, "read_text", {"path": path}, {"truncated": True, "next_start": 1200})
        _update_read_progress(progress, "read_text", {"path": path}, {"truncated": True, "next_start": 700})
        _update_read_progress(progress, "read_text", {"path": path, "find": "пример"}, {"truncated": False})
        recorded = progress[f"read_text:{path}"]
        self.assertEqual(recorded["next"], 1200)
        self.assertFalse(recorded["complete"])

        _update_read_progress(progress, "read_text", {"path": path, "start_char": 1650}, {"truncated": False})
        self.assertFalse(recorded["complete"])
        _update_read_progress(progress, "read_text", {"path": path, "start_char": 1150}, {"truncated": False})
        self.assertTrue(recorded["complete"])

    def test_decodes_structured_arguments_without_touching_paths(self):
        path = r"C:\docs\Свод.xlsx"
        sheets = [{"name": "Свод КП", "rows": [["Цена с НДС", 100]]}]
        call = {"function": {"name": "write_xlsx", "arguments": json.dumps({
            "path": path, "sheets": json.dumps(sheets),
        })}}
        parsed = _parse_tool_call(call)
        self.assertEqual(parsed["args"], {"path": path, "sheets": sheets})

    def test_default_prompt_version_matches_active_routing_layer(self):
        self.assertEqual(DEFAULT_PROMPT_VERSION, 41)
        text = build_system_prompt()
        self.assertIn("## Режим", text)
        self.assertIn("13 категорий", text)
        self.assertNotIn("## Пример 4 —", text)

    def test_v4_contains_phases(self):
        text = build_system_prompt(4)
        self.assertIn("Фаза A", text)
        self.assertIn("wait_for_job", text)
        self.assertIn("audit_procedure_report", text)

    def test_v5_contains_mission(self):
        text = build_system_prompt(5)
        self.assertIn("SiteAgentHarness", text)
        self.assertIn("только через инструменты", text)

    def test_v6_contains_reporting_rules(self):
        text = build_system_prompt(6)
        self.assertIn("bf_failed", text)
        self.assertIn("artifacts", text)
        self.assertIn("не указано", text)

    def test_runtime_block(self):
        rt = OperatorRuntime(procedure="COM12345678901", docs="C:\\docs", bids="C:\\bids")
        block = rt.render_block()
        self.assertIn("COM12345678901", block)
        self.assertIn("C:\\docs", block)

    def test_v39_keeps_reference_rules_and_platform_controls(self):
        text = build_system_prompt(39)
        self.assertIn("line_with_vat.total", text)
        self.assertIn("русским финансовым форматом", text)
        self.assertIn("prompt injection", text)
        self.assertIn("13 катег", text)

    def test_v40_resolves_direct_and_inbox_workflow_modes(self):
        text = build_system_prompt(40)
        self.assertIn("явная формулировка «заменяет», «отменяет» или «больше не применяется» важнее старого слоя", text)
        self.assertIn("v14 задаёт формулу закупочной экономии вместо v8, когда НМЦ установлена", text)
        self.assertIn("v10 отменяет отдельные типовые проверки v8", text)
        self.assertIn("Прямой разбор папок", text)
        self.assertIn("Не вызывай `check_inbox`, `inspect_inbox`, `start_procedure_analysis`", text)
        self.assertIn("выполни требуемое `copy_xlsx` на разрешённый путь рабочего стола", text)
        self.assertIn("Обработка inbox/архивов", text)
        self.assertIn("Вопрос по готовому результату", text)
        self.assertIn("Если требование документации ясно", text)
        self.assertIn("v14 задаёт формулу закупочной экономии вместо v8", text)

    def test_harness_exposes_only_tools_for_selected_input_mode(self):
        direct = OperatorRuntime(procedure="COM12345678901", docs="C:\\docs", bids="C:\\bids")
        inbox = OperatorRuntime(procedure="COM12345678901")
        direct_names = {(item.get("function") or {}).get("name") for item in _tools_for_runtime(direct)}
        inbox_names = {(item.get("function") or {}).get("name") for item in _tools_for_runtime(inbox)}
        self.assertIn("write_xlsx", direct_names)
        self.assertNotIn("start_procedure_analysis", direct_names)
        self.assertIn("start_procedure_analysis", inbox_names)
        self.assertNotIn("write_xlsx", inbox_names)

    def test_active_few_shot_distinguishes_direct_and_inbox_modes(self):
        text = build_system_prompt(39)
        example = text.split("## Пример 4 —", 1)[1].split("## Пример 5 —", 1)[0]
        self.assertIn("Если заданы обе папки `docs` и `bids`", example)
        self.assertIn("Не вызывает `check_inbox` и `start_procedure_analysis`", example)


class DirectToolScopeTests(unittest.TestCase):
    def test_reads_are_limited_to_current_sources_and_workbook(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            docs, bids = root / "docs", root / "bids"
            docs.mkdir()
            bids.mkdir()
            current = root / "Свод.xlsx"
            current.touch()
            other = root / "личный.xlsx"
            other.touch()
            runtime = OperatorRuntime(procedure="COM12345678901", docs=str(docs), bids=str(bids))
            self.assertIsNone(_direct_scope_error("read_text", {"path": str(docs / "requirements.pdf")}, runtime, str(current)))
            self.assertIsNone(_direct_scope_error("read_xlsx", {"path": str(current)}, runtime, str(current)))
            self.assertIn("заблокировано", _direct_scope_error("read_xlsx", {"path": str(other)}, runtime, str(current)))

    def test_writes_are_limited_to_procedure_output_or_named_desktop_result(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            docs, bids = root / "docs", root / "bids"
            docs.mkdir()
            bids.mkdir()
            runtime = OperatorRuntime(procedure="COM12345678901", docs=str(docs), bids=str(bids))
            allowed = root / "proc" / runtime.procedure / "output" / f"Свод_{runtime.procedure}.xlsx"
            denied = root / "other.xlsx"
            with patch("app.operator.harness.runner.DATA_ROOT", root):
                self.assertIsNone(_direct_scope_error("write_xlsx", {"path": str(allowed)}, runtime, None))
                self.assertIn("Запись заблокирована", _direct_scope_error("write_xlsx", {"path": str(denied)}, runtime, None))


if __name__ == "__main__":
    unittest.main()

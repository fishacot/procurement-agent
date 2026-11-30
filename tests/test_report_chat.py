import json
import re
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from app.web import create_app


PROCEDURE = "COM20261116002"
REPORT = {
    "procedure": PROCEDURE,
    "template_label": "Тестовый отчёт",
    "event_date": "16.11.2026",
    "executor": "Тест",
    "initiator": "Тест",
    "generated_at": "2026-11-16",
    "docs": {"subject": "Поставка", "criteria": [], "factors": [], "nmc": 100},
    "participants": [{
        "name": "ООО Тест", "price": 90, "retorg_price": None, "deviation_pct": None,
        "dumping": "НЕТ", "rank": "1", "bf_ok": True, "shortlist": False,
        "total_score": None, "checks": [], "missing_docs": [], "unsigned": [],
        "empty_fields": [], "comment": "",
    }],
    "winner": "ООО Тест",
    "winner_price": 90,
    "savings_amount": 10,
    "savings_percent": 10,
    "savings_note": "Тестовый отчёт",
    "score_mode": "price",
    "trimmed_mean": None,
    "dumping_threshold": None,
    "avg_bf": None,
    "warnings": [],
    "drafts": [],
}


class ReportChatTests(unittest.TestCase):
    def setUp(self):
        self.app = create_app()
        self.app.config.update(TESTING=True)
        self.client = self.app.test_client()
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.usage_root = tempfile.TemporaryDirectory()
        self.addCleanup(self.usage_root.cleanup)
        usage_patcher = patch("app.operator.usage_ledger.DATA_ROOT", Path(self.usage_root.name))
        usage_patcher.start()
        self.addCleanup(usage_patcher.stop)
        self.docs = Path(self.tmp.name) / "docs"
        self.bids = Path(self.tmp.name) / "bids"
        self.docs.mkdir()
        self.bids.mkdir()
        (self.docs / "Условия.txt").write_text("Цена указывается в рублях с НДС.", encoding="utf-8")
        (self.bids / "Форма.txt").write_text("Цена участника: 90 рублей с НДС.", encoding="utf-8")
        self.client.get("/agent")
        with self.client.session_transaction() as browser:
            self.owner = browser["agent_owner"]
        self.app.extensions["procedure_owners"][PROCEDURE] = self.owner

    def _open_report_and_get_chat_id(self):
        with patch("app.web._load", return_value=REPORT), patch("app.web.llm_configured", return_value=True), patch(
            "app.web._report_source_paths", return_value=(str(self.docs), str(self.bids))
        ):
            response = self.client.get(f"/report/{PROCEDURE}")
        self.assertEqual(response.status_code, 200)
        match = re.search(rb'window\.REPORT_CHAT_ID = "([a-f0-9]+)"', response.data)
        self.assertIsNotNone(match)
        return match.group(1).decode("ascii")

    def test_report_page_opens_report_chat_as_a_modal_dialog(self):
        with patch("app.web._load", return_value=REPORT), patch("app.web.llm_configured", return_value=True), patch(
            "app.web._report_source_paths", return_value=(str(self.docs), str(self.bids))
        ):
            response = self.client.get(f"/report/{PROCEDURE}")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b'id="open-report-chat"', response.data)
        self.assertIn(b'id="agent-usage-summary"', response.data)
        self.assertIn(b"usage-summary.js", response.data)
        self.assertIn(b'<dialog class="report-chat-dialog"', response.data)
        self.assertIn(b'id="report-chat-form"', response.data)

    def test_report_page_explains_chat_unavailability_without_api(self):
        with patch("app.web._load", return_value=REPORT), patch("app.web.llm_configured", return_value=False), patch(
            "app.web._report_source_paths", return_value=(str(self.docs), str(self.bids))
        ):
            response = self.client.get(f"/report/{PROCEDURE}")
        self.assertEqual(response.status_code, 200)
        self.assertIn("Чат недоступен: настройте LLM API".encode("utf-8"), response.data)
        self.assertNotIn(b'id="report-chat-dialog"', response.data)

    def test_report_page_warns_when_follow_up_chat_uses_remote_provider(self):
        with patch("app.web._load", return_value=REPORT), patch("app.web.llm_configured", return_value=True), patch(
            "app.web.provider_is_remote", return_value=True
        ), patch("app.web._report_source_paths", return_value=(str(self.docs), str(self.bids))):
            response = self.client.get(f"/report/{PROCEDURE}")
        self.assertEqual(response.status_code, 200)
        self.assertIn("Внешний API".encode("utf-8"), response.data)
        self.assertIn("данные свода и выбранные фрагменты".encode("utf-8"), response.data)

    def test_report_page_warns_when_pdf_ocr_is_unavailable(self):
        with patch("app.web._load", return_value=REPORT), patch("app.web.llm_configured", return_value=True), patch(
            "app.web.ocr_capability", return_value={
                "image_ready": False, "pdf_ready": False, "languages": [], "reason": "нет движка",
            }
        ), patch("app.web._report_source_paths", return_value=(str(self.docs), str(self.bids))):
            response = self.client.get(f"/report/{PROCEDURE}")
        self.assertEqual(response.status_code, 200)
        self.assertIn("OCR сканов PDF недоступен".encode("utf-8"), response.data)
        self.assertIn("нет движка".encode("utf-8"), response.data)

    def test_report_chat_reads_only_current_sources_and_cites_them(self):
        chat_id = self._open_report_and_get_chat_id()
        tool_response = {
            "choices": [{"message": {
                "role": "assistant", "content": None,
                "tool_calls": [{
                    "id": "call-1", "type": "function",
                    "function": {
                        "name": "read_text",
                        "arguments": json.dumps({"path": str(self.docs / "Условия.txt"), "max_chars": 2000}),
                    },
                }],
            }}],
            "usage": {"total_tokens": 20},
            "_used_model": "mock-model",
        }
        answer_response = {
            "choices": [{"message": {"role": "assistant", "content": "В исходнике «Условия.txt» указано, что цена включает НДС."}}],
            "usage": {"total_tokens": 11},
            "_used_model": "mock-model",
        }
        with patch("app.web._load", return_value=REPORT), patch("app.web.llm_configured", return_value=True), patch(
            "app.web._report_source_paths", return_value=(str(self.docs), str(self.bids))
        ), patch("app.operator.report_chat.chat_completion", side_effect=[tool_response, answer_response]) as completion:
            response = self.client.post(
                f"/api/report/{PROCEDURE}/chat",
                json={"chat_id": chat_id, "message": "Что сказано про НДС?"},
            )
        self.assertEqual(response.status_code, 200)
        self.assertTrue(response.json["usage_persisted"])
        self.assertEqual(response.json["persistent_usage"]["total_tokens"], 31)
        self.assertIn("Условия.txt", response.json["reply"])
        self.assertEqual(response.json["model"], "mock-model")
        self.assertEqual(response.json["usage"]["total_tokens"], 31)
        self.assertEqual(response.json["session_usage"]["total_tokens"], 31)
        self.assertEqual(response.json["llm_calls"], 2)
        self.assertEqual(response.json["sources"][0]["tool"], "read_text")
        self.assertEqual(response.json["sources"][0]["path"], "docs/Условия.txt")
        self.assertNotIn(str(self.tmp.name), response.get_data(as_text=True))
        tool_names = {definition["function"]["name"] for definition in completion.call_args_list[0].args[1]}
        self.assertTrue(tool_names)
        self.assertTrue(tool_names.issubset({"inspect_archive", "list_folder", "read_text", "read_xlsx", "read_offer_rows", "sheet_sums", "list_bid_forms", "read_embedded_xlsx", "audit_svod"}))
        sent_messages = completion.call_args_list[0].args[0]
        self.assertNotIn(json.dumps(REPORT, ensure_ascii=False, separators=(",", ":")), sent_messages[0]["content"])
        self.assertIn(json.dumps(REPORT, ensure_ascii=False, separators=(",", ":")), sent_messages[1]["content"])

    def test_report_chat_accumulates_usage_across_successful_turns(self):
        chat_id = self._open_report_and_get_chat_id()
        responses = [
            {"choices": [{"message": {"role": "assistant", "content": "Первый ответ."}}], "usage": {"total_tokens": 14}},
            {"choices": [{"message": {"role": "assistant", "content": "Второй ответ."}}], "usage": {"total_tokens": 9}},
        ]
        with patch("app.web._load", return_value=REPORT), patch("app.web.llm_configured", return_value=True), patch(
            "app.web._report_source_paths", return_value=(str(self.docs), str(self.bids))
        ), patch("app.operator.report_chat.chat_completion", side_effect=responses):
            first = self.client.post(
                f"/api/report/{PROCEDURE}/chat",
                json={"chat_id": chat_id, "message": "Первый вопрос"},
            )
            second = self.client.post(
                f"/api/report/{PROCEDURE}/chat",
                json={"chat_id": chat_id, "message": "Второй вопрос"},
            )
        self.assertEqual(first.status_code, 200)
        self.assertEqual(second.status_code, 200)
        self.assertEqual(first.json["session_usage"]["total_tokens"], 14)
        self.assertEqual(second.json["usage"]["total_tokens"], 9)
        self.assertEqual(second.json["session_usage"]["total_tokens"], 23)

    def test_report_chat_rejects_an_unowned_chat_id(self):
        self._open_report_and_get_chat_id()
        response = self.client.post(
            f"/api/report/{PROCEDURE}/chat",
            json={"chat_id": "0" * 32, "message": "Покажи отчёт"},
        )
        self.assertEqual(response.status_code, 404)

    def test_report_chat_requires_a_text_message(self):
        chat_id = self._open_report_and_get_chat_id()
        response = self.client.post(
            f"/api/report/{PROCEDURE}/chat",
            json={"chat_id": chat_id, "message": "   "},
        )
        self.assertEqual(response.status_code, 400)
        self.assertEqual(response.json["error"], "empty_message")

    def test_report_chat_rejects_a_report_changed_after_page_load(self):
        chat_id = self._open_report_and_get_chat_id()
        changed = {**REPORT, "winner_price": 80}
        with patch("app.web._load", return_value=changed), patch("app.web.llm_configured", return_value=True), patch(
            "app.web._report_source_paths", return_value=(str(self.docs), str(self.bids))
        ), patch("app.operator.report_chat.chat_completion") as completion:
            response = self.client.post(
                f"/api/report/{PROCEDURE}/chat",
                json={"chat_id": chat_id, "message": "Какая цена победителя?"},
            )
        self.assertEqual(response.status_code, 409)
        self.assertEqual(response.json["error"], "report_changed")
        completion.assert_not_called()

    def test_report_chat_rejects_sources_changed_after_page_load(self):
        chat_id = self._open_report_and_get_chat_id()
        (self.bids / "Форма.txt").write_text("Цена участника изменена.", encoding="utf-8")
        with patch("app.web._load", return_value=REPORT), patch("app.web.llm_configured", return_value=True), patch(
            "app.web._report_source_paths", return_value=(str(self.docs), str(self.bids))
        ), patch("app.operator.report_chat.chat_completion") as completion:
            response = self.client.post(
                f"/api/report/{PROCEDURE}/chat",
                json={"chat_id": chat_id, "message": "Какая цена?"},
            )
        self.assertEqual(response.status_code, 409)
        self.assertEqual(response.json["error"], "sources_changed")
        completion.assert_not_called()

    def test_report_chat_does_not_read_outside_the_two_source_folders(self):
        chat_id = self._open_report_and_get_chat_id()
        outside = Path(self.tmp.name) / "чужая-папка.txt"
        outside.write_text("Секретный текст.", encoding="utf-8")
        blocked_call = {
            "choices": [{"message": {
                "role": "assistant", "content": None,
                "tool_calls": [{
                    "id": "call-outside", "type": "function",
                    "function": {"name": "read_text", "arguments": json.dumps({"path": str(outside)})},
                }],
            }}],
        }
        answer = {
            "choices": [{"message": {"role": "assistant", "content": "Этот файл не входит в разрешённые источники."}}],
        }
        with patch("app.web._load", return_value=REPORT), patch("app.web.llm_configured", return_value=True), patch(
            "app.web._report_source_paths", return_value=(str(self.docs), str(self.bids))
        ), patch("app.operator.report_chat.chat_completion", side_effect=[blocked_call, answer]):
            response = self.client.post(
                f"/api/report/{PROCEDURE}/chat",
                json={"chat_id": chat_id, "message": "Прочитай другой файл."},
            )
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json["sources"], [])


if __name__ == "__main__":
    unittest.main()

import hashlib
import json
import re
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from openpyxl import Workbook

from app.operator.harness.runner import HarnessResult
from app.operator.service import create_session, get_session, run_turn
from app.web import create_app


class BrowserSessionIsolationTests(unittest.TestCase):
    def setUp(self):
        self.usage_root = tempfile.TemporaryDirectory()
        self.addCleanup(self.usage_root.cleanup)
        usage_patcher = patch("app.operator.usage_ledger.DATA_ROOT", Path(self.usage_root.name))
        usage_patcher.start()
        self.addCleanup(usage_patcher.stop)

    def test_operator_usage_accumulates_for_same_procurement_and_resets_for_new_one(self):
        session = create_session(owner_id="usage-test")
        results = [
            HarnessResult(reply="one", usage={"total_tokens": 10}),
            HarnessResult(reply="two", usage={"total_tokens": 5}),
            HarnessResult(reply="three", usage={"total_tokens": 7}),
        ]
        harnesses = []
        for result in results:
            harness = Mock()
            harness.messages = []
            harness.context = {}
            harness.run_turn.return_value = result
            harnesses.append(harness)
        with patch("app.operator.service.llm_configured", return_value=True), patch(
            "app.operator.service.SiteAgentHarness", side_effect=harnesses
        ):
            first = run_turn(session.id, "question one", form_hint={"procedure": "COM12345678901"})
            second = run_turn(session.id, "question two", form_hint={"procedure": "COM12345678901"})
            third = run_turn(session.id, "question three", form_hint={"procedure": "COM12345678902"})
        self.assertEqual(first["session_usage"]["total_tokens"], 10)
        self.assertEqual(second["session_usage"]["total_tokens"], 15)
        self.assertEqual(third["session_usage"]["total_tokens"], 7)

    def test_configured_signing_key_is_used_and_short_key_is_rejected(self):
        with patch.dict("os.environ", {"FLASK_SECRET_KEY": "k" * 40}):
            self.assertEqual(create_app().secret_key, "k" * 40)
        with patch.dict("os.environ", {"FLASK_SECRET_KEY": "short"}):
            with self.assertRaisesRegex(RuntimeError, "at least 32"):
                create_app()

    def test_chat_session_is_bound_to_signed_browser_owner(self):
        app = create_app()
        app.config.update(TESTING=True)
        first, second = app.test_client(), app.test_client()
        with first:
            page = first.get("/agent")
            self.assertEqual(page.status_code, 200)
            match = re.search(rb'window\.AGENT_SESSION = "([0-9a-f]{32})"', page.data)
            self.assertIsNotNone(match)
            session_id = match.group(1).decode()

            denied = second.post("/api/agent/chat", json={"session_id": session_id, "message": "привет"})
            self.assertEqual(denied.status_code, 404)

            with patch("app.web.run_turn", return_value={"reply": "ok", "review": {}, "messages": []}) as run_turn:
                accepted = first.post("/api/agent/chat", json={"session_id": session_id, "message": "привет"})
            self.assertEqual(accepted.status_code, 200)
            run_turn.assert_called_once()

    def test_chat_rejects_oversized_and_malformed_requests_before_llm(self):
        app = create_app()
        app.config.update(TESTING=True)
        with app.test_client() as client:
            page = client.get("/agent")
            session_id = re.search(rb'window\.AGENT_SESSION = "([0-9a-f]{32})"', page.data).group(1).decode()
            with patch("app.web.run_turn", return_value={"reply": "", "review": {}, "messages": []}) as run_turn:
                oversized = client.post("/api/agent/chat", json={"session_id": session_id, "message": "x" * 20_001})
                malformed_form = client.post("/api/agent/chat", json={"session_id": session_id, "message": "ok", "form": []})
            self.assertEqual(oversized.status_code, 413)
            self.assertEqual(malformed_form.status_code, 400)
            run_turn.assert_not_called()

    def test_chat_rate_limit_is_applied(self):
        app = create_app()
        app.config.update(TESTING=True)
        with app.test_client() as client:
            page = client.get("/agent")
            session_id = re.search(rb'window\.AGENT_SESSION = "([0-9a-f]{32})"', page.data).group(1).decode()
            with patch("app.web.run_turn", return_value={"reply": "ok", "review": {}, "messages": []}):
                responses = [client.post("/api/agent/chat", json={"session_id": session_id, "message": "x"}) for _ in range(31)]
            self.assertTrue(all(response.status_code == 200 for response in responses[:30]))
            self.assertEqual(responses[-1].status_code, 429)

    def test_review_link_is_private_to_creating_browser(self):
        app = create_app()
        app.config.update(TESTING=True)
        review_id = "a" * 32
        first, second = app.test_client(), app.test_client()
        with first:
            page = first.get("/agent")
            session_id = re.search(rb'window\.AGENT_SESSION = "([0-9a-f]{32})"', page.data).group(1).decode()
            payload = {"session_id": session_id, "message": "проверь", "form": {}}
            with patch("app.web.run_turn", return_value={"reply": "ok", "review": {"url": f"/api/agent/reviews/{review_id}"}, "messages": []}):
                first.post("/api/agent/chat", json=payload)

            with patch("app.web.send_from_directory", return_value="review"):
                self.assertEqual(first.get(f"/api/agent/reviews/{review_id}").status_code, 200)
                self.assertEqual(second.get(f"/api/agent/reviews/{review_id}").status_code, 404)

    def test_completed_workbook_gets_an_owned_follow_up_chat(self):
        app = create_app()
        app.config.update(TESTING=True)
        first, second = app.test_client(), app.test_client()
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp) / "procedure"
            output = root / "output"
            docs, bids = Path(tmp) / "docs", Path(tmp) / "bids"
            output.mkdir(parents=True)
            docs.mkdir()
            bids.mkdir()
            workbook = output / "Свод_COM12345678901.xlsx"
            book = Workbook()
            book.active.title = "1. Ранжир"
            book.active.append(["Участник", "Цена с НДС"])
            book.active.append(["ООО Тест", 90])
            book.save(workbook)
            workbook_hash = hashlib.sha256(workbook.read_bytes()).hexdigest()
            with first:
                page = first.get("/agent")
                session_id = re.search(rb'window\.AGENT_SESSION = "([0-9a-f]{32})"', page.data).group(1).decode()
                session = get_session(session_id)
                session.context.update({"docs": str(docs), "bids": str(bids)})
                procedure = "COM12345678901"
                with patch("app.web.run_turn", return_value={
                    "reply": "Свод готов", "review": {"ready": True, "workbook_sha256": workbook_hash},
                    "messages": [], "workbook_path": str(workbook),
                }), patch("app.web.procedure_dir", return_value=root):
                    response = first.post(
                        "/api/agent/chat",
                        json={"session_id": session_id, "message": "Разбери закупку", "form": {"procedure": procedure}},
                    )
                self.assertEqual(response.status_code, 200)
                self.assertRegex(response.json["report_chat_id"], r"^[0-9a-f]{32}$")
                self.assertEqual(response.json["report_chat_procedure"], procedure)
                self.assertEqual(first.get(response.json["workbook_url"]).data, workbook.read_bytes())
                self.assertEqual(first.get(response.json["presentation_url"]).status_code, 200)
                self.assertEqual(second.get(response.json["workbook_url"]).status_code, 404)

                tool_response = {
                    "choices": [{"message": {
                        "role": "assistant", "content": None,
                        "tool_calls": [{
                            "id": "read-final-book", "type": "function",
                            "function": {"name": "read_xlsx", "arguments": json.dumps({"path": str(workbook)})},
                        }],
                    }}],
                }
                final_response = {"choices": [{"message": {"role": "assistant", "content": "В своде это указано в листе «Свод КП»."}}]}
                with patch("app.web.llm_configured", return_value=True), patch(
                    "app.operator.report_chat.chat_completion", side_effect=[tool_response, final_response]
                ) as completion, patch(
                    "app.operator.report_chat.execute_tool", return_value=json.dumps({"path": str(workbook), "sheet": "Свод КП"})
                ) as execute:
                    chat_response = first.post(
                        f"/api/report/{procedure}/chat",
                        json={"chat_id": response.json["report_chat_id"], "message": "Где указана цена?"},
                    )
                self.assertEqual(chat_response.status_code, 200)
                self.assertEqual(chat_response.json["sources"][0]["path"], workbook.name)
                execute.assert_called_once()
                offered_tools = {item["function"]["name"] for item in completion.call_args_list[0].args[1]}
                self.assertIn("read_xlsx", offered_tools)
                self.assertNotIn("write_xlsx", offered_tools)

                workbook.write_bytes(b"changed after chat opened")
                self.assertEqual(first.get(response.json["workbook_url"]).status_code, 409)
                with patch("app.web.llm_configured", return_value=True), patch(
                    "app.operator.report_chat.chat_completion"
                ) as blocked_completion:
                    changed = first.post(
                        f"/api/report/{procedure}/chat",
                        json={"chat_id": response.json["report_chat_id"], "message": "Повтори ответ"},
                    )
                self.assertEqual(changed.status_code, 409)
                self.assertEqual(changed.json["error"], "workbook_changed")
                blocked_completion.assert_not_called()

                with second:
                    denied = second.post(
                        f"/api/report/{procedure}/chat",
                        json={"chat_id": response.json["report_chat_id"], "message": "Расскажи о закупке"},
                    )
                self.assertEqual(denied.status_code, 404)

    def test_follow_up_chat_is_omitted_when_final_workbook_is_unavailable(self):
        app = create_app()
        app.config.update(TESTING=True)
        with app.test_client() as client:
            page = client.get("/agent")
            session_id = re.search(rb'window\.AGENT_SESSION = "([0-9a-f]{32})"', page.data).group(1).decode()
            procedure = "COM12345678902"
            with patch("app.web.run_turn", return_value={"reply": "Файл не готов", "review": {}, "messages": []}):
                response = client.post(
                    "/api/agent/chat",
                    json={"session_id": session_id, "message": "Разбери закупку", "form": {"procedure": procedure}},
                )
            self.assertEqual(response.status_code, 200)
            self.assertNotIn("report_chat_id", response.json)

    def test_completed_workbook_explains_when_source_folders_prevent_follow_up_chat(self):
        app = create_app()
        app.config.update(TESTING=True)
        with tempfile.TemporaryDirectory() as tmp, app.test_client() as client:
            root = Path(tmp) / "procedure"
            output = root / "output"
            output.mkdir(parents=True)
            workbook = output / "Свод_COM12345678903.xlsx"
            workbook.write_bytes(b"current workbook")
            page = client.get("/agent")
            session_id = re.search(rb'window\.AGENT_SESSION = "([0-9a-f]{32})"', page.data).group(1).decode()
            session = get_session(session_id)
            session.context.update({"docs": "", "bids": ""})
            procedure = "COM12345678903"
            with patch("app.web.run_turn", return_value={
                "reply": "Свод готов", "review": {"ready": True, "workbook_sha256": hashlib.sha256(workbook.read_bytes()).hexdigest()},
                "messages": [], "workbook_path": str(workbook),
            }), patch("app.web.procedure_dir", return_value=root):
                response = client.post(
                    "/api/agent/chat",
                    json={"session_id": session_id, "message": "Разбери закупку", "form": {"procedure": procedure}},
                )
            self.assertEqual(response.status_code, 200)
            self.assertNotIn("report_chat_id", response.json)
            self.assertIn("не удалось проверить обе исходные папки docs и bids", response.json["report_chat_unavailable"])

    def test_main_page_contains_the_post_run_follow_up_dialog(self):
        app = create_app()
        app.config.update(TESTING=True)
        response = app.test_client().get("/")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b'id="report-chat-dialog"', response.data)
        self.assertIn(b'id="agent-usage-summary"', response.data)
        self.assertIn(b"usage-summary.js", response.data)
        self.assertIn(b'id="report-chat-form"', response.data)
        self.assertIn(b"report-chat.js", response.data)

    def test_procedure_download_is_private_to_creating_browser(self):
        app = create_app()
        app.config.update(TESTING=True)
        first, second = app.test_client(), app.test_client()
        with first:
            first.get("/agent")
            owner_id = app.session_interface.get_signing_serializer(app).loads(first.get_cookie("session").value)["agent_owner"]
            procedure = "COM12345678901"
            app.extensions["procedure_owners"][procedure] = owner_id
            with tempfile.TemporaryDirectory() as directory:
                procedure_root = Path(directory) / procedure
                output = procedure_root / "output"
                output.mkdir(parents=True)
                (output / f"Свод_{procedure}.xlsx").write_bytes(b"workbook")
                with patch("app.web.procedure_dir", return_value=procedure_root):
                    response = first.get(f"/download/{procedure}/xlsx")
                    self.assertEqual(response.status_code, 200)
                    response.close()
                    self.assertEqual(second.get(f"/download/{procedure}/xlsx").status_code, 404)

    def test_service_owner_check_rejects_foreign_owner(self):
        session = create_session(owner_id="owner-a")
        self.assertIsNotNone(get_session(session.id, owner_id="owner-a"))
        self.assertIsNone(get_session(session.id, owner_id="owner-b"))


if __name__ == "__main__":
    unittest.main()

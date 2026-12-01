import hashlib
import json
import re
import shutil
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from app.operator.harness.runner import SiteAgentHarness
from app.web import create_app


def tool_call(name, args):
    return {"choices": [{"message": {
        "role": "assistant",
        "tool_calls": [{"id": name, "type": "function", "function": {
            "name": name, "arguments": json.dumps(args, ensure_ascii=False),
        }}],
    }}]}


class ProcurementRoundTripTests(unittest.TestCase):
    def test_one_source_folder_does_not_invoke_inbox_agent(self):
        with patch("app.operator.harness.runner.chat_completion") as completion:
            result = SiteAgentHarness([], {"docs": "docs"}, 41).run_turn("Разобрать")
        self.assertEqual(result.error, "missing_source_folder")
        completion.assert_not_called()

    def test_repeating_reads_redirects_model_to_a_draft_checkpoint(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            docs, bids = root / "docs", root / "bids"
            docs.mkdir()
            bids.mkdir()
            paths = [docs / "tender.txt", bids / "offer.txt"]
            for path in paths:
                path.write_text("Проверяемый текст", encoding="utf-8")
            tool_sets = []

            def completion(messages, tools):
                names = {tool["function"]["name"] for tool in tools}
                tool_sets.append(names)
                if names == {"write_xlsx"}:
                    return {"choices": [{"message": {"role": "assistant", "content": "Черновик не записан."}}]}
                calls = [tool_call("read_text", {"path": str(path)})["choices"][0]["message"]["tool_calls"][0]
                         for path in paths]
                for index, call in enumerate(calls):
                    call["id"] += str(index)
                return {"choices": [{"message": {"role": "assistant", "tool_calls": calls}}]}

            with (
                patch("app.operator.harness.runner.MAX_TOOL_ROUNDS", 5),
                patch("app.operator.harness.runner.chat_completion", side_effect=completion),
                patch("app.operator.harness.runner.execute_tool", side_effect=lambda _name, args, **_: json.dumps({
                    "path": args["path"], "truncated": False,
                })),
                patch("app.operator.harness.runner.build_review", return_value={"ready": False, "counts": {}}),
                patch("app.operator.harness.runner.save_review", return_value={"url": "/review", "html": "review.html"}),
            ):
                agent = SiteAgentHarness([], {"procedure": "COM12345678901", "docs": str(docs), "bids": str(bids)}, 41)
                agent.run_turn("Разобрать")
            self.assertIn("read_text", tool_sets[0])
            self.assertEqual(tool_sets[-1], {"write_xlsx"})
            self.assertTrue(agent.context["pending_read_progress"])

    def test_late_question_pauses_even_after_copy_and_answer_is_applied_before_release(self):
        procedure = "COM12345678901"
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            proc = root / "proc" / procedure
            output, docs, bids = (proc / name for name in ("output", "docs", "bids"))
            for folder in (output, docs, bids):
                folder.mkdir(parents=True)
            workbook = output / f"Свод_{procedure}.xlsx"
            copy = output / "Итог.xlsx"
            app = create_app()
            client, other = app.test_client(), app.test_client()
            page = client.get("/agent").data
            session_id = re.search(rb'window\.AGENT_SESSION = "([0-9a-f]{32})"', page).group(1).decode()
            form = {"procedure": procedure, "docs": str(docs), "bids": str(bids)}
            payload = {"session_id": session_id, "message": "Разбери закупку", "form": form}
            question = {"participant": "ООО М", "lot": "1", "question": "Учитывать аналог?", "source": "ТЗ, п. 2"}
            ready = {"ready": True, "blockers": []}

            def execute(name, args, context=None):
                path = Path(args["path"])
                if name == "write_xlsx":
                    book = Workbook()
                    book.active.title = "1. Ранжир"
                    book.active.append(["Участник", "Цена для оценки"])
                    book.active.append(["ООО М", "—"])
                    book.save(path)
                    book.close()
                    return json.dumps({"path": str(path), "audit": ready})
                if name == "copy_xlsx":
                    shutil.copyfile(args["source"], path)
                    return json.dumps({"path": str(path), "copied_from": args["source"], "bytes": path.stat().st_size})
                if name == "upsert_sheet":
                    book = load_workbook(path)
                    sheet = book.create_sheet(args["sheet"]["name"])
                    for row in args["sheet"]["rows"]:
                        sheet.append(row)
                    book.save(path)
                    book.close()
                    return json.dumps({"path": str(path), "audit": ready})
                return json.dumps({"path": str(path), "ready": True, "audit_ready": True})

            def review(**kwargs):
                return {"ready": True, "counts": {}, "checks": [],
                        "workbook_sha256": hashlib.sha256(Path(kwargs["workbook"]).read_bytes()).hexdigest()}

            outbound = [
                tool_call("write_xlsx", {"path": str(workbook)}),
                tool_call("copy_xlsx", {"path": str(copy), "source": str(workbook)}),
                tool_call("request_procurement_decisions", {"questions": [question]}),
            ]

            def completion(messages, tools):
                return outbound.pop(0)

            with (
                patch("app.operator.service.llm_configured", return_value=True),
                patch("app.operator.harness.runner.DATA_ROOT", root),
                patch("app.web.procedure_dir", return_value=proc),
                patch("app.operator.usage_ledger.DATA_ROOT", root),
                patch("app.operator.harness.runner.execute_tool", side_effect=execute),
                patch("app.operator.harness.runner.audit_workbook", return_value=ready),
                patch("app.operator.harness.runner._delivery_block", return_value=None),
                patch("app.operator.harness.runner.build_review", side_effect=review),
                patch("app.operator.harness.runner.save_review", return_value={"url": "/review", "html": "review.html"}),
                patch("app.operator.harness.runner.chat_completion", side_effect=completion) as model,
            ):
                paused = client.post("/api/agent/chat", json=payload).get_json()
                self.assertNotIn("workbook_url", paused)
                self.assertEqual(len(paused["decision_questions"]), 1)
                question_id = paused["decision_questions"][0]["id"]
                draft_url = paused["draft_url"]
                draft_data = client.get(draft_url).data
                self.assertEqual(other.get(draft_url).status_code, 404)
                self.assertEqual(client.get(draft_url + "?format=pptx").status_code, 404)

                same_job = client.post("/api/agent/chat", json={**payload, "form": {"procedure": procedure}}).get_json()
                self.assertEqual(same_job["decision_questions"][0]["id"], question_id)
                bad = client.post("/api/agent/chat", json={**payload, "decision_answers": {"stale": "Нет"}}).get_json()
                self.assertEqual(bad["error"], "invalid_decisions")
                self.assertEqual(model.call_count, 3)

                answer = "Не учитывать аналог"
                final_path = output / "Проверено.xlsx"
                outbound.extend([
                    tool_call("upsert_sheet", {"path": str(copy), "sheet": {
                        "name": "Вопросы закупщику",
                        "rows": [["ID", "Ответ закупщика", "Что изменено"], [question_id, answer, "Без ранга"]],
                    }}),
                    tool_call("copy_xlsx", {"path": str(final_path), "source": str(copy)}),
                    tool_call("complete_svod_review", {"path": str(final_path)}),
                ])
                final = client.post("/api/agent/chat", json={**payload, "decision_answers": {question_id: answer}}).get_json()
                tools_after_answer = {tool["function"]["name"] for tool in model.call_args_list[3].args[1]}
                self.assertNotIn("copy_xlsx", tools_after_answer)
                self.assertTrue(final["review"]["ready"])
                self.assertEqual(client.get(final["workbook_url"]).status_code, 200)
                self.assertEqual(client.get(final["presentation_url"]).status_code, 200)
                self.assertEqual(client.get(draft_url).data, draft_data)
                self.assertIn(final["workbook_url"], client.get("/").get_data(as_text=True))
                self.assertNotIn(final["workbook_url"], other.get("/").get_data(as_text=True))
                self.assertEqual(other.get(final["workbook_url"]).status_code, 404)

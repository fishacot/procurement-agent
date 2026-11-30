import json
import os
import re
import sqlite3
import tempfile
import unittest
from contextlib import closing
from pathlib import Path
from unittest.mock import patch

from app.operator.usage_ledger import record_current_usage, record_usage, usage_summary
from app.web import create_app


class UsageLedgerTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.patcher = patch("app.operator.usage_ledger.DATA_ROOT", self.root)
        self.patcher.start()
        self.addCleanup(self.patcher.stop)

    def test_usage_persists_by_browser_owner_and_channel_without_message_text(self):
        owner = "browser-owner-test-token-1234567890"
        other = "other-browser-test-token-1234567890"
        record_usage(
            owner_id=owner,
            channel="agent",
            provider="openai_compatible",
            model="test-model",
            usage={"prompt_tokens": 7, "completion_tokens": 5, "total_tokens": 12},
            llm_calls=2,
        )
        record_usage(
            owner_id=owner,
            channel="report_chat",
            provider="openai_compatible",
            model="test-model",
            usage={"total_tokens": 3},
            llm_calls=1,
        )
        record_usage(
            owner_id=owner,
            channel="agent",
            provider="cursor",
            model="test-model-2",
            usage={},
            llm_calls=1,
        )

        totals = usage_summary(owner_id=owner)
        self.assertEqual(totals["events"], 3)
        self.assertEqual(totals["llm_calls"], 4)
        self.assertEqual(totals["prompt_tokens"], 7)
        self.assertEqual(totals["completion_tokens"], 5)
        self.assertEqual(totals["total_tokens"], 15)
        self.assertEqual(totals["events_without_usage"], 1)
        self.assertEqual(
            {row["channel"]: row["llm_calls"] for row in totals["by_channel"]},
            {"agent": 3, "report_chat": 1},
        )
        self.assertEqual(usage_summary(owner_id=other)["total_tokens"], 0)

        db_path = self.root / "logs" / "llm_usage.sqlite3"
        raw_db = db_path.read_bytes()
        self.assertNotIn(b"private procurement question", raw_db)
        with closing(sqlite3.connect(db_path)) as connection:
            columns = {row[1] for row in connection.execute("PRAGMA table_info(usage_events)")}
        self.assertTrue({"owner_hash", "channel", "provider", "model", "total_tokens"}.issubset(columns))
        self.assertFalse({"message", "prompt", "response", "document_path", "procedure"} & columns)

    def test_api_counts_agent_turns_and_separates_browser_cookies(self):
        stable_secret = "stable-test-secret-" + "x" * 40
        with patch.dict(os.environ, {"FLASK_SECRET_KEY": stable_secret}):
            app = create_app()
            app.config.update(TESTING=True)
            first, second = app.test_client(), app.test_client()
            page = first.get("/agent")
            self.assertIn(b'id="agent-usage-summary"', page.data)
            self.assertIn(b"usage-summary.js", page.data)
            session_id = re.search(rb'window\.AGENT_SESSION = "([0-9a-f]{32})"', page.data).group(1).decode()
            def fake_run_turn(*_args, **_kwargs):
                record_current_usage({
                    "_used_model": "test-model",
                    "usage": {"prompt_tokens": 5, "completion_tokens": 3, "total_tokens": 8},
                })
                record_current_usage({
                    "_used_model": "test-model-fallback",
                    "usage": {"prompt_tokens": 4, "completion_tokens": 1, "total_tokens": 5},
                })
                return {
                    "reply": "Технический ответ",
                    "review": {},
                    "messages": [],
                    "usage": {"prompt_tokens": 9, "completion_tokens": 4, "total_tokens": 13},
                    "llm_calls": 2,
                    "model_used": "test-model",
                }

            with patch("app.web.run_turn", side_effect=fake_run_turn):
                response = first.post(
                    "/api/agent/chat",
                    json={"session_id": session_id, "message": "private procurement question", "form": {}},
                )
            original_cookie = first.get_cookie(app.config["SESSION_COOKIE_NAME"])
        self.assertEqual(response.status_code, 200)
        self.assertTrue(response.json["usage_persisted"])
        self.assertEqual(response.json["persistent_usage"]["total_tokens"], 13)

        with patch.dict(os.environ, {"FLASK_SECRET_KEY": stable_secret}):
            restarted_app = create_app()
        restarted_app.config.update(TESTING=True)
        restarted = restarted_app.test_client()
        self.assertIsNotNone(original_cookie)
        restarted.set_cookie(app.config["SESSION_COOKIE_NAME"], original_cookie.value)
        totals = restarted.get("/api/agent/usage")
        self.assertEqual(totals.status_code, 200)
        self.assertEqual(totals.json["llm_calls"], 2)
        self.assertEqual(
            {row["model"]: row["total_tokens"] for row in totals.json["by_model"]},
            {"test-model": 8, "test-model-fallback": 5},
        )
        self.assertEqual(totals.headers["Cache-Control"], "no-store")
        self.assertEqual(second.get("/api/agent/usage").json["total_tokens"], 0)
        self.assertNotIn("private procurement question", json.dumps(totals.json))


if __name__ == "__main__":
    unittest.main()

import unittest
import json
import hashlib
from pathlib import Path
from tempfile import TemporaryDirectory

from app.operator.cursor_llm import _compact_tools, messages_extend, unseen_messages
from app.operator.harness.runner import _copy_confirmed
from app.operator.mission import standing_order_block, user_mission_message
from app.operator.prompts import build_system_prompt
from app.operator.service import ChatSession, reset_session_if_new_procurement
from app.operator.tools import TOOL_DEFINITIONS


class MissionTests(unittest.TestCase):
    def test_cursor_followup_is_only_the_new_tail(self):
        previous = [{"role": "system", "content": "инструкция"}, {"role": "user", "content": "собери"}]
        grown = previous + [{"role": "tool", "content": "лист"}]
        self.assertTrue(messages_extend(previous, grown))
        self.assertFalse(messages_extend(previous, [{"role": "system", "content": "другая"}]))
        self.assertFalse(messages_extend(None, grown))

    def test_trimmed_history_does_not_resend_the_instruction(self):
        system = {"role": "system", "content": "инструкция"}
        older = {"role": "tool", "content": "старое чтение"}
        kept = {"role": "tool", "content": "ещё нужно"}
        added = {"role": "tool", "content": "новый лист"}
        seen = [json.dumps(system, ensure_ascii=False, sort_keys=True), json.dumps(older, ensure_ascii=False, sort_keys=True), json.dumps(kept, ensure_ascii=False, sort_keys=True)]
        window = [system, kept, added]
        fresh = unseen_messages(seen, window)
        self.assertEqual(fresh, [added])

    def test_tool_catalog_stays_short(self):
        text = _compact_tools(TOOL_DEFINITIONS)
        self.assertIn("write_xlsx", text)
        self.assertIn("audit_svod", text)
        self.assertLess(len(text), 12_000)
    def test_standing_order_with_form(self):
        block = standing_order_block(
            procedure="COM2025100500011",
            docs="C:\\docs",
            bids="C:\\bids",
            template="auto",
        )
        self.assertIn("Параметры текущего задания", block)
        self.assertIn("COM2025100500011", block)

    def test_user_mission_mentions_tools(self):
        msg = user_mission_message(
            procedure="COM21042600141",
            docs="D:\\inbox\\docs",
            bids="D:\\inbox\\bids",
            template="auto",
        )
        self.assertIn("новой закупки", msg)
        self.assertIn("docs: D:\\inbox\\docs", msg)
        self.assertIn("bids: D:\\inbox\\bids", msg)
        prompt = build_system_prompt()
        self.assertIn("copy_xlsx", prompt)
        self.assertIn("audit_svod", prompt)

    def test_new_folders_drop_previous_chat(self):
        session = ChatSession(
            id="sess",
            messages=[{"role": "user", "content": "старая закупка"}],
            context={"procedure": "COM00000000001", "docs": "C:\\old\\docs", "bids": "C:\\old\\bids", "last_job_id": "job-1"},
        )
        cleared = reset_session_if_new_procurement(
            session,
            {"procedure": "COM00000000002", "docs": "C:\\new\\docs", "bids": "C:\\new\\bids"},
        )
        self.assertTrue(cleared)
        self.assertEqual(session.messages, [])
        self.assertEqual(session.context, {})
        again = reset_session_if_new_procurement(
            session,
            {"procedure": "COM00000000002", "docs": "C:\\new\\docs", "bids": "C:\\new\\bids"},
        )
        self.assertFalse(again)

    def test_prompt_requires_confirmed_copy(self):
        text = build_system_prompt()
        self.assertIn("copy_offer_rates", text)
        self.assertIn("copy_xlsx", text)
        later = build_system_prompt(37)
        self.assertIn("русским финансовым форматом", later)
        self.assertIn("ЛОТ 1", later)

    def test_copy_confirmation_survives_resume_only_for_unchanged_bytes(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "Свод.xlsx"
            content = b"reviewed workbook"
            digest = hashlib.sha256(content).hexdigest()
            self.assertFalse(_copy_confirmed(str(path), digest))
            path.write_bytes(content)
            self.assertFalse(_copy_confirmed(str(path), None))
            self.assertTrue(_copy_confirmed(str(path), digest))
            path.write_bytes(b"edited workbook")
            self.assertFalse(_copy_confirmed(str(path), digest))


if __name__ == "__main__":
    unittest.main()

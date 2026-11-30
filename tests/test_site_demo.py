"""Интеграция: разбор демо только через API чата ИИ-оператора."""
import os
import unittest

from app.config import ROOT, data_root
from app.demo_fixture import DEMO_PROCEDURE, demo_form
from app.env_loader import load_dotenv
from app.operator import create_session, llm_configured, run_turn
from app.web import create_app


class SiteAgentOnlyDemoTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        load_dotenv()
        if demo_form() is None:
            raise unittest.SkipTest("Демо-фикстура не собрана: scripts/build_demo_fixture.py")

    def test_analyze_form_disabled(self) -> None:
        form = demo_form()
        assert form is not None
        app = create_app()
        with app.test_client() as client:
            response = client.post("/analyze", data=form)
            self.assertEqual(response.status_code, 400)
            self.assertIn(b"\xd0\x98\xd0\x98-\xd0\xbe\xd0\xbf\xd0\xb5\xd1\x80\xd0\xb0\xd1\x82\xd0\xbe\xd1\x80", response.data)

    @unittest.skipUnless(
        os.environ.get("RUN_LLM_INTEGRATION_TESTS") == "1",
        "Реальный LLM-прогон платный/внешний: задайте RUN_LLM_INTEGRATION_TESTS=1 явно.",
    )
    def test_run_via_agent_chat(self) -> None:
        if not llm_configured():
            self.skipTest("LLM-провайдер не настроен")
        form = demo_form()
        assert form is not None
        session = create_session()
        from app.operator.mission import user_mission_message

        message = user_mission_message(
            procedure=form["procedure"],
            docs=form["docs"],
            bids=form["bids"],
            template=form["template"],
        )
        result = run_turn(session.id, message, form_hint=form)
        self.assertEqual(result.get("engine"), "llm")
        self.assertTrue(result.get("tool_trace"), result.get("reply"))
        analysis = data_root() / "proc" / DEMO_PROCEDURE / "output" / "analysis.json"
        self.assertTrue(analysis.is_file(), "Оператор не собрал отчёт")


if __name__ == "__main__":
    unittest.main()

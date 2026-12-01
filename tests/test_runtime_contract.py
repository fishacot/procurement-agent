import os
import unittest
from unittest.mock import patch

from app.web import create_app


class RuntimeContractTest(unittest.TestCase):
    def test_health_is_public_and_minimal(self):
        with patch.dict(os.environ, {"AUTH_PROVIDER": "dev"}):
            app = create_app()
        response = app.test_client().get("/health")
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json, {"status": "ok"})
        self.assertNotIn("Set-Cookie", response.headers)

    def test_sso_never_falls_back_to_anonymous_dev(self):
        with patch.dict(os.environ, {"AUTH_PROVIDER": "sso"}):
            with self.assertRaisesRegex(RuntimeError, "AUTH_PROVIDER=sso"):
                create_app()

    def test_unrecognized_auth_profile_is_rejected(self):
        with patch.dict(os.environ, {"AUTH_PROVIDER": "typo"}):
            with self.assertRaisesRegex(RuntimeError, "AUTH_PROVIDER"):
                create_app()

    def test_preview_does_not_contact_model_catalog(self):
        with patch.dict(os.environ, {"AUTH_PROVIDER": "dev", "LLM_ENABLED": "0", "OPENAI_API_KEY": "synthetic"}):
            with patch("app.operator.model_catalog.urllib.request.urlopen") as network_call:
                response = create_app().test_client().get("/api/agent/config")
        self.assertEqual(response.status_code, 200)
        self.assertFalse(response.json["llm_ready"])
        self.assertEqual(response.json["models_available"], [])
        self.assertNotIn("synthetic", response.get_data(as_text=True))
        network_call.assert_not_called()

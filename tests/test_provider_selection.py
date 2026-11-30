import io
import json
import os
import unittest
import urllib.error
from unittest.mock import patch

from app.operator import llm
from app.operator.settings import active_model, active_provider, llm_configured, llm_provider, model_fallbacks, provider_configuration_error, provider_display_name, provider_is_remote, uses_cursor_provider
from app.web import create_app


class ProviderSelectionTests(unittest.TestCase):
    def test_model_keepalives_do_not_extend_the_request_deadline(self):
        with (
            patch.dict(os.environ, {"OPENAI_REQUEST_TIMEOUT_SECONDS": "10"}),
            patch.object(llm.urllib.request, "urlopen") as urlopen,
            patch.object(llm.time, "monotonic", side_effect=[0, 2, 7, 11]),
        ):
            response = urlopen.return_value.__enter__.return_value
            response.read1.return_value = b" "
            with self.assertRaises(TimeoutError):
                llm._request_with_key("test-key", b"{}", "https://example.invalid/v1/chat/completions")
        self.assertEqual(response.read1.call_count, 2)

    def test_empty_fallback_setting_uses_only_the_selected_model(self):
        env = {
            "OPENAI_MODEL": "openrouter/free",
            "OPENAI_MODEL_FALLBACKS": "",
        }
        with patch.dict(os.environ, env, clear=True):
            self.assertEqual(model_fallbacks(), ["openrouter/free"])

    def test_provider_display_name_identifies_test_service_without_url_secrets(self):
        env = {
            "LLM_PROVIDER": "openai_compatible",
            "OPENAI_BASE_URL": "https://user:password@generativelanguage.googleapis.com/v1beta/openai",
        }
        with patch.dict(os.environ, env, clear=True):
            self.assertEqual(provider_display_name(), "Gemini API")

    def test_provider_display_name_uses_hostname_for_local_api(self):
        env = {
            "LLM_PROVIDER": "openai_compatible",
            "OPENAI_BASE_URL": "http://127.0.0.1:11434/v1",
        }
        with patch.dict(os.environ, env, clear=True):
            self.assertEqual(provider_display_name(), "127.0.0.1")

    def test_provider_display_name_identifies_groq(self):
        env = {
            "LLM_PROVIDER": "openai_compatible",
            "OPENAI_BASE_URL": "https://api.groq.com/openai/v1",
        }
        with patch.dict(os.environ, env, clear=True):
            self.assertEqual(provider_display_name(), "Groq")

    def test_provider_is_remote_tracks_api_host(self):
        with patch.dict(os.environ, {
            "LLM_PROVIDER": "openai_compatible",
            "OPENAI_BASE_URL": "http://127.0.0.1:11434/v1",
        }, clear=True):
            self.assertFalse(provider_is_remote())
        with patch.dict(os.environ, {
            "LLM_PROVIDER": "openai_compatible",
            "OPENAI_BASE_URL": "https://generativelanguage.googleapis.com/v1beta/openai",
        }, clear=True):
            self.assertTrue(provider_is_remote())

    def test_main_page_shows_provider_route(self):
        env = {
            "LLM_PROVIDER": "openai_compatible",
            "OPENAI_API_KEY": "test-key",
            "OPENAI_BASE_URL": "https://openrouter.ai/api/v1",
            "OPENAI_MODEL": "openrouter/free",
        }
        app = create_app()
        app.config.update(TESTING=True)
        with patch.dict(os.environ, env, clear=True), patch("app.web.llm_configured", return_value=True):
            response = app.test_client().get("/")
        self.assertEqual(response.status_code, 200)
        self.assertIn("маршрут: <strong>OpenRouter</strong>".encode("utf-8"), response.data)
        self.assertIn("извлечённый текст закупочных документов".encode("utf-8"), response.data)

    def test_main_page_warns_about_remote_document_processing(self):
        env = {
            "LLM_PROVIDER": "openai_compatible",
            "OPENAI_API_KEY": "test-key",
            "OPENAI_BASE_URL": "https://generativelanguage.googleapis.com/v1beta/openai",
            "OPENAI_MODEL": "gemini-test-model",
        }
        app = create_app()
        app.config.update(TESTING=True)
        with patch.dict(os.environ, env, clear=True), patch("app.web.llm_configured", return_value=True):
            response = app.test_client().get("/")
        self.assertIn("этому провайдеру разрешено передавать эти данные".encode("utf-8"), response.data)

    def test_main_page_does_not_warn_about_loopback_model(self):
        env = {
            "LLM_PROVIDER": "openai_compatible",
            "OPENAI_API_KEY": "test-key",
            "OPENAI_BASE_URL": "http://127.0.0.1:11434/v1",
            "OPENAI_MODEL": "local-model",
        }
        app = create_app()
        app.config.update(TESTING=True)
        with patch.dict(os.environ, env, clear=True), patch("app.web.llm_configured", return_value=True):
            response = app.test_client().get("/")
        self.assertNotIn("этому провайдеру разрешено передавать эти данные".encode("utf-8"), response.data)

    def test_fullscreen_agent_warns_about_remote_document_processing(self):
        env = {
            "LLM_PROVIDER": "openai_compatible",
            "OPENAI_API_KEY": "test-key",
            "OPENAI_BASE_URL": "https://openrouter.ai/api/v1",
            "OPENAI_MODEL": "openrouter/free",
        }
        app = create_app()
        app.config.update(TESTING=True)
        with patch.dict(os.environ, env, clear=True), patch("app.web.llm_configured", return_value=True):
            response = app.test_client().get("/agent")
        self.assertIn("этому провайдеру разрешено передавать эти данные".encode("utf-8"), response.data)

    def test_explicit_openai_compatible_provider_overrides_cursor_key(self):
        env = {
            "LLM_PROVIDER": "openai_compatible",
            "CURSOR_API_KEY": "cursor-test-key",
            "CURSOR_MODEL": "cursor-model",
            "OPENAI_API_KEY": "gemini-test-key",
            "OPENAI_BASE_URL": "https://generativelanguage.googleapis.com/v1beta/openai",
            "OPENAI_MODEL": "gemini-test-model",
        }
        fake = {"choices": [{"message": {"content": "ok"}}]}
        with patch.dict(os.environ, env, clear=True), patch.object(llm, "is_known_model", return_value=True), patch.object(
            llm, "_request_with_key", return_value=json.dumps(fake)
        ) as request, patch.object(llm, "cursor_chat_completion") as cursor_call:
            self.assertEqual(llm_provider(), "openai_compatible")
            self.assertFalse(uses_cursor_provider())
            self.assertTrue(llm_configured())
            self.assertEqual(active_model(), "gemini-test-model")
            self.assertEqual(active_provider(), "openai_compatible")
            result = llm.chat_completion([{"role": "user", "content": "hello"}], None)
        self.assertEqual(result["choices"][0]["message"]["content"], "ok")
        self.assertEqual(request.call_args.args[0], "gemini-test-key")
        self.assertEqual(request.call_args.args[2], "https://generativelanguage.googleapis.com/v1beta/openai/chat/completions")
        cursor_call.assert_not_called()

    def test_openai_compatible_provider_preserves_tool_calls(self):
        env = {
            "LLM_PROVIDER": "openai_compatible",
            "OPENAI_API_KEY": "gemini-test-key",
            "OPENAI_BASE_URL": "https://generativelanguage.googleapis.com/v1beta/openai",
            "OPENAI_MODEL": "gemini-test-model",
        }
        tool = {
            "type": "function",
            "function": {
                "name": "probe_report_question",
                "description": "No-op compatibility probe",
                "parameters": {
                    "type": "object",
                    "properties": {"status": {"type": "string", "enum": ["OK"]}},
                    "required": ["status"],
                    "additionalProperties": False,
                },
            },
        }
        model_response = {
            "choices": [{"message": {
                "role": "assistant", "content": None,
                "tool_calls": [{
                    "id": "probe-call", "type": "function",
                    "function": {"name": "probe_report_question", "arguments": '{"status":"OK"}'},
                }],
            }}],
            "usage": {"prompt_tokens": 10, "completion_tokens": 4, "total_tokens": 14},
        }
        with patch.dict(os.environ, env, clear=True), patch.object(llm, "is_known_model", return_value=True), patch.object(
            llm, "_request_with_key", return_value=json.dumps(model_response)
        ) as request:
            result = llm.chat_completion([{"role": "user", "content": "Call the no-op probe with status OK."}], [tool])
        self.assertEqual(result["choices"][0]["message"]["tool_calls"][0]["function"]["name"], "probe_report_question")
        sent = json.loads(request.call_args.args[1].decode("utf-8"))
        self.assertEqual(sent["tool_choice"], "auto")
        self.assertEqual(sent["tools"], [tool])

    def test_openrouter_429_is_not_retried_against_daily_quota(self):
        env = {
            "LLM_PROVIDER": "openai_compatible",
            "OPENAI_API_KEY": "router-test-key",
            "OPENAI_BASE_URL": "https://openrouter.ai/api/v1",
            "OPENAI_MODEL": "openrouter/free",
            "OPENAI_MODEL_FALLBACKS": "",
        }
        rate_limit = urllib.error.HTTPError(
            "https://openrouter.ai/api/v1/chat/completions", 429, "rate limited", None,
            io.BytesIO(b'{"error":{"message":"daily limit reached"}}'),
        )
        with patch.dict(os.environ, env, clear=True), patch.object(llm, "is_known_model", return_value=True), patch.object(
            llm, "_request_with_key", side_effect=rate_limit
        ) as request, patch.object(llm.time, "sleep") as sleep:
            with self.assertRaises(llm.LlmError) as caught:
                llm.chat_completion([{"role": "user", "content": "hello"}], None)
        self.assertEqual(request.call_count, 1)
        sleep.assert_not_called()
        self.assertIn("OpenRouter", str(caught.exception))
        rate_limit.close()

    def test_other_provider_429_stops_retries_and_model_fallbacks(self):
        env = {
            "LLM_PROVIDER": "openai_compatible",
            "OPENAI_API_KEY": "gemini-test-key",
            "OPENAI_BASE_URL": "https://generativelanguage.googleapis.com/v1beta/openai",
            "OPENAI_MODEL": "gemini-primary",
            "OPENAI_MODEL_FALLBACKS": "gemini-backup",
        }
        rate_limit = urllib.error.HTTPError(
            "https://generativelanguage.googleapis.com/v1beta/openai/chat/completions",
            429,
            "rate limited",
            None,
            io.BytesIO(b'{"error":{"message":"quota exceeded"}}'),
        )
        with patch.dict(os.environ, env, clear=True), patch.object(llm, "is_known_model", return_value=True), patch.object(
            llm, "_request_with_key", side_effect=rate_limit
        ) as request, patch.object(llm.time, "sleep") as sleep:
            with self.assertRaises(llm.LlmError) as caught:
                llm.chat_completion([{"role": "user", "content": "hello"}], None)
        self.assertEqual(request.call_count, 1)
        sleep.assert_not_called()
        self.assertIn("Автоматические повторы и перебор моделей остановлены", str(caught.exception))
        rate_limit.close()

    def test_auto_preserves_cursor_first_behavior(self):
        env = {
            "CURSOR_API_KEY": "cursor-test-key",
            "CURSOR_MODEL": "cursor-model",
            "OPENAI_API_KEY": "openai-test-key",
        }
        with patch.dict(os.environ, env, clear=True):
            self.assertEqual(llm_provider(), "auto")
            self.assertTrue(uses_cursor_provider())
            self.assertTrue(llm_configured())
            self.assertEqual(active_model(), "cursor-model")
            self.assertEqual(active_provider(), "cursor")

    def test_explicit_cursor_does_not_mistake_api_key_for_cursor_key(self):
        with patch.dict(os.environ, {"LLM_PROVIDER": "cursor", "OPENAI_API_KEY": "openai-test-key"}, clear=True):
            self.assertTrue(uses_cursor_provider())
            self.assertFalse(llm_configured())

    def test_invalid_provider_does_not_silently_fall_back(self):
        env = {"LLM_PROVIDER": "gemini", "CURSOR_API_KEY": "cursor-test-key", "OPENAI_API_KEY": "openai-test-key"}
        with patch.dict(os.environ, env, clear=True):
            self.assertEqual(llm_provider(), "gemini")
            self.assertIsNotNone(provider_configuration_error())
            self.assertFalse(llm_configured())
            self.assertEqual(active_provider(), "invalid")


if __name__ == "__main__":
    unittest.main()

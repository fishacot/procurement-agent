import contextlib
import importlib.util
import io
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from app.operator.settings import api_base, model_fallbacks


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "probe_openai_compatible_tools.py"
SPEC = importlib.util.spec_from_file_location("provider_tools_probe", SCRIPT)
assert SPEC is not None and SPEC.loader is not None
PROBE = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(PROBE)


class ProviderProbeTests(unittest.TestCase):
    def test_gemini_example_uses_only_the_free_model_profile(self):
        env_file = Path(__file__).resolve().parents[1] / ".env.probe.example"
        with PROBE._isolated_env_file(env_file):
            self.assertEqual(PROBE.llm_provider(), "openai_compatible")
            self.assertEqual(api_base(), "https://generativelanguage.googleapis.com/v1beta/openai")
            self.assertEqual(PROBE.active_model(), "gemini-3.8-flash")
            self.assertEqual(model_fallbacks(), ["gemini-3.8-flash"])

    def test_probe_rejects_example_placeholder_without_network_call(self):
        env_file = Path(__file__).resolve().parents[1] / ".env.probe.example"
        output = io.StringIO()
        with patch.object(PROBE, "chat_completion") as completion, contextlib.redirect_stdout(output):
            with PROBE._isolated_env_file(env_file):
                result = PROBE._run_probe()
        self.assertEqual(result, 2)
        self.assertIn("замените placeholder API-ключа", output.getvalue())
        completion.assert_not_called()

    def test_probe_refuses_fallback_keys_or_models_without_network_call(self):
        cases = [
            (["probe-key", "fallback-key"], ["gemini-3.8-flash"], "ровно один API-ключ"),
            (["probe-key"], ["gemini-3.8-flash", "paid-fallback"], "отключите fallback-модели"),
        ]
        for keys, models, expected in cases:
            with self.subTest(expected=expected):
                output = io.StringIO()
                with patch.object(PROBE, "llm_provider", return_value="openai_compatible"), \
                     patch.object(PROBE, "llm_configured", return_value=True), \
                     patch.object(PROBE, "api_keys", return_value=keys), \
                     patch.object(PROBE, "model_fallbacks", return_value=models), \
                     patch.object(PROBE, "chat_completion") as completion, \
                     contextlib.redirect_stdout(output):
                    result = PROBE._run_probe()
                self.assertEqual(result, 2)
                self.assertIn(expected, output.getvalue())
                completion.assert_not_called()

    def test_env_file_is_isolated_and_restored(self):
        with tempfile.TemporaryDirectory() as directory:
            env_file = Path(directory) / ".env.probe"
            env_file.write_text(
                "LLM_PROVIDER=openai_compatible\n"
                "OPENAI_API_KEY=probe-key\n"
                "OPENAI_BASE_URL=https://openrouter.ai/api/v1\n"
                "OPENAI_MODEL=openrouter/free\n"
                "OPENAI_MODEL_FALLBACKS=\n",
                encoding="utf-8",
            )
            with patch.dict(os.environ, {
                "LLM_PROVIDER": "cursor",
                "CURSOR_API_KEY": "main-site-key",
                "OPENAI_API_KEY": "main-api-key",
            }, clear=False):
                output = io.StringIO()
                with patch.object(PROBE, "_run_probe", side_effect=lambda: (
                    self.assertEqual(PROBE.llm_provider(), "openai_compatible"),
                    self.assertEqual(PROBE.active_model(), "openrouter/free"),
                    self.assertEqual(PROBE.api_keys(), ["probe-key"]),
                    0,
                )[-1]), contextlib.redirect_stdout(output):
                    result = PROBE.main(["--env-file", str(env_file)])
                self.assertEqual(result, 0)
                self.assertEqual(os.environ["LLM_PROVIDER"], "cursor")
                self.assertEqual(os.environ["CURSOR_API_KEY"], "main-site-key")
                self.assertEqual(os.environ["OPENAI_API_KEY"], "main-api-key")

    def test_probe_config_rejects_non_provider_variables_without_mutating_environment(self):
        with tempfile.TemporaryDirectory() as directory:
            env_file = Path(directory) / ".env.probe"
            env_file.write_text(
                "LLM_PROVIDER=openai_compatible\n"
                "OPENAI_API_KEY=probe-key\n"
                "FLASK_SECRET_KEY=must-not-be-loaded\n",
                encoding="utf-8",
            )
            with patch.dict(os.environ, {"LLM_PROVIDER": "cursor", "FLASK_SECRET_KEY": "main-secret"}, clear=False):
                with self.assertRaisesRegex(ValueError, "FLASK_SECRET_KEY"):
                    with PROBE._isolated_env_file(env_file):
                        self.fail("Небезопасный конфиг не должен загружаться")
                self.assertEqual(os.environ["LLM_PROVIDER"], "cursor")
                self.assertEqual(os.environ["FLASK_SECRET_KEY"], "main-secret")

    def test_env_file_must_exist_before_probe(self):
        output = io.StringIO()
        with contextlib.redirect_stdout(output), patch.object(PROBE, "_run_probe") as run_probe:
            result = PROBE.main(["--env-file", "missing-probe-config.env"])
        self.assertEqual(result, 2)
        self.assertIn("файл конфигурации не найден", output.getvalue())
        run_probe.assert_not_called()

    def test_probe_confirms_tool_call_without_executing_it(self):
        fake = {
            "choices": [{"message": {
                "tool_calls": [{
                    "id": "probe-call", "type": "function",
                    "function": {"name": "probe_report_question", "arguments": '{"status":"OK"}'},
                }],
            }}],
            "usage": {"total_tokens": 12},
            "_used_model": "test-model",
        }
        output = io.StringIO()
        with patch.object(PROBE, "llm_provider", return_value="openai_compatible"), patch.object(
            PROBE, "llm_configured", return_value=True
        ), patch.object(PROBE, "api_keys", return_value=["test-key"]), patch.object(
            PROBE, "model_fallbacks", return_value=["test-model"]
        ), patch.object(PROBE, "chat_completion", return_value=fake) as completion, patch.object(
            PROBE, "provider_display_name", return_value="OpenRouter"
        ), contextlib.redirect_stdout(output):
            result = PROBE.main()
        self.assertEqual(result, 0)
        self.assertIn("Проверка пройдена", output.getvalue())
        self.assertIn("Провайдер: OpenRouter", output.getvalue())
        self.assertNotIn("https://", output.getvalue())
        self.assertEqual(completion.call_args.args[1][0]["function"]["name"], "probe_report_question")

    def test_probe_refuses_to_use_another_provider(self):
        output = io.StringIO()
        with patch.object(PROBE, "llm_provider", return_value="auto"), contextlib.redirect_stdout(output):
            result = PROBE.main()
        self.assertEqual(result, 2)
        self.assertIn("LLM_PROVIDER=openai_compatible", output.getvalue())

    def test_probe_rejects_a_text_only_model_response(self):
        output = io.StringIO()
        with patch.object(PROBE, "llm_provider", return_value="openai_compatible"), patch.object(
            PROBE, "llm_configured", return_value=True
        ), patch.object(PROBE, "api_keys", return_value=["test-key"]), patch.object(
            PROBE, "model_fallbacks", return_value=["test-model"]
        ), patch.object(PROBE, "chat_completion", return_value={"choices": [{"message": {"content": "done"}}]}), contextlib.redirect_stdout(output):
            result = PROBE.main()
        self.assertEqual(result, 1)
        self.assertIn("не вернул ожидаемый вызов", output.getvalue())


if __name__ == "__main__":
    unittest.main()

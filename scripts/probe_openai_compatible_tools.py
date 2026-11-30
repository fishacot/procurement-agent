"""Check provider chat-completion and tool-call compatibility without procurement data."""
from __future__ import annotations

import argparse
import json
import os
import sys
from contextlib import contextmanager
from pathlib import Path
from typing import Iterator

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from app.operator.llm import LlmError, chat_completion
from app.env_loader import load_dotenv
from app.operator.settings import active_model, api_keys, llm_configured, llm_provider, model_fallbacks, provider_display_name


PROBE_TOOL = {
    "type": "function",
    "function": {
        "name": "probe_report_question",
        "description": "No-op tool used only to confirm API tool-call compatibility. Do not execute it.",
        "parameters": {
            "type": "object",
            "properties": {"status": {"type": "string", "enum": ["OK"]}},
            "required": ["status"],
            "additionalProperties": False,
        },
    },
}

_PROVIDER_ENV_KEYS = (
    "LLM_PROVIDER",
    "OPENAI_API_KEY",
    "OPENAI_API_KEY_FALLBACK",
    "OPENAI_BASE_URL",
    "OPENAI_MODEL",
    "OPENAI_MODEL_FALLBACKS",
    "PROCUREMENT_LLM_API_KEY",
    "PROCUREMENT_LLM_API_KEY_FALLBACK",
    "PROCUREMENT_LLM_BASE_URL",
    "PROCUREMENT_LLM_MODEL",
    "CURSOR_API_KEY",
    "CURSOR_MODEL",
    "CURSOR_EFFORT",
)


@contextmanager
def _isolated_env_file(path: Path) -> Iterator[None]:
    """Load allowlisted provider settings and restore the process environment exactly."""
    configured: dict[str, str] = {}
    for raw in path.read_text(encoding="utf-8-sig").splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        if line.startswith("export "):
            line = line[7:].strip()
        if "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        if key not in _PROVIDER_ENV_KEYS:
            raise ValueError(f"Недопустимая переменная в файле теста: {key}")
        configured[key] = value.strip().strip('"').strip("'")

    previous = {key: os.environ.get(key) for key in _PROVIDER_ENV_KEYS}
    for key in _PROVIDER_ENV_KEYS:
        os.environ.pop(key, None)
    try:
        os.environ.update(configured)
        yield
    finally:
        for key, value in previous.items():
            os.environ.pop(key, None)
            if value is not None:
                os.environ[key] = value


def _safe_error(message: str) -> str:
    for key in api_keys():
        if key:
            message = message.replace(key, "[API key redacted]")
    return message


def _has_placeholder_key() -> bool:
    markers = ("вставьте", "your_api_key", "replace_me", "placeholder", "sk-...")
    return any(marker in key.lower() for key in api_keys() for marker in markers)


def _run_probe() -> int:
    if llm_provider() != "openai_compatible":
        print("Не запускался: задайте LLM_PROVIDER=openai_compatible в файле конфигурации и повторите команду.")
        return 2
    if not llm_configured():
        print("Не запускался: задайте API-ключ, OPENAI_BASE_URL и OPENAI_MODEL в файле конфигурации.")
        return 2
    if _has_placeholder_key():
        print("Не запускался: замените placeholder API-ключа в файле конфигурации на рабочий тестовый ключ.")
        return 2
    if len(api_keys()) != 1:
        print("Не запускался: для изолированной пробы задайте ровно один API-ключ без ключей fallback.")
        return 2
    if len(model_fallbacks()) != 1:
        print("Не запускался: для изолированной пробы отключите fallback-модели и оставьте одну выбранную модель.")
        return 2

    messages = [
        {
            "role": "system",
            "content": "This is a harmless API compatibility check. Call the supplied no-op function exactly once with status=OK. Do not answer with prose and do not infer any external action.",
        },
        {"role": "user", "content": "Call the no-op probe tool now with status OK."},
    ]
    try:
        response = chat_completion(messages, [PROBE_TOOL])
    except LlmError as exc:
        print("Проверка не пройдена:", _safe_error(str(exc)))
        return 1

    choice = (response.get("choices") or [{}])[0]
    message = choice.get("message") or {}
    calls = message.get("tool_calls") or []
    valid = False
    for call in calls:
        function = call.get("function") or {}
        if function.get("name") != "probe_report_question":
            continue
        try:
            args = json.loads(function.get("arguments") or "{}")
        except json.JSONDecodeError:
            continue
        if args == {"status": "OK"}:
            valid = True
            break

    if not valid:
        print("Проверка не пройдена: API ответил, но не вернул ожидаемый вызов no-op инструмента.")
        return 1

    usage = response.get("usage") or {}
    print("Проверка пройдена: API вернул ожидаемый вызов инструмента; сам инструмент не исполнялся.")
    print(f"Провайдер: {provider_display_name()}; модель: {response.get('_used_model') or active_model()}.")
    total = usage.get("total_tokens")
    if isinstance(total, int):
        print(f"Токены проверки: {total}.")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Проверить tool calling без закупочных документов.")
    parser.add_argument(
        "--env-file",
        type=Path,
        help="Изолированный файл настройки провайдера; например .env.probe. Другие ключи LLM из окружения временно отключаются.",
    )
    args = parser.parse_args(argv if argv is not None else [])
    if args.env_file is None:
        load_dotenv()
        return _run_probe()
    if not args.env_file.is_file():
        print(f"Не запускался: файл конфигурации не найден: {args.env_file}")
        return 2
    try:
        with _isolated_env_file(args.env_file):
            return _run_probe()
    except (OSError, UnicodeError, ValueError) as exc:
        print("Не запускался: некорректный файл тестовой конфигурации.", _safe_error(str(exc)))
        return 2


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))

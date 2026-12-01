from __future__ import annotations

import ipaddress
import os
from pathlib import Path
from urllib.parse import urlsplit

from app.config import DATA_ROOT, HOST, PORT, ROOT

PROMPTS_DIR = ROOT / "docs" / "agent-prompts"
INBOX_ROOT = DATA_ROOT / "inbox"
DEFAULT_PROMPT_VERSION = 41
MAX_TOOL_ROUNDS = 48
MAX_TURN_SECONDS = 180
_LLM_PROVIDERS = {"auto", "cursor", "openai_compatible"}


def llm_provider() -> str:
    """Select the API route; auto preserves the historic Cursor-first behavior."""
    raw = (os.environ.get("LLM_PROVIDER") or "auto").strip().lower()
    return raw or "auto"


def provider_configuration_error() -> str | None:
    selected = llm_provider()
    if selected not in _LLM_PROVIDERS:
        return "LLM_PROVIDER должен быть auto, cursor или openai_compatible."
    return None


def uses_cursor_provider() -> bool:
    selected = llm_provider()
    return selected == "cursor" or (selected == "auto" and bool(cursor_api_key()))


def active_provider() -> str:
    if provider_configuration_error():
        return "invalid"
    return "cursor" if uses_cursor_provider() else "openai_compatible"


def provider_display_name() -> str:
    """Return a safe provider label without exposing URL credentials or paths."""
    provider = active_provider()
    if provider == "cursor":
        return "Cursor"
    if provider != "openai_compatible":
        return "не настроен"
    try:
        host = urlsplit(api_base()).hostname or "OpenAI-совместимый API"
    except ValueError:
        return "OpenAI-совместимый API"
    return {
        "generativelanguage.googleapis.com": "Gemini API",
        "openrouter.ai": "OpenRouter",
        "api.groq.com": "Groq",
        "api.openai.com": "OpenAI API",
    }.get(host, host)


def provider_is_remote() -> bool:
    """Whether procurement text is sent to a provider outside this machine."""
    if uses_cursor_provider():
        return True
    try:
        host = (urlsplit(api_base()).hostname or "").lower()
    except ValueError:
        return True
    if host == "localhost":
        return False
    try:
        return not ipaddress.ip_address(host).is_loopback
    except ValueError:
        return True


def llm_configured() -> bool:
    default = "0" if os.environ.get("AUTH_PROVIDER", "dev").strip().lower() == "sso" else "1"
    if os.environ.get("LLM_ENABLED", default) != "1":
        return False
    if provider_configuration_error():
        return False
    if uses_cursor_provider():
        return bool(cursor_api_key())
    if llm_provider() == "cursor":
        return False
    return bool(api_keys())


def cursor_api_key() -> str:
    return _clean_key(os.environ.get("CURSOR_API_KEY") or "")


def cursor_model() -> str:
    if llm_provider() == "cursor":
        return (os.environ.get("CURSOR_MODEL") or "grok-4.7").strip()
    return (os.environ.get("CURSOR_MODEL") or os.environ.get("OPENAI_MODEL") or "grok-4.7").strip()


def cursor_effort() -> str:
    raw = os.environ.get("CURSOR_EFFORT")
    if raw is None:
        return "medium"
    return raw.strip()


def _clean_key(raw: str) -> str:
    return (raw or "").strip().strip('"').strip("'")


def api_keys() -> list[str]:
    keys: list[str] = []
    for name in (
        "OPENAI_API_KEY",
        "PROCUREMENT_LLM_API_KEY",
        "OPENAI_API_KEY_FALLBACK",
        "PROCUREMENT_LLM_API_KEY_FALLBACK",
    ):
        val = _clean_key(os.environ.get(name) or "")
        if val and val not in keys:
            keys.append(val)
    return keys


def api_key() -> str:
    keys = api_keys()
    return keys[0] if keys else ""


def api_base() -> str:
    return (
        os.environ.get("OPENAI_BASE_URL")
        or os.environ.get("PROCUREMENT_LLM_BASE_URL")
        or "https://api.openai.com/v1"
    ).rstrip("/")


def active_model() -> str:
    """Модель, которой реально отвечает чат сайта."""
    if uses_cursor_provider():
        return cursor_model()
    return model_name()


def model_name() -> str:
    return (
        os.environ.get("OPENAI_MODEL")
        or os.environ.get("PROCUREMENT_LLM_MODEL")
        or "gpt-5.6-sol"
    )


def model_fallbacks() -> list[str]:
    # Основная из .env, затем рабочие запасные (проверено probe_tooken_models.py).
    raw = os.environ.get("OPENAI_MODEL_FALLBACKS")
    if raw is None:
        raw = "gpt-5.5,claude-fable-5-1,claude-sonnet-5-5"
    names = [model_name()]
    for part in raw.split(","):
        name = part.strip()
        if name and name not in names:
            names.append(name)
    return names


def site_base_url() -> str:
    return f"http://{HOST}:{PORT}"

from __future__ import annotations

import json
import hashlib
import threading
import time
import urllib.error
import urllib.request

from app.operator.settings import api_base, api_keys, cursor_api_key, cursor_model, provider_configuration_error, uses_cursor_provider

_CACHE: dict[str, tuple[list[str], float]] = {}
_LOCK = threading.Lock()
_TTL_SEC = 300


def _cache_key() -> str:
    if uses_cursor_provider():
        identity = cursor_api_key()
        return "cursor:" + cursor_model() + ":" + hashlib.sha256(identity.encode()).hexdigest()
    keys = api_keys()
    identity = keys[0] if keys else ""
    return api_base() + ":" + hashlib.sha256(identity.encode()).hexdigest()


def fetch_model_ids() -> list[str]:
    if provider_configuration_error():
        return []
    key = _cache_key()
    with _LOCK:
        cached = _CACHE.get(key)
        if cached and (time.time() - cached[1]) < _TTL_SEC:
            return list(cached[0])
    if uses_cursor_provider():
        api_key = cursor_api_key()
        if not api_key:
            return []
        try:
            from cursor_sdk import Cursor

            models = Cursor.models.list(api_key=api_key)
            ids = [str(model.id) for model in models if getattr(model, "id", None)]
        except Exception:
            return list(cached[0]) if cached else []
        with _LOCK:
            _CACHE[key] = (ids, time.time())
        return list(ids)
    keys = api_keys()
    if not keys:
        return []
    req = urllib.request.Request(
        f"{api_base()}/models",
        headers={
            "Authorization": f"Bearer {keys[0]}",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
            "Accept": "application/json",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except (urllib.error.URLError, urllib.error.HTTPError, json.JSONDecodeError):
        return list(cached[0]) if cached else []
    ids = [str(m.get("id")) for m in data.get("data", []) if m.get("id")]
    with _LOCK:
        _CACHE[key] = (ids, time.time())
    return list(ids)


def is_known_model(model: str) -> bool:
    if not model:
        return False
    catalog = fetch_model_ids()
    return model in catalog if catalog else True

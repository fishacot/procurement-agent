from __future__ import annotations

import json
import os
import time
import urllib.error
import urllib.request
from typing import Any
from urllib.parse import urlsplit

from app.operator.cursor_llm import CursorCallError, cursor_chat_completion
from app.operator.model_catalog import fetch_model_ids, is_known_model
from app.operator.settings import api_base, api_keys, model_fallbacks, uses_cursor_provider


class LlmError(Exception):
    """Ошибка вызова модели."""


def _request_with_key(key: str, payload: bytes, url: str) -> str:
    req = urllib.request.Request(
        url,
        data=payload,
        headers={
            "Authorization": f"Bearer {key}",
            "Content-Type": "application/json",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        },
        method="POST",
    )
    try:
        timeout = min(180, max(10, int(os.environ.get("OPENAI_REQUEST_TIMEOUT_SECONDS", "90"))))
    except ValueError:
        timeout = 90
    started = time.monotonic()
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        chunks = bytearray()
        while True:
            if time.monotonic() - started >= timeout:
                raise TimeoutError("Model response exceeded the request deadline")
            chunk = resp.read1(64 * 1024)
            if not chunk:
                return chunks.decode("utf-8")
            chunks.extend(chunk)
            if len(chunks) > 8 * 1024 * 1024:
                raise LlmError("Ответ модели превышает допустимый размер. Продолжите разбор небольшими шагами.")


def _parse_http_error(exc: urllib.error.HTTPError, model: str) -> str:
    detail = exc.read().decode("utf-8", errors="replace")
    err_type = ""
    message = detail[:500]
    retryable = False
    try:
        payload = json.loads(detail)
        err = payload.get("error") or {}
        if isinstance(err, dict):
            err_type = str(err.get("type") or err.get("code") or "")
            message = str(err.get("message") or err.get("title") or message)
            retryable = bool(err.get("retryable"))
    except json.JSONDecodeError:
        pass

    if err_type in {"model_not_found", "invalid_model"} or "model" in message.lower() and "not" in message.lower():
        known = fetch_model_ids()
        hint = f"Модель «{model}» не принята API."
        if known:
            hint += f" Доступные id: {', '.join(known[:8])}…"
        return hint

    if exc.code in {500, 502, 503}:
        return (
            f"Модель «{model}»: временная ошибка upstream ({exc.code}). "
            f"{message} "
            f"{'Повтор возможен.' if retryable else ''}"
        )

    if exc.code == 401:
        return f"{message} Проверьте OPENAI_API_KEY в .env."

    if exc.code == 429 and _is_openrouter():
        return (
            "HTTP 429: OpenRouter отклонил запрос по лимиту провайдера или бесплатной квоте. "
            "Автоповторы отключены, чтобы не расходовать дневной лимит; проверьте квоты и повторите позже. "
            f"Ответ API: {message}"
        )

    return f"HTTP {exc.code}: {message}"


def _is_openrouter() -> bool:
    try:
        host = (urlsplit(api_base()).hostname or "").lower()
    except ValueError:
        return False
    return host == "openrouter.ai" or host.endswith(".openrouter.ai")


def chat_completion(
    messages: list[dict[str, Any]],
    tools: list[dict] | None,
) -> dict[str, Any]:
    if uses_cursor_provider():
        try:
            return cursor_chat_completion(messages, tools)
        except CursorCallError as exc:
            raise LlmError(str(exc)) from exc

    keys = api_keys()
    if not keys:
        raise LlmError(
            "Не задан ключ API. Установите OPENAI_API_KEY в .env и перезапустите run.py."
        )

    url = f"{api_base()}/chat/completions"
    models = model_fallbacks()
    errors: list[str] = []

    for model in models:
        if not is_known_model(model):
            errors.append(f"«{model}» отсутствует в каталоге выбранного API — пропуск.")
            continue

        body: dict[str, Any] = {
            "model": model,
            "messages": messages,
            "temperature": 0.15,
        }
        if tools:
            body["tools"] = tools
            body["tool_choice"] = "auto"
        payload = json.dumps(body, ensure_ascii=False).encode("utf-8")

        for index, key in enumerate(keys):
            for attempt in range(8):
                try:
                    raw = _request_with_key(key, payload, url)
                    if not raw:
                        raise LlmError("API модели вернул пустой ответ. Повторите запрос в этой сессии.")
                    parsed = json.loads(raw)
                    choices = parsed.get("choices") if isinstance(parsed, dict) else None
                    if not isinstance(choices, list) or not choices or not isinstance(choices[0], dict):
                        raise LlmError("API модели не вернул ответ для чата. Состояние разбора можно продолжить.")
                    if not isinstance(choices[0].get("message"), dict):
                        raise LlmError("API модели вернул ответ без сообщения чата. Повторите запрос в этой сессии.")
                    parsed["_used_model"] = model
                    return parsed
                except urllib.error.HTTPError as exc:
                    if exc.code == 429:
                        hint = _parse_http_error(exc, model)
                        provider = "OpenRouter" if _is_openrouter() else "провайдер"
                        raise LlmError(
                            f"HTTP 429: {provider} ограничил частоту запросов или квоту. "
                            "Автоматические повторы и перебор моделей остановлены, чтобы не расходовать лимит. "
                            f"Проверьте квоту и повторите позже. Ответ API: {hint}"
                        ) from exc
                    hint = _parse_http_error(exc, model)
                    if exc.code == 401 and index < len(keys) - 1:
                        errors.append(hint)
                        break
                    if exc.code in {500, 502, 503} and attempt < 2:
                        time.sleep(1.5 * (attempt + 1))
                        continue
                    errors.append(hint)
                    break
                except urllib.error.URLError as exc:
                    if isinstance(exc.reason, TimeoutError):
                        raise LlmError("Модель не ответила вовремя. Продолжите разбор в этой сессии.") from exc
                    errors.append(f"Сеть ({model}): {exc.reason}")
                    break
                except TimeoutError as exc:
                    raise LlmError("Модель не ответила вовремя. Продолжите разбор в этой сессии.") from exc
                except ConnectionError as exc:
                    errors.append(f"Сеть ({model}): {type(exc).__name__}")
                    if attempt < 2:
                        time.sleep(1.5 * (attempt + 1))
                        continue
                    break
                except json.JSONDecodeError as exc:
                    raise LlmError("Некорректный JSON от API") from exc

    tail = " | ".join(errors[-4:]) if errors else "нет деталей"
    raise LlmError(
        "Не удалось получить ответ LLM. "
        "Проверьте выбранного провайдера, OPENAI_BASE_URL и точный ID модели в OPENAI_MODEL. "
        f"Сейчас пробовали: {', '.join(models)}. Ошибки: {tail}"
    )

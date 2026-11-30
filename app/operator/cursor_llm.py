"""Вызов Grok через ключ Cursor. Сайт по-прежнему сам крутит инструменты."""

from __future__ import annotations

import codecs
import json
import os
import re
import sys
import threading
import time
from pathlib import Path
from typing import Any

try:
    from cursor_sdk import (
        Agent,
        AgentOptions,
        Cursor,
        CursorAgentError,
        LocalAgentOptions,
        ModelParameterValue,
        ModelSelection,
        close_default_client,
    )
except ImportError:  # пакет докачивается отдельно, сайт без него не должен падать на импорте
    Agent = None  # type: ignore[misc, assignment]
    AgentOptions = None  # type: ignore[misc, assignment]
    Cursor = None  # type: ignore[misc, assignment]
    CursorAgentError = Exception  # type: ignore[misc, assignment]
    LocalAgentOptions = None  # type: ignore[misc, assignment]
    ModelParameterValue = None  # type: ignore[misc, assignment]
    ModelSelection = None  # type: ignore[misc, assignment]
    close_default_client = None  # type: ignore[misc, assignment]

from app.config import DATA_ROOT, ROOT
from app.operator.settings import cursor_api_key, cursor_effort, cursor_model


class CursorCallError(Exception):
    """Сбой вызова Cursor. llm.py показывает его как LlmError."""

_LOCK = threading.Lock()
_EFFORT_PARAM = ""
_KEY_RE = re.compile(r"crsr_[A-Za-z0-9]+")


def _install_windows_bridge_reader() -> None:
    """На Windows select() не читает канал процесса. Мост SDK из-за этого не стартует.

    После строки ready канал нужно читать и дальше: иначе буфер stderr заполняется,
    процесс моста блокируется на записи и CreateAgent висит до таймаута.
    """
    if sys.platform != "win32":
        return
    import cursor_sdk._bridge as bridge

    def _pump_stderr(process: Any, stderr_fd: int) -> None:
        log_path = DATA_ROOT / "_bridge_stderr.txt"
        decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
        pending = ""
        while True:
            try:
                chunk = os.read(stderr_fd, 8192)
            except BlockingIOError:
                if process.poll() is not None:
                    return
                time.sleep(0.05)
                continue
            except OSError:
                return
            if not chunk:
                return
            pending += decoder.decode(chunk)
            if "\n" not in pending:
                continue
            lines = pending.split("\n")
            pending = lines[-1]
            with log_path.open("a", encoding="utf-8") as handle:
                for line in lines[:-1]:
                    handle.write(_redact(line)[:2000] + "\n")

    def _read_discovery(process: Any, timeout: float) -> Any:
        if process.stderr is None:
            raise bridge.CursorSDKError("Bridge process stderr is unavailable")
        stderr_fd = process.stderr.fileno()
        os.set_blocking(stderr_fd, False)
        decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
        deadline = time.monotonic() + timeout
        stderr_lines: list[str] = []
        pending = ""

        def drain_available() -> Any:
            nonlocal pending
            while True:
                try:
                    chunk = os.read(stderr_fd, 8192)
                except BlockingIOError:
                    return None
                if not chunk:
                    final_text = decoder.decode(b"", final=True)
                    if final_text:
                        pending += final_text
                    if pending:
                        line = pending
                        pending = ""
                        stderr_lines.append(line)
                        return bridge.parse_discovery_line(line)
                    return None
                pending += decoder.decode(chunk)
                while "\n" in pending:
                    line, pending = pending.split("\n", 1)
                    line += "\n"
                    stderr_lines.append(line)
                    discovery = bridge.parse_discovery_line(line)
                    if discovery is not None:
                        return discovery

        while time.monotonic() < deadline:
            discovery = drain_available()
            if discovery is not None:
                threading.Thread(
                    target=_pump_stderr,
                    args=(process, stderr_fd),
                    name="cursor-bridge-stderr",
                    daemon=True,
                ).start()
                return discovery
            exit_code = process.poll()
            if exit_code is not None:
                discovery = drain_available()
                if discovery is not None:
                    return discovery
                raise bridge.CursorSDKError(
                    f"Bridge exited before discovery with status {exit_code}: "
                    + "".join(stderr_lines)
                    + pending
                )
            time.sleep(0.05)
        raise bridge.CursorSDKError(
            "Timed out waiting for bridge discovery: " + "".join(stderr_lines)[-2000:]
        )

    bridge._read_discovery = _read_discovery


_install_windows_bridge_reader()


def _redact(text: str) -> str:
    return _KEY_RE.sub("crsr_…", text)


def _effort_params() -> list[ModelParameterValue]:
    global _EFFORT_PARAM
    effort = cursor_effort()
    model_id = cursor_model()
    if not effort:
        return []
    if _EFFORT_PARAM:
        return [ModelParameterValue(id=_EFFORT_PARAM, value=effort)]
    models = Cursor.models.list(api_key=cursor_api_key())
    chosen = next((item for item in models if item.id == model_id), None)
    if chosen is None:
        raise CursorCallError(f"Модель «{model_id}» нет в каталоге ключа Cursor.")
    for param in getattr(chosen, "parameters", ()) or ():
        values = {getattr(entry, "value", "") for entry in getattr(param, "values", ()) or ()}
        if effort in values:
            _EFFORT_PARAM = str(param.id)
            return [ModelParameterValue(id=_EFFORT_PARAM, value=effort)]
    raise CursorCallError(
        f"У модели «{model_id}» нет параметра со значением «{effort}». "
        "Проверьте CURSOR_EFFORT."
    )


def _compact_tools(tools: list[dict] | None) -> str:
    """Короткий перечень инструментов. Полная JSON-схема раздувала каждый новый запуск агента."""
    lines: list[str] = []
    for tool in tools or []:
        function = tool.get("function") if isinstance(tool.get("function"), dict) else tool
        if not isinstance(function, dict):
            continue
        name = str(function.get("name") or "")
        description = " ".join(str(function.get("description") or "").split())
        params = function.get("parameters") if isinstance(function.get("parameters"), dict) else {}
        props = params.get("properties") if isinstance(params.get("properties"), dict) else {}
        required = set(params.get("required") or [])
        bits: list[str] = []
        for key, spec in props.items():
            if not isinstance(spec, dict):
                bits.append(str(key))
                continue
            kind = str(spec.get("type") or "any")
            items = spec.get("items") if isinstance(spec.get("items"), dict) else {}
            nested = items.get("properties") if isinstance(items.get("properties"), dict) else {}
            if nested:
                kind = "array[" + ",".join(str(item) for item in nested) + "]"
            extra = spec.get("description") or ""
            if isinstance(extra, str) and extra.strip():
                extra = " " + " ".join(extra.split())[:120]
            else:
                extra = ""
            mark = "*" if key in required else ""
            bits.append(f"{key}{mark}:{kind}{extra}")
        lines.append(f"- {name}({'; '.join(bits)}) — {description}")
    return "\n".join(lines)


def _prompt(messages: list[dict[str, Any]], tools: list[dict] | None) -> str:
    dialogue = json.dumps(messages, ensure_ascii=False)
    tool_text = _compact_tools(tools)
    return (
        "Ты языковая модель оператора закупки. Сайт сам выполнит инструменты. "
        "Файлы не открывай и команды не запускай.\n"
        "Ответь одним JSON-объектом и ничем больше:\n"
        '{"content": "текст или null", "tool_calls": ['
        '{"id": "call_1", "type": "function", "function": '
        '{"name": "имя", "arguments": "строка JSON"}}]}\n'
        "Если нужен инструмент, content=null и заполни tool_calls. "
        "arguments — строка, не объект. Если инструмент не нужен, tool_calls=[].\n"
        f"Инструменты:\n{tool_text}\n"
        f"Диалог:\n{dialogue}"
    )


def _extract_object(text: str) -> dict[str, Any]:
    raw = text.strip()
    fenced = re.search(r"```(?:json)?\s*(\{.*\})\s*```", raw, flags=re.DOTALL)
    if fenced:
        raw = fenced.group(1)
    start = raw.find("{")
    end = raw.rfind("}")
    if start >= 0 and end > start:
        raw = raw[start : end + 1]
    parsed = json.loads(raw)
    if not isinstance(parsed, dict):
        raise json.JSONDecodeError("не объект", raw, 0)
    return parsed


def _message_from_text(text: str) -> dict[str, Any]:
    try:
        payload = _extract_object(text)
    except json.JSONDecodeError:
        return {"role": "assistant", "content": text.strip()}
    content = payload.get("content")
    message: dict[str, Any] = {
        "role": "assistant",
        "content": None if content in (None, "null") else str(content),
    }
    calls = payload.get("tool_calls") or []
    if not isinstance(calls, list) or not calls:
        message["content"] = message["content"] or ""
        return message
    normalized: list[dict[str, Any]] = []
    for index, call in enumerate(calls, start=1):
        if not isinstance(call, dict):
            continue
        function = call.get("function") if isinstance(call.get("function"), dict) else {}
        name = str(function.get("name") or call.get("name") or "")
        arguments = function.get("arguments", call.get("arguments", "{}"))
        if not isinstance(arguments, str):
            arguments = json.dumps(arguments, ensure_ascii=False)
        if not name:
            continue
        normalized.append(
            {
                "id": str(call.get("id") or f"call_{index}"),
                "type": "function",
                "function": {"name": name, "arguments": arguments},
            }
        )
    if normalized:
        message["tool_calls"] = normalized
    else:
        message["content"] = message["content"] or ""
    return message


_LIVE: Any = None
_LIVE_MESSAGES: list[dict[str, Any]] | None = None
_LIVE_SIG: str | None = None
_LIVE_FPS: list[str] = []


def messages_extend(previous: list[dict[str, Any]] | None, current: list[dict[str, Any]]) -> bool:
    """True, если current — тот же диалог плюс новые сообщения в конце."""
    if not previous or len(current) <= len(previous):
        return False
    return current[: len(previous)] == previous


def _fingerprint(message: dict[str, Any]) -> str:
    return json.dumps(message, ensure_ascii=False, sort_keys=True)


def unseen_messages(seen: list[str], current: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Сообщения, которых агент ещё не получал. Обрезка истории старые не возвращает в запрос."""
    pool: dict[str, int] = {}
    for fingerprint in seen:
        pool[fingerprint] = pool.get(fingerprint, 0) + 1
    fresh: list[dict[str, Any]] = []
    for message in current:
        fingerprint = _fingerprint(message)
        left = pool.get(fingerprint, 0)
        if left > 0:
            pool[fingerprint] = left - 1
            continue
        fresh.append(message)
    return fresh


def _close_live() -> None:
    global _LIVE, _LIVE_MESSAGES, _LIVE_SIG, _LIVE_FPS
    agent = _LIVE
    _LIVE = None
    _LIVE_MESSAGES = None
    _LIVE_SIG = None
    _LIVE_FPS = []
    if agent is not None:
        try:
            agent.close()
        except Exception:
            pass
    if close_default_client is not None:
        try:
            close_default_client()
        except Exception:
            pass


def _signature(tools: list[dict] | None) -> str:
    return (
        cursor_model()
        + "\0"
        + cursor_effort()
        + "\0"
        + json.dumps(tools or [], ensure_ascii=False, sort_keys=True)
    )


def _delta_prompt(delta: list[dict[str, Any]]) -> str:
    return (
        "Продолжение того же диалога. Ниже только новые сообщения. "
        "Ответь одним JSON-объектом прежнего вида: "
        '{"content": "текст или null", "tool_calls": [{"id": "call_1", "name": "имя", "arguments": {}}]}.\n'
        + json.dumps(delta, ensure_ascii=False)
    )


def _usage(result: Any) -> dict[str, int]:
    usage = getattr(result, "usage", None)
    if usage is None:
        return {}
    prompt = int(getattr(usage, "input_tokens", 0) or 0) + int(getattr(usage, "cache_read_tokens", 0) or 0)
    completion = int(getattr(usage, "output_tokens", 0) or 0)
    return {
        "prompt_tokens": prompt,
        "completion_tokens": completion,
        "total_tokens": prompt + completion,
    }


def _send_kept(key: str, model: Any, work: Path, messages: list[dict[str, Any]], tools: list[dict] | None) -> Any:
    """Один локальный агент на диалог. Следующий шаг шлёт только новые сообщения, даже если историю обрезали."""
    global _LIVE, _LIVE_MESSAGES, _LIVE_SIG, _LIVE_FPS
    sig = _signature(tools)
    seen = list(_LIVE_FPS)
    fresh = unseen_messages(seen, messages)
    carried = False
    pool: dict[str, int] = {}
    for fingerprint in seen:
        pool[fingerprint] = pool.get(fingerprint, 0) + 1
    for message in messages:
        if message.get("role") == "system":
            continue
        fingerprint = _fingerprint(message)
        left = pool.get(fingerprint, 0)
        if left > 0:
            carried = True
            break
    same_agent = (
        _LIVE is not None
        and _LIVE_SIG == sig
        and carried
        and not any(message.get("role") == "system" for message in fresh)
    )
    if same_agent:
        agent = _LIVE
        prompt = _delta_prompt(fresh)
    else:
        _close_live()
        try:
            agent = Agent.create(
                AgentOptions(
                    api_key=key,
                    model=model,
                    local=LocalAgentOptions(cwd=work),
                    tools=[],
                )
            )
        except Exception:
            _close_live()
            raise
        prompt = _prompt(messages, tools)
    try:
        result = agent.send(prompt).wait()
    except Exception:
        if agent is not _LIVE:
            try:
                agent.close()
            except Exception:
                pass
        _close_live()
        raise
    if getattr(result, "status", "") != "finished":
        if agent is not _LIVE:
            try:
                agent.close()
            except Exception:
                pass
        _close_live()
        try:
            agent = Agent.create(
                AgentOptions(
                    api_key=key,
                    model=model,
                    local=LocalAgentOptions(cwd=work),
                    tools=[],
                )
            )
            result = agent.send(_prompt(messages, tools)).wait()
        except Exception:
            _close_live()
            raise
        if getattr(result, "status", "") != "finished":
            try:
                agent.close()
            except Exception:
                pass
            _close_live()
            detail = _redact(str(getattr(result, "result", "") or getattr(result, "status", "")))
            raise CursorCallError(f"Cursor не закончил ответ: {detail}")
    _LIVE = agent
    _LIVE_MESSAGES = list(messages)
    _LIVE_SIG = sig
    _LIVE_FPS = [_fingerprint(message) for message in messages]
    return result


def cursor_chat_completion(
    messages: list[dict[str, Any]],
    tools: list[dict] | None,
) -> dict[str, Any]:
    if Agent is None or ModelSelection is None or LocalAgentOptions is None or AgentOptions is None:
        raise CursorCallError("Пакет cursor-sdk ещё не установлен. Повторите запуск после установки.")
    key = cursor_api_key()
    if not key:
        raise CursorCallError("Не задан CURSOR_API_KEY в .env.")
    work = DATA_ROOT / "_cursor_cwd"
    work.mkdir(parents=True, exist_ok=True)
    try:
        model = ModelSelection(id=cursor_model(), params=_effort_params())
        with _LOCK:
            try:
                result = _send_kept(key, model, work, messages, tools)
            except CursorCallError:
                raise
            except Exception:
                _close_live()
                raise
    except CursorCallError:
        raise
    except CursorAgentError as exc:
        raise CursorCallError(_redact(str(exc))) from exc
    except Exception as exc:
        raise CursorCallError(_redact(f"Cursor: {exc}")) from exc
    text = str(getattr(result, "result", "") or "")
    return {
        "choices": [{"message": _message_from_text(text)}],
        "usage": _usage(result),
        "_used_model": f"{cursor_model()} {cursor_effort()}".strip(),
    }

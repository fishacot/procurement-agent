from __future__ import annotations

import threading
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from app.operator.harness import SiteAgentHarness
from app.operator.mission import paths_from_message
from app.operator.procurement_decisions import accept_answers
from app.operator.quality_review import _fingerprint
from app.operator.settings import DEFAULT_PROMPT_VERSION, llm_configured

_LOCK = threading.Lock()


@dataclass
class ChatSession:
    id: str
    owner_id: str | None = None
    prompt_version: int = DEFAULT_PROMPT_VERSION
    messages: list[dict[str, Any]] = field(default_factory=list)
    context: dict[str, Any] = field(default_factory=dict)
    usage_total: dict[str, int] = field(default_factory=dict)
    restricted_sources: bool = False
    turn_lock: Any = field(default_factory=threading.Lock, repr=False)


_SESSIONS: dict[str, ChatSession] = {}


def create_session(
    prompt_version: int | None = None, *, owner_id: str | None = None, restricted_sources: bool = False,
) -> ChatSession:
    ver = prompt_version if prompt_version is not None else DEFAULT_PROMPT_VERSION
    session = ChatSession(id=uuid.uuid4().hex, owner_id=owner_id, prompt_version=ver, restricted_sources=restricted_sources)
    with _LOCK:
        _SESSIONS[session.id] = session
    return session


def get_session(session_id: str, *, owner_id: str | None = None) -> ChatSession | None:
    with _LOCK:
        session = _SESSIONS.get(session_id)
        if session is None or (owner_id is not None and session.owner_id != owner_id):
            return None
        return session


def _job_key(data: dict | None) -> tuple[str, str, str]:
    src = data or {}

    def norm(key: str) -> str:
        return (src.get(key) or "").strip().replace("/", "\\").casefold()

    return (norm("procedure"), norm("docs"), norm("bids"))


def reset_session_if_new_procurement(session: ChatSession, form_hint: dict | None) -> bool:
    """Новые папки — новая закупка. История чата и выводы прошлого разбора не переносятся."""
    updates = {key: value for key, value in (form_hint or {}).items() if value and value.strip()}
    new_key = _job_key({**session.context, **updates})
    if not any(new_key):
        return False
    old_key = _job_key(session.context)
    if not any(old_key) or new_key == old_key:
        return False
    session.messages.clear()
    session.context.clear()
    session.usage_total.clear()
    return True


def public_messages(session: ChatSession) -> list[dict[str, str]]:
    rows: list[dict[str, str]] = []
    for msg in session.messages:
        role = msg.get("role")
        if role == "system":
            continue
        if role == "tool":
            continue
        if role == "assistant":
            content = msg.get("content") or ""
            if not content and msg.get("tool_calls"):
                names = [tc.get("function", {}).get("name", "?") for tc in msg["tool_calls"]]
                content = f"[вызов инструментов: {', '.join(names)}]"
            rows.append({"role": "assistant", "content": content})
        elif role == "user":
            rows.append({"role": "user", "content": msg.get("content") or ""})
    return rows


def run_turn(
    session_id: str,
    user_text: str,
    *,
    form_hint: dict[str, str] | None = None,
    decision_answers: dict | None = None,
) -> dict[str, Any]:
    session = get_session(session_id)
    if session is None:
        return {"error": "session_not_found", "reply": "", "messages": []}
    if not session.turn_lock.acquire(blocking=False):
        return {"error": "turn_busy", "reply": "Этот сеанс уже обрабатывает запрос."}
    try:
        return _run_turn(session, user_text, form_hint, decision_answers)
    finally:
        session.turn_lock.release()


def _run_turn(
    session: ChatSession, user_text: str, form_hint: dict[str, str] | None, decision_answers: dict | None,
) -> dict[str, Any]:
    text = (user_text or "").strip()
    if not text:
        return {"error": "empty_message", "reply": "Введите сообщение.", "messages": public_messages(session)}

    if not llm_configured():
        return {
            "error": "llm_required",
            "reply": (
                "ИИ-оператор не настроен: задайте OPENAI_API_KEY в .env и перезапустите run.bat. "
                "Разбор закупок на этом сайте возможен только через чат оператора (LLM + инструменты)."
            ),
            "engine": "disabled",
            "messages": public_messages(session),
        }

    effective_form_hint = dict(form_hint or {})
    if not session.restricted_sources:
        effective_form_hint.update(paths_from_message(text))
    # A stale answer submission must not reset or alter the active procurement.
    if decision_answers is not None and any(_job_key(effective_form_hint)):
        if _job_key({**session.context, **{k: v for k, v in effective_form_hint.items() if v}}) != _job_key(session.context):
            return {"error": "stale_draft", "reply": "Параметры закупки изменились. Восстановите параметры черновика."}
    old_job = _job_key(session.context)
    submitted_job = _job_key(effective_form_hint)
    if all(not submitted or not previous or submitted == previous for submitted, previous in zip(submitted_job, old_job)):
        for key in ("procedure", "docs", "bids", "template"):
            if not effective_form_hint.get(key) and session.context.get(key):
                effective_form_hint[key] = session.context[key]
    reset_session_if_new_procurement(session, effective_form_hint)
    if text.startswith("Выполни полный разбор новой закупки") and decision_answers is None:
        session.context.pop("procurement_questions", None)
        session.context.pop("procurement_answers", None)
        session.context.pop("procurement_answer_sources", None)
        session.context.pop("procurement_draft_digest", None)
        session.messages.clear()
    questions = session.context.get("procurement_questions") or []
    if decision_answers is not None:
        try:
            answers = accept_answers(questions, decision_answers)
        except ValueError as exc:
            return {"error": "invalid_decisions", "reply": str(exc), "decision_questions": questions}
        sources = [_fingerprint(Path(session.context[key])) if session.context.get(key) else None for key in ("docs", "bids")]
        draft = session.context.get("pending_svod_path")
        saved_digest = session.context.get("procurement_draft_digest")
        if (not all(sources) or sources != session.context.get("pending_source_fingerprints") or not draft or not saved_digest
                or _fingerprint(Path(draft)) != saved_digest):
            return {"error": "stale_draft", "reply": "Исходники или черновик изменились. Запустите новый разбор."}
        session.context.pop("procurement_questions", None)
        session.context.setdefault("procurement_answers", []).extend(answers)
        session.context["procurement_answer_sources"] = sources
    elif questions:
        return {
            "reply": "Разбор приостановлен. Можно скачать черновик или ответить на вопросы в форме.",
            "decision_questions": questions, "draft_path": session.context.get("pending_svod_path"),
        }
    harness = SiteAgentHarness(
        session.messages,
        dict(session.context),
        session.prompt_version,
        restricted_sources=session.restricted_sources,
    )
    result = harness.run_turn(text, effective_form_hint)
    with _LOCK:
        session.messages[:] = harness.messages
        session.context.pop("pending_svod_path", None)
        session.context.pop("pending_copy_path", None)
        session.context.pop("pending_copy_digest", None)
        session.context.pop("pending_review_digest", None)
        session.context.pop("pending_self_review", None)
        session.context.pop("pending_independent_review", None)
        session.context.pop("pending_read_progress", None)
        session.context.pop("pending_source_fingerprints", None)
        session.context.pop("pending_targeted_edit", None)
        session.context.update(harness.context)
        for key in ("prompt_tokens", "completion_tokens", "total_tokens"):
            value = result.usage.get(key)
            if isinstance(value, int) and value >= 0:
                session.usage_total[key] = session.usage_total.get(key, 0) + value
        if effective_form_hint:
            for key in ("procedure", "docs", "bids", "template"):
                val = (effective_form_hint.get(key) or "").strip()
                if val:
                    session.context[key] = val
    return {
        "reply": result.reply,
        "tool_trace": result.tool_trace,
        "engine": result.engine,
        "model_used": result.model_used,
        "usage": result.usage,
        "session_usage": dict(session.usage_total),
        "llm_calls": result.llm_calls,
        "tool_log": result.tool_log,
        "timings": result.timings,
        "review": result.review,
        "resume_available": bool(session.context.get("pending_svod_path") or session.context.get("pending_read_progress")),
        "decision_questions": session.context.get("procurement_questions") or [],
        "draft_path": result.draft_path,
        "workbook_path": result.workbook_path,
        "error": result.error,
        "prompt_version": session.prompt_version,
        "messages": public_messages(session),
    }

"""Durable, privacy-minimized LLM usage accounting for one local browser owner."""
from __future__ import annotations

import hashlib
import sqlite3
import threading
import uuid
from contextlib import closing, contextmanager
from contextvars import ContextVar, Token
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from app.config import DATA_ROOT


_LOCK = threading.Lock()
_CHANNELS = {"agent", "report_chat"}
_USAGE_FIELDS = ("prompt_tokens", "completion_tokens", "total_tokens")
_CURRENT_TRACKER: ContextVar["UsageTracker | None"] = ContextVar("usage_tracker", default=None)


class UsageLedgerError(Exception):
    """Usage records could not be stored or read."""


def _database_path() -> Path:
    return DATA_ROOT / "logs" / "llm_usage.sqlite3"


def _connect() -> sqlite3.Connection:
    path = _database_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(path, timeout=15)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA busy_timeout = 15000")
    connection.execute(
        """CREATE TABLE IF NOT EXISTS usage_events (
            event_id TEXT PRIMARY KEY,
            owner_hash TEXT NOT NULL,
            channel TEXT NOT NULL,
            provider TEXT NOT NULL,
            model TEXT NOT NULL,
            created_at TEXT NOT NULL,
            prompt_tokens INTEGER NOT NULL,
            completion_tokens INTEGER NOT NULL,
            total_tokens INTEGER NOT NULL,
            llm_calls INTEGER NOT NULL,
            usage_reported INTEGER NOT NULL
        )"""
    )
    connection.execute(
        "CREATE INDEX IF NOT EXISTS idx_usage_events_owner ON usage_events(owner_hash, created_at)"
    )
    return connection


def _count(value: object) -> int:
    return value if isinstance(value, int) and not isinstance(value, bool) and value >= 0 else 0


def _owner_hash(owner_id: str) -> str:
    owner = (owner_id or "").strip()
    if len(owner) < 32:
        raise UsageLedgerError("Invalid browser owner.")
    return hashlib.sha256(owner.encode("utf-8")).hexdigest()


def record_usage(
    *,
    owner_id: str,
    channel: str,
    provider: str,
    model: str,
    usage: dict[str, Any] | None,
    llm_calls: int,
) -> bool | None:
    """Persist one model-response event, never its text or paths."""
    if channel not in _CHANNELS:
        raise UsageLedgerError("Invalid usage channel.")
    calls = _count(llm_calls)
    values = usage if isinstance(usage, dict) else {}
    reported = any(
        key in values and isinstance(values[key], int) and not isinstance(values[key], bool) and values[key] >= 0
        for key in _USAGE_FIELDS
    )
    prompt = _count(values.get("prompt_tokens"))
    completion = _count(values.get("completion_tokens"))
    total = max(_count(values.get("total_tokens")), prompt + completion)
    if calls == 0 and total == 0:
        return None
    try:
        owner_hash = _owner_hash(owner_id)
        event = (
            uuid.uuid4().hex,
            owner_hash,
            channel,
            (provider or "unknown")[:80],
            (model or "unknown")[:160],
            datetime.now(timezone.utc).isoformat(timespec="seconds"),
            prompt,
            completion,
            total,
            calls,
            int(reported),
        )
        with _LOCK, closing(_connect()) as connection:
            with connection:
                connection.execute(
                    """INSERT INTO usage_events
                       (event_id, owner_hash, channel, provider, model, created_at,
                        prompt_tokens, completion_tokens, total_tokens, llm_calls, usage_reported)
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    event,
                )
        return True
    except (OSError, sqlite3.Error, ValueError) as exc:
        raise UsageLedgerError("Usage database operation failed.") from exc


class UsageTracker:
    """Request-local record of model replies written to the durable ledger."""

    def __init__(self, owner_id: str, channel: str):
        if channel not in _CHANNELS:
            raise UsageLedgerError("Invalid usage channel.")
        self.owner_id = owner_id
        self.channel = channel
        self.observed_events = 0
        self.persisted_events = 0
        self.failed_events = 0

    def record_response(self, response: dict[str, Any]) -> None:
        if not isinstance(response, dict):
            return
        self.observed_events += 1
        from app.operator.settings import active_provider

        try:
            saved = record_usage(
                owner_id=self.owner_id,
                channel=self.channel,
                provider=active_provider(),
                model=response.get("_used_model") or "unknown",
                usage=response.get("usage"),
                llm_calls=1,
            )
        except UsageLedgerError:
            self.failed_events += 1
            return
        if saved:
            self.persisted_events += 1


@contextmanager
def track_usage(owner_id: str, channel: str):
    tracker = UsageTracker(owner_id, channel)
    token: Token[UsageTracker | None] = _CURRENT_TRACKER.set(tracker)
    try:
        yield tracker
    finally:
        _CURRENT_TRACKER.reset(token)


def record_current_usage(response: dict[str, Any]) -> None:
    tracker = _CURRENT_TRACKER.get()
    if tracker is not None:
        tracker.record_response(response)


def finalize_usage(tracker: UsageTracker) -> tuple[dict[str, Any] | None, bool | None]:
    """Read the owner's updated total after a request; flag any failed event writes."""
    if not tracker.observed_events:
        return None, None
    summary = usage_summary(owner_id=tracker.owner_id) if tracker.persisted_events else None
    if summary is not None:
        summary["recorded_events_this_request"] = tracker.persisted_events
        summary["failed_event_writes_this_request"] = tracker.failed_events
    return summary, tracker.failed_events == 0 and tracker.persisted_events == tracker.observed_events


def usage_summary(*, owner_id: str) -> dict[str, Any]:
    """Return aggregate counts for this browser cookie only."""
    try:
        owner_hash = _owner_hash(owner_id)
        with _LOCK, closing(_connect()) as connection:
            row = connection.execute(
                """SELECT COUNT(*) AS events,
                          COALESCE(SUM(llm_calls), 0) AS llm_calls,
                          COALESCE(SUM(prompt_tokens), 0) AS prompt_tokens,
                          COALESCE(SUM(completion_tokens), 0) AS completion_tokens,
                          COALESCE(SUM(total_tokens), 0) AS total_tokens,
                          COALESCE(SUM(CASE WHEN usage_reported = 0 THEN 1 ELSE 0 END), 0) AS events_without_usage,
                          MAX(created_at) AS last_recorded_at
                   FROM usage_events WHERE owner_hash = ?""",
                (owner_hash,),
            ).fetchone()
            by_channel = connection.execute(
                """SELECT channel, COALESCE(SUM(llm_calls), 0) AS llm_calls,
                          COALESCE(SUM(total_tokens), 0) AS total_tokens
                   FROM usage_events WHERE owner_hash = ? GROUP BY channel ORDER BY channel""",
                (owner_hash,),
            ).fetchall()
            by_model = connection.execute(
                """SELECT provider, model, COALESCE(SUM(llm_calls), 0) AS llm_calls,
                          COALESCE(SUM(prompt_tokens), 0) AS prompt_tokens,
                          COALESCE(SUM(completion_tokens), 0) AS completion_tokens,
                          COALESCE(SUM(total_tokens), 0) AS total_tokens
                   FROM usage_events WHERE owner_hash = ? GROUP BY provider, model
                   ORDER BY provider, model""",
                (owner_hash,),
            ).fetchall()
        return {
            "events": int(row["events"]),
            "llm_calls": int(row["llm_calls"]),
            "prompt_tokens": int(row["prompt_tokens"]),
            "completion_tokens": int(row["completion_tokens"]),
            "total_tokens": int(row["total_tokens"]),
            "events_without_usage": int(row["events_without_usage"]),
            "last_recorded_at": row["last_recorded_at"],
            "by_channel": [dict(item) for item in by_channel],
            "by_model": [dict(item) for item in by_model],
        }
    except (OSError, sqlite3.Error, ValueError) as exc:
        raise UsageLedgerError("Usage database operation failed.") from exc

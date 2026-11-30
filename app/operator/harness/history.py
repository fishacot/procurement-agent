from __future__ import annotations

import re
from typing import Any

MAX_HISTORY_MESSAGES = 16
MAX_TOOL_RESULT_CHARS = 12_000

_CONTROL_KEYS = (
    "truncated",
    "cols_truncated",
    "next_offset",
    "next_start",
    "next_start_row",
    "shown",
    "error",
)


def _tool_group_end(rest: list[dict[str, Any]], index: int) -> int:
    """Индекс сообщения перед целой группой assistant+tool, которая кончается на index."""
    if rest[index].get("role") != "tool":
        return index - 1
    cursor = index
    while cursor >= 0 and rest[cursor].get("role") == "tool":
        cursor -= 1
    if cursor >= 0 and rest[cursor].get("role") == "assistant" and rest[cursor].get("tool_calls"):
        return cursor - 1
    return index


def trim_messages(messages: list[dict[str, Any]]) -> list[dict[str, Any]]:
    system = [m for m in messages if m.get("role") == "system"]
    rest = [m for m in messages if m.get("role") != "system"]
    if len(rest) <= MAX_HISTORY_MESSAGES:
        return system + rest
    start = len(rest) - MAX_HISTORY_MESSAGES
    while start > 0 and rest[start].get("role") == "tool":
        start -= 1
    if start < len(rest) and rest[start].get("role") == "tool":
        start = _tool_group_end(rest, start) + 1
        while start < len(rest) and rest[start].get("role") == "tool":
            start += 1
    return system + rest[start:]


def _control_tail(content: str) -> str:
    """Keep paging flags even when the middle of a long tool result is cut."""
    found: list[str] = []
    for key in _CONTROL_KEYS:
        match = re.search(rf'"{key}"\s*:\s*("[^"]*"|true|false|null|-?\d+(?:\.\d+)?)', content)
        if match:
            found.append(f'"{key}": {match.group(1)}')
    if found:
        return "{" + ", ".join(found) + "}"
    return content[-1_200:]


def truncate_tool_content(content: str) -> str:
    if len(content) <= MAX_TOOL_RESULT_CHARS:
        return content
    marker = "\n… [середина обрезана harness; truncated и смещение сохранены в хвосте]\n"
    tail = _control_tail(content)
    head_budget = MAX_TOOL_RESULT_CHARS - len(marker) - len(tail)
    if head_budget < 1_000:
        tail = tail[:1_500]
        head_budget = MAX_TOOL_RESULT_CHARS - len(marker) - len(tail)
    return content[:head_budget] + marker + tail

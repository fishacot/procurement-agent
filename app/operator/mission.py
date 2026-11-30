from __future__ import annotations

import re


_PATH_LABEL = re.compile(r"^\s*(?:папка\s+)?(docs|bids|документация|заявки)\s*[:=]\s*(.+?)\s*$", re.IGNORECASE)


def paths_from_message(text: str) -> dict[str, str]:
    """Extract explicitly labelled source directories from chat text, if both are present."""
    found: dict[str, str] = {}
    for line in (text or "").splitlines():
        match = _PATH_LABEL.match(line)
        if not match:
            continue
        label = match.group(1).casefold()
        value = match.group(2).strip().strip("`\"'")
        if value and value.casefold() not in {"(укажи в форме слева)", "не заданы", "—"}:
            found["docs" if label in {"docs", "документация"} else "bids"] = value
    return found if "docs" in found and "bids" in found else {}

def standing_order_block(
    *,
    procedure: str | None,
    docs: str | None,
    bids: str | None,
    template: str,
) -> str:
    """Короткое динамическое поручение; правила качества находятся в выбранном системном промпте."""
    lines = [
        "## Параметры текущего задания",
        f"- COM: {procedure or 'не указан'}",
        f"- docs: {docs or 'не заданы'}",
        f"- bids: {bids or 'не заданы'}",
        f"- template: {template or 'auto'}",
    ]
    if docs and bids:
        lines.append("- Режим: прямой разбор этих двух папок; это источники только для текущей закупки.")
    elif procedure:
        lines.append("- Режим: проверить входные папки inbox этой процедуры и использовать фоновой разбор сайта.")
    return "\n".join(lines)


def user_mission_message(
    *,
    procedure: str | None,
    docs: str | None,
    bids: str | None,
    template: str,
) -> str:
    """Короткое сообщение кнопки; полный порядок работы задаёт единый system prompt."""
    return (
        "Выполни полный разбор новой закупки по текущим параметрам формы.\n"
        f"Процедура: {procedure or 'не указана'}\n"
        f"docs: {docs or 'не заданы'}\n"
        f"bids: {bids or 'не заданы'}\n"
        f"template: {template or 'auto'}"
    )

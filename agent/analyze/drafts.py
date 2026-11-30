from __future__ import annotations

from agent.analyze.models import Draft, Participant
from agent.format_ru import plural


def build_drafts(procedure: str, subject: str, participants: list[Participant]) -> list[Draft]:
    drafts: list[Draft] = []
    for participant in participants:
        gaps = list(participant.missing_docs)
        gaps.extend(participant.unsigned)
        gaps.extend(participant.empty_fields)
        failed = [
            f"Блок-фактор {item.number}: {item.factor}"
            for item in participant.checks
            if item.complies != "ДА" and item.presented != "ДА"
        ]
        if not gaps and not failed:
            continue
        lines = [
            f"Участнику: {participant.name}",
            f"Процедура: {procedure}",
            f"Предмет: {subject or '—'}",
            "",
            "Уважаемые коллеги!",
            "",
            "По результатам предварительного просмотра локальной копии заявки "
            "не хватает сведений или документов:",
        ]
        missing = gaps + failed
        for item in missing:
            lines.append(f"— {item}")
        lines.extend(
            [
                "",
                "Просим направить недостающие документы в составе заявки.",
                "",
                "Это черновик. Агент ничего не отправляет на площадку и участнику.",
                "Письмо можно скопировать и при необходимости отправить самостоятельно.",
            ]
        )
        title = (
            f"Запрос документов ({len(missing)} "
            f"{plural(len(missing), 'пункт', 'пункта', 'пунктов')})"
        )
        drafts.append(
            Draft(
                participant=participant.name,
                subject=title,
                body="\n".join(lines),
                missing=missing,
            )
        )
    return drafts

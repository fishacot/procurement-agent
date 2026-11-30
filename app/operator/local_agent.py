from __future__ import annotations

import json
import re
import time
from typing import Any

from agent.storage import InputError, normalize_procedure
from app.operator.settings import INBOX_ROOT, site_base_url
from app.operator.tools import execute_tool

_COM_RE = re.compile(r"\b(COM\d{11,13})\b", re.IGNORECASE)
_PATH_RE = re.compile(
    r'(?:"([^"]+)"|\'([^\']+)\'|([A-Za-z]:\\[^\s<>"|]+))',
)
_ZIP_RE = re.compile(r'([A-Za-z]:\\[^\s]+\.zip)', re.IGNORECASE)
_JOB_RE = re.compile(r"\b([0-9a-f]{12})\b")


def _extract_com(text: str) -> str | None:
    match = _COM_RE.search(text)
    if not match:
        return None
    try:
        return normalize_procedure(match.group(1))
    except InputError:
        return None


def _extract_paths(text: str) -> list[str]:
    paths: list[str] = []
    for m in _PATH_RE.finditer(text):
        part = m.group(1) or m.group(2) or m.group(3)
        if part and part not in paths:
            paths.append(part.strip())
    return paths


def _inbox_paths(procedure: str) -> tuple[str, str]:
    base = INBOX_ROOT / procedure
    return str(base / "docs"), str(base / "bids")


def _poll_job(job_id: str, timeout_sec: int = 300) -> dict[str, Any]:
    deadline = time.time() + timeout_sec
    last: dict[str, Any] = {}
    while time.time() < deadline:
        raw = execute_tool("get_job_status", {"job_id": job_id, "log_tail": 8})
        last = json.loads(raw)
        status = last.get("status")
        if status in {"done", "error"}:
            return last
        time.sleep(2)
    last["status"] = "timeout"
    return last


def _format_summary(data: dict[str, Any]) -> str:
    if data.get("error"):
        return str(data["error"])
    lines = [
        f"Процедура {data.get('procedure')}, шаблон: {data.get('template')}.",
        f"Предмет: {data.get('subject') or '—'}. НМЦ: {data.get('nmc') or '—'}.",
        f"Победитель: {data.get('winner') or 'не определён'}.",
        f"Отчёт: {data.get('report_url')}",
        "",
        "| Участник | Цена | БФ | Ранг |",
        "|----------|------|-----|------|",
    ]
    for p in data.get("participants") or []:
        bf = "ДА" if p.get("bf_ok") else "НЕТ"
        lines.append(
            f"| {p.get('name') or '—'} | {p.get('price_vat') or '—'} | {bf} | {p.get('rank') or '—'} |"
        )
    return "\n".join(lines)


def run_local_turn(user_text: str, context: dict[str, Any]) -> tuple[str, list[str], dict[str, Any]]:
    """Встроенный оператор без внешней LLM: инструменты + правила MOEX v3."""
    text = (user_text or "").strip()
    lowered = text.lower()
    tool_trace: list[str] = []
    com = _extract_com(text) or context.get("procedure")
    paths = _extract_paths(text)

    if com:
        context["procedure"] = com

    if "список" in lowered and "процедур" in lowered:
        tool_trace.append("list_procedures")
        data = json.loads(execute_tool("list_procedures", {}))
        rows = data.get("procedures") or []
        if not rows:
            return "В хранилище пока нет разобранных процедур.", tool_trace, context
        lines = ["Готовые отчёты:"]
        for row in rows:
            mark = "✓" if row.get("has_report") else "…"
            lines.append(f"  {mark} {row.get('procedure')}")
        return "\n".join(lines), tool_trace, context

    if com and ("inbox" in lowered or "провер" in lowered or "готов" in lowered):
        tool_trace.append("check_inbox")
        data = json.loads(execute_tool("check_inbox", {"procedure": com}))
        docs = data.get("docs") or {}
        bids = data.get("bids") or {}
        parts = bids.get("participant_folders") or []
        return (
            f"Inbox для {com}:\n"
            f"  docs: {docs.get('files', 0)} файлов ({docs.get('path')})\n"
            f"  bids: {bids.get('files', 0)} файлов, участников-папок: {len(parts)}\n"
            + (f"  Папки: {', '.join(parts[:6])}" if parts else "  Участники не найдены — проверьте распаковку zip.")
        ), tool_trace, context

    zip_match = _ZIP_RE.search(text)
    if zip_match and com and ("распак" in lowered or ".zip" in lowered):
        tool_trace.append("unpack_bids_zip")
        raw = execute_tool(
            "unpack_bids_zip",
            {"procedure": com, "zip_path": zip_match.group(1)},
        )
        data = json.loads(raw)
        if data.get("error"):
            return data["error"], tool_trace, context
        context["bids"] = data.get("dest")
        return (
            f"Распаковано {data.get('extracted_files')} файлов в {data.get('dest')}.\n"
            f"Папки участников: {len(data.get('participant_folders') or [])}."
        ), tool_trace, context

    if com and ("сводк" in lowered or "отчёт" in lowered or "отчет" in lowered or "итог" in lowered):
        tool_trace.append("get_procedure_summary")
        data = json.loads(execute_tool("get_procedure_summary", {"procedure": com}))
        return _format_summary(data), tool_trace, context

    job_match = _JOB_RE.search(text)
    if job_match and ("статус" in lowered or "задач" in lowered or "job" in lowered):
        tool_trace.append("get_job_status")
        data = json.loads(execute_tool("get_job_status", {"job_id": job_match.group(1), "log_tail": 15}))
        if data.get("error"):
            return data["error"], tool_trace, context
        tail = "\n".join(data.get("log_tail") or [])
        return (
            f"Задача {data.get('id')}: {data.get('status')}.\n"
            + (f"Ошибка: {data.get('error')}\n" if data.get("error") else "")
            + (f"Отчёт: {data.get('report_url')}\n" if data.get("report_url") else "")
            + (f"Лог:\n{tail}" if tail else "")
        ), tool_trace, context

    run_words = ("разбор", "разобра", "запуст", "оцен", "прогон", "анализ")
    if com and any(w in lowered for w in run_words):
        docs = context.get("docs") or ""
        bids = context.get("bids") or ""
        if len(paths) >= 2:
            docs, bids = paths[0], paths[1]
            context["docs"], context["bids"] = docs, bids
        elif len(paths) == 1:
            if "док" in lowered or "docs" in lowered:
                docs = paths[0]
                context["docs"] = docs
            else:
                bids = paths[0]
                context["bids"] = bids
        if not docs or not bids:
            inbox_docs, inbox_bids = _inbox_paths(com)
            docs = docs or inbox_docs
            bids = bids or inbox_bids
        tool_trace.append("start_procedure_analysis")
        raw = execute_tool(
            "start_procedure_analysis",
            {
                "procedure": com,
                "docs": docs,
                "bids": bids,
                "template": "auto",
            },
        )
        data = json.loads(raw)
        if data.get("error"):
            return (
                f"{data['error']}\nУкажите в сообщении два пути (документация и заявки) "
                f"или положите файлы в {INBOX_ROOT / com}."
            ), tool_trace, context
        job_id = data.get("job_id") or ""
        context["last_job_id"] = job_id
        tool_trace.append("get_job_status(poll)")
        final = _poll_job(job_id)
        if final.get("status") == "done":
            tool_trace.append("get_procedure_summary")
            summary = json.loads(
                execute_tool("get_procedure_summary", {"procedure": com})
            )
            return (
                f"Разбор завершён. Страница задачи: {data.get('job_page')}\n"
                f"Отчёт: {site_base_url()}/report/{com}\n\n"
                + _format_summary(summary)
            ), tool_trace, context
        if final.get("status") == "error":
            return f"Разбор остановился: {final.get('error')}", tool_trace, context
        return (
            f"Задача {job_id} ещё выполняется. Спросите «статус {job_id}» или откройте {data.get('job_page')}."
        ), tool_trace, context

    if com:
        inbox_docs, inbox_bids = _inbox_paths(com)
        return (
            f"Процедура {com}. Могу:\n"
                f"• «проверь inbox» — папки во входящем хранилище сайта: {INBOX_ROOT}\n"
            f"• «распакуй C:\\…\\заявки.zip» — заявки в inbox\n"
            f"• «запусти разбор» — docs: {inbox_docs}, bids: {inbox_bids}\n"
            f"• «сводка» — краткий отчёт, если уже готов\n"
            "Пути из формы слева подхватываются, если написать «разбор» без путей."
        ), tool_trace, context

    return (
        "Укажите номер COM и задачу. Примеры:\n"
        "• COM21042600141 проверь inbox\n"
        "• COM21042600141 распакуй C:\\Downloads\\лот.zip\n"
        "• COM21042600141 запусти разбор\n"
        "• список процедур"
    ), tool_trace, context

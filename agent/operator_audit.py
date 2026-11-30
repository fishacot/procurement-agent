"""Лёгкий аудит analysis.json для оператора сайта (без полного verify Excel)."""
from __future__ import annotations

from typing import Any


def audit_analysis(data: dict[str, Any]) -> dict[str, Any]:
    issues: list[str] = []
    warnings: list[str] = []
    participants = data.get("participants") or []
    docs = data.get("docs") or {}
    winner = data.get("winner")

    if not participants:
        issues.append("В отчёте нет участников — проверьте папку заявок и распаковку zip.")

    subject = (docs.get("subject") or "").strip()
    if subject and len(subject) < 12:
        warnings.append(f"Короткий предмет закупки в JSON: «{subject}» — возможно, взяли не то ТЗ.")
    if "бланк" in subject.lower() or "firm" in subject.lower():
        warnings.append("Предмет похож на фирменный бланк — сверьте с извещением/ТЗ в docs.")

    passed_bf = [
        p
        for p in participants
        if p.get("bf_ok") and (p.get("dumping") or "").upper() != "ДА"
    ]
    with_price = [p for p in participants if p.get("price") is not None or p.get("final_price") is not None]

    if participants and not with_price:
        issues.append("Ни у одного участника не извлечена цена с НДС — ищите КП/xlsx/pdf в заявках.")

    if passed_bf and not winner:
        issues.append("Есть участники с bf_ok, но winner=null — проверьте ранжир и демпинг в JSON.")

    if winner and not any(winner in (p.get("name") or "") for p in participants):
        issues.append(f"Победитель {winner!r} не совпадает ни с одним name в participants.")

    rank_one = [p for p in participants if str(p.get("rank")) == "1"]
    if winner and rank_one:
        r1_name = rank_one[0].get("name") or ""
        if winner not in r1_name and r1_name not in winner:
            warnings.append(f"Победитель {winner!r} ≠ участник с рангом 1 ({r1_name!r}).")

    for p in participants:
        name = p.get("name") or "?"
        if not p.get("bf_ok"):
            failed = [
                c.get("number")
                for c in (p.get("checks") or [])
                if (c.get("complies") or "").upper() in {"НЕТ", "NO", "FALSE"}
            ]
            if failed:
                warnings.append(f"{name}: не пройдены БФ № {', '.join(failed[:8])}")
        missing = p.get("missing_docs") or []
        if missing:
            warnings.append(f"{name}: missing_docs = {missing[:5]}")

    artifacts = {
        "analysis_json": True,
        "html": bool(data.get("procedure")),
        "template": data.get("template_label") or data.get("template"),
    }

    return {
        "procedure": data.get("procedure"),
        "ok": len(issues) == 0,
        "issues": issues,
        "warnings": warnings,
        "stats": {
            "participants": len(participants),
            "with_price": len(with_price),
            "bf_passed": len(passed_bf),
            "winner": winner,
            "nmc": docs.get("nmc"),
        },
        "artifacts": artifacts,
        "checklist": [
            "Сверить цены и ранги с Excel «1. Ранжир»",
            "Сверить позиции КП с листом «Сравнение расценок»",
            "Открыть HTML-отчёт и протокольные формулировки",
        ],
    }

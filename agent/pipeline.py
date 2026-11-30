from __future__ import annotations

from datetime import datetime
from decimal import Decimal
from pathlib import Path

from agent.analyze.compliance import assess_participant, blank_fields_from_rows, blank_fields_from_text
from agent.analyze.docs_loader import load_procedure_docs
from agent.analyze.drafts import build_drafts
from agent.analyze.grouping import (
    bundles,
    display_name_from_folder,
    display_name_from_paths,
    is_participant_slot,
    label_from_folder,
    submission_received_at,
)
from agent.analyze.models import Analysis, DocsInfo, LineItem, Participant, dump_analysis
from agent.analyze.participants import (
    extract_line_items,
    extract_price,
    is_late,
    participant_name_from_text,
)
from agent.analyze.ranking import (
    deviation_pct,
    dumping_threshold,
    is_dumping,
    mean,
    normalize_weights,
    price_points,
    procurement_savings,
    ratio_points,
    trimmed_mean,
)
from agent.analyze.textutil import find_inn
from agent.extract.readers import read_tree
from agent.format_ru import q2
from agent.report.excel_report import write_excel
from agent.report.html_export import write_html
from agent.report.pptx_report import write_pptx
from agent.storage import InputError, copy_folder, prepare_procedure, unpack_archives


class ProcLogger:
    def __init__(self, log_path: Path, sink) -> None:
        self.log_path = log_path
        self.sink = sink
        self.log_path.parent.mkdir(parents=True, exist_ok=True)

    def line(self, message: str) -> None:
        stamp = datetime.now().strftime("%H:%M:%S")
        text = f"{stamp}  {message}"
        self.sink(text)
        with self.log_path.open("a", encoding="utf-8") as handle:
            handle.write(text + "\n")


def resolve_template(mode: str, detected_rfi: bool) -> str:
    if mode not in {"auto", "svod1", "svod2"}:
        raise InputError("Неизвестный шаблон свода.")
    if mode == "svod1":
        return "svod1"
    if mode == "svod2":
        return "svod2"
    return "svod2" if detected_rfi else "svod1"


def run_analysis(
    *,
    procedure: str,
    docs_src: Path,
    bids_src: Path,
    template_mode: str,
    executor: str,
    initiator: str,
    event_date: str,
    logger: ProcLogger,
) -> Analysis:
    logger.line("Проверяю папки и готовлю хранилище.")
    paths = prepare_procedure(procedure)
    logger.line("Копирую закупочную документацию.")
    docs_file_count, _ = copy_folder(docs_src, paths["docs"])
    logger.line("Копирую заявки участников.")
    bid_count, _ = copy_folder(bids_src, paths["bids"])
    for note in unpack_archives(paths["docs"]) + unpack_archives(paths["bids"]):
        logger.line(note)

    logger.line("Читаю документацию процедуры.")
    docs, doc_warnings, _parsed_docs, bf_path = load_procedure_docs(paths["docs"])
    if not docs.factors:
        raise InputError(
            "Не найден файл Приложения 2 (блок-факторы) в закупочной документации. "
            "Укажите папку с файлом «Приложение_2_-_Блок-факторы…xlsx»."
        )
    template = resolve_template(template_mode, docs.rfi_or_retorg)
    logger.line(
        f"Шаблон: {'Свод 2' if template == 'svod2' else 'Свод 1'}. "
        f"Блок-факторов: {len(docs.factors)}. Критериев: {len(docs.criteria)}."
    )
    if bf_path is not None:
        logger.line(f"Блок-факторы из файла: {bf_path.name}.")

    logger.line("Читаю заявки и сверяю их с требованиями.")
    bid_files = read_tree(paths["bids"])
    participants = _participants(bid_files, paths["bids"], docs)
    if not participants:
        raise InputError("В папке заявок не удалось выделить ни одного участника.")
    logger.line(f"Участников по папкам «Участник N»: {len(participants)}.")

    logger.line("Считаю ранжир и закупочную экономию.")
    score_mode, savings_bits = _rank(participants, docs)
    drafts = build_drafts(procedure, docs.subject, participants)
    logger.line(f"Черновиков запросов: {len(drafts)}. Ничего не отправляется.")

    analysis = Analysis(
        procedure=procedure,
        generated_at=datetime.now().strftime("%d.%m.%Y %H:%M"),
        template=template,
        template_label="Свод 2" if template == "svod2" else "Свод 1",
        executor=executor.strip() or "—",
        initiator=initiator.strip() or "—",
        event_date=event_date.strip() or datetime.now().strftime("%d.%m.%Y"),
        docs=docs,
        participants=participants,
        winner=savings_bits["winner"],
        winner_price=savings_bits["winner_price"],
        avg_bf=savings_bits["avg_bf"],
        trimmed_mean=savings_bits["trimmed_mean"],
        dumping_threshold=savings_bits["dumping_threshold"],
        savings_amount=savings_bits["savings_amount"],
        savings_percent=savings_bits["savings_percent"],
        savings_base=savings_bits["savings_base"],
        savings_note=savings_bits["savings_note"],
        score_mode=score_mode,
        drafts=drafts,
        warnings=_warnings(docs, participants, doc_warnings),
        docs_files=docs_file_count,
        bid_files=bid_count,
    )

    logger.line("Собираю Excel, PowerPoint и HTML.")
    for label, action in (
        ("Excel", lambda: write_excel(analysis, paths["output"] / f"Свод_{procedure}.xlsx")),
        ("PowerPoint", lambda: write_pptx(analysis, paths["output"] / f"Презентация_Свод_{procedure}.pptx")),
        ("черновики", lambda: _write_drafts(analysis, paths["output"] / f"Черновики_{procedure}.txt")),
        ("HTML", lambda: write_html(analysis, paths["output"] / f"Свод_{procedure}.html")),
    ):
        try:
            action()
        except Exception as exc:
            logger.line(f"Ошибка при сборке ({label}): {exc}")
    (paths["output"] / "analysis.json").write_text(dump_analysis(analysis), encoding="utf-8")
    logger.line("Готово. Отчёты лежат в папке output этой процедуры.")
    return analysis


def _join(files: list) -> tuple[str, list, list[str]]:
    texts: list[str] = []
    tables: list = []
    warnings: list[str] = []
    for item in files:
        if item.text:
            texts.append(item.text)
        tables.extend(item.tables)
        warnings.extend(item.warnings)
    return "\n".join(texts), tables, warnings


def _participants(files: list, root: Path, docs: DocsInfo) -> list[Participant]:
    result: list[Participant] = []
    for folder_name, group in bundles(root, files):
        corpus = "\n".join(item.text for item in group if item.text)
        filenames = [item.rel for item in group]
        nmc_value = Decimal(str(docs.nmc)) if docs.nmc is not None else None
        price = extract_price(group, nmc=nmc_value)
        final = price.retorg if price.retorg is not None else price.price
        blanks: list[str] = []
        for item in group:
            blanks.extend(blank_fields_from_text(item.path.name, item.text))
            for table in item.tables:
                blanks.extend(blank_fields_from_rows(item.path.name, table))
        if is_participant_slot(folder_name):
            display = (
                display_name_from_folder(root / folder_name)
                or display_name_from_paths(filenames)
                or folder_name
            )
        else:
            display = participant_name_from_text(corpus, label_from_folder(folder_name))
            if display == "Участник" and folder_name not in {"Участник", "Прочие файлы"}:
                display = label_from_folder(folder_name)
        items = [
            LineItem(
                name=str(row["name"]),
                price=None if row["price"] is None else float(row["price"]),
                section=str(row.get("section") or ""),
            )
            for row in extract_line_items(group)
        ]
        participant = Participant(
            name=display,
            inn=find_inn(corpus),
            folder=folder_name,
            files=filenames,
            price=q2(price.price),
            price_ex_vat=q2(price.ex_vat),
            discount_pct=q2(price.discount),
            retorg_price=q2(price.retorg),
            final_price=q2(final),
            received_at=submission_received_at(filenames),
            late=is_late(corpus),
            line_items=items,
            comment=price.evidence,
        )
        assess_participant(participant, docs.factors, docs.required_docs, corpus, filenames, blanks)
        for item in group:
            participant.comment = _append_warnings(participant.comment, item.warnings)
        result.append(participant)
    return result


def _append_warnings(comment: str, warnings: list[str]) -> str:
    if not warnings:
        return comment
    extra = "; ".join(warnings[:4])
    return (comment + " " + extra).strip()


def _rank(participants: list[Participant], docs: DocsInfo) -> tuple[str, dict]:
    weights = normalize_weights({item.code: Decimal(str(item.weight)) for item in docs.criteria})
    score_mode = "points" if any(code != "price" for code in weights) else "price"
    observed = [
        Decimal(str(item.price))
        for item in participants
        if item.price is not None and not item.late
    ]
    reference = trimmed_mean(observed)
    threshold = dumping_threshold(reference)
    for item in participants:
        if item.late or item.price is None:
            item.deviation_pct = None
            item.dumping = "—"
            continue
        item.deviation_pct = deviation_pct(Decimal(str(item.price)), reference)
        flag = is_dumping(Decimal(str(item.price)), reference)
        item.dumping = "ДА" if flag else "НЕТ"

    contenders = [
        item
        for item in participants
        if item.bf_ok
        and not item.late
        and item.final_price is not None
        and item.dumping != "ДА"
    ]
    if score_mode == "points" and contenders:
        best = min(Decimal(str(item.final_price)) for item in contenders)
        for item in contenders:
            item.price_score = (
                price_points(weights.get("price", 0.0), Decimal(str(item.final_price)), best)
                if weights.get("price", 0) > 0
                else None
            )
            item.qual_score = _kind_score(item, "qualification", weights.get("qualification", 0.0))
            item.quality_score = _kind_score(item, "quality", weights.get("quality", 0.0))
            parts = [
                value
                for value in (item.price_score, item.qual_score, item.quality_score)
                if value is not None
            ]
            item.total_score = q2(sum(Decimal(str(value)) for value in parts)) if parts else None
        contenders.sort(key=lambda item: (-(item.total_score or 0), item.final_price or 0))
    else:
        contenders.sort(key=lambda item: (item.final_price or 0, -(item.discount_pct or 0)))

    for index, item in enumerate(contenders, start=1):
        item.rank = str(index)
        item.shortlist = True
    for item in participants:
        if item not in contenders:
            item.rank = "Заявка отклонена"
            item.shortlist = False
            if item.bf_ok and item.dumping == "ДА":
                item.comment = (
                    item.comment + " Заявка с признаком демпинга к ранжированию не принимается."
                ).strip()
            elif item.bf_ok and item.final_price is None:
                item.comment = (
                    item.comment + " Цена заявки не извлечена, в ранжир не включена."
                ).strip()

    winner = contenders[0] if contenders else None
    bf_prices = [
        Decimal(str(item.price))
        for item in participants
        if item.bf_ok
        and item.price is not None
        and not item.late
        and item.dumping != "ДА"
    ]
    nmc = Decimal(str(docs.nmc)) if docs.nmc else None
    winner_price = Decimal(str(winner.final_price)) if winner and winner.final_price is not None else None
    savings = procurement_savings(nmc, bf_prices, winner_price)
    average = mean(bf_prices)
    return score_mode, {
        "winner": winner.name if winner else None,
        "winner_price": winner.final_price if winner else None,
        "avg_bf": q2(average) if average is not None else None,
        "trimmed_mean": q2(reference) if reference is not None else None,
        "dumping_threshold": q2(threshold) if threshold is not None else None,
        "savings_amount": savings.amount,
        "savings_percent": savings.percent,
        "savings_base": savings.base,
        "savings_note": savings.note,
    }


def _kind_score(participant: Participant, kind: str, weight: float) -> float | None:
    if weight <= 0:
        return None
    checks = [item for item in participant.checks if item.kind == kind]
    if not checks:
        return 0.0
    met = sum(1 for item in checks if item.complies == "ДА")
    return ratio_points(weight, met, len(checks))


def _warnings(docs: DocsInfo, participants: list[Participant], parse_warnings: list[str]) -> list[str]:
    notes = list(docs.warnings)
    if any(item.late for item in participants):
        notes.append("Есть заявка с признаками подачи после окончания срока. Она не участвует в среднем и в ранжире.")
    if not any(item.bf_ok for item in participants):
        notes.append("Ни одна заявка не прошла блок-факторы. Победитель не назначен.")
    preview = parse_warnings[:8]
    notes.extend(preview)
    if len(parse_warnings) > 8:
        notes.append(f"Ещё предупреждений чтения файлов: {len(parse_warnings) - 8}.")
    return notes


def _write_drafts(analysis: Analysis, path: Path) -> None:
    if not analysis.drafts:
        path.write_text(
            "Недостающие документы не выявлены. Черновик запроса не требуется.\n",
            encoding="utf-8",
        )
        return
    chunks = []
    for draft in analysis.drafts:
        chunks.append(draft.subject)
        chunks.append(draft.body)
        chunks.append("\n" + ("—" * 40) + "\n")
    path.write_text("\n".join(chunks), encoding="utf-8")

from __future__ import annotations

import re
from pathlib import Path

from agent.analyze.models import Factor, FactorCheck, Participant
from agent.analyze.textutil import collapse, snippet, tokens


NEGATIVE_RE = re.compile(
    r"не\s+представлен|не\s+представл|не\s+соответств|не\s+облада|"
    r"не\s+приложен|нет\s+лиценз|не\s+содержит",
    re.IGNORECASE,
)
BENIGN_DECLARATION_RE = re.compile(
    r"отсутств\w*\s+.{0,100}(реестр|банкрот|ликвидац|иностранн)",
    re.IGNORECASE,
)
LIQUIDATION_OK_RE = re.compile(r"не\s+проводится\s+процедура\s+ликвидации", re.IGNORECASE)
PORTFOLIO_NAME_RE = re.compile(r"портфолио|portfolio", re.IGNORECASE)
PRESENTATION_NAME_RE = re.compile(r"презентац|presentation", re.IGNORECASE)
KP_FILE_RE = re.compile(
    r"коммерч|форма[_\s\-]*3|кп_подарки|форма_кп|приложение_3",
    re.IGNORECASE,
)
UPD_EVIDENCE_RE = re.compile(r"упд|счет[\s\-]*факт", re.IGNORECASE)
FORM8_NAME_RE = re.compile(r"форма[_\s\-]*8|справк.*опыт", re.IGNORECASE)
SIGN_FILE = {".sig", ".p7s", ".sgn", ".sign"}
SIGN_RE = re.compile(
    r"подписан|электронн\w{0,6}\s+подпис|\bэцп\b|\bукэп\b|\bэп\b|м\.п\.",
    re.IGNORECASE,
)
FORM_FILE_RE = re.compile(r"заявк|форма|анкет|декларац", re.IGNORECASE)
FORM1_NAME_RE = re.compile(r"форма[_\s\-]*1", re.IGNORECASE)
FORM1_FILE_RE = re.compile(
    r"форма[\s_\-]*№?\s*1(?!\d)|заявк\w*[\s_\-]+на[\s_\-]+(?:участие|закупк)",
    re.IGNORECASE,
)
FORM13_NAME_RE = re.compile(r"форма[_\s\-]*13", re.IGNORECASE)
CONTRACT_FORM_OK_RE = re.compile(
    r"соглас\w*.{0,160}(форм\w*.?договор|проект\w*.?договор|договор\w*.?москов)",
    re.IGNORECASE,
)
FOREIGN_AGENT_OK_RE = re.compile(
    r"(не\s+явля\w*|отсутств\w*).{0,100}иностранн\w*\s+агент",
    re.IGNORECASE,
)
BLANK_RE = re.compile(r"_{3,}|_{2,}\s*$")
ANKETA_AGENT_FILE_RE = re.compile(r"anketa-agent", re.IGNORECASE)
SKIP_BLANK_FILE_RE = re.compile(
    r"договор|упд|счет|счёт|акт\b|егрюл|выписк|бух\.?баланс|баланс|ндс|усн|"
    r"декларац|кнд|портфолио|форма\s*1|форма\s*2|форма\s*15|кп_подарки|форма_3_кп",
    re.IGNORECASE,
)
INN_IN_ROW_RE = re.compile(r"\b\d{10}\b|\b\d{12}\b")
EMPTY_LABELS = ("инн", "кпп", "наименование", "цена", "адрес", "фио")


def assess_participant(
    participant: Participant,
    factors: list[Factor],
    required_docs: list[str],
    corpus: str,
    filenames: list[str],
    blank_hits: list[str],
) -> None:
    haystack = f"{corpus}\n" + "\n".join(filenames)
    participant.checks = [_check_factor(factor, haystack, filenames) for factor in factors]
    if factors:
        participant.bf_ok = all(item.complies == "ДА" for item in participant.checks)
    else:
        participant.bf_ok = False
        participant.comment = (
            "Приложение 2 (блок-факторы) не загружено — заявка не может считаться "
            "соответствующей БФ до загрузки файла из закупочной документации."
        )
    participant.missing_docs = _missing(required_docs, haystack, filenames)
    participant.unsigned = _unsigned(filenames, corpus)
    participant.empty_fields = blank_hits[:12]
    if participant.late:
        participant.bf_ok = False
        participant.comment = (
            (participant.comment + " ").strip()
            + "Заявка выглядит поданной после окончания срока и к ранжированию не принимается."
        ).strip()
    participant.shortlist = participant.bf_ok and not participant.late


def _form1_declaration(filenames: list[str]) -> str:
    """Имя файла декларации по форме №1 в составе этой заявки.

    Формы №10–№19 не считаются формой №1. Шаблон из закупочной документации
    не учитывается: смотрим только файлы участника. Упоминание формы №1
    в описи или в тексте КП само по себе декларацией не является.
    """
    for name in filenames:
        base = Path(name).name
        if FORM1_FILE_RE.search(base):
            return base
    return ""


def _check_factor(factor: Factor, haystack: str, filenames: list[str]) -> FactorCheck:
    if factor.kind == "general":
        form1 = _form1_declaration(filenames)
        if form1:
            return FactorCheck(
                number=factor.number,
                kind=factor.kind,
                factor=factor.text,
                confirm_docs=factor.confirm_docs,
                presented="ДА",
                complies="ДА",
                comment=(
                    "Общие требования соблюдены: в составе заявки есть декларация "
                    f"по форме №1 ({form1})."
                ),
            )

    concept_note = _concept_evidence(factor, filenames)
    if concept_note:
        return FactorCheck(
            number=factor.number,
            kind=factor.kind,
            factor=factor.text,
            confirm_docs=factor.confirm_docs,
            presented="ДА",
            complies="ДА",
            comment=concept_note,
        )

    experience_check = _experience_bf12_check(factor, filenames)
    if experience_check is not None:
        return experience_check
    if factor.number == "12":
        return FactorCheck(
            number=factor.number,
            kind=factor.kind,
            factor=factor.text,
            confirm_docs=factor.confirm_docs,
            presented="НЕТ",
            complies="НЕТ",
            comment="Недостаточно подтверждений опыта (портфолио/примеры и акты/УПД) по БФ №12.",
        )

    structured_note = _structured_factor_evidence(factor, haystack, filenames)
    if structured_note:
        return FactorCheck(
            number=factor.number,
            kind=factor.kind,
            factor=factor.text,
            confirm_docs=factor.confirm_docs,
            presented="ДА",
            complies="ДА",
            comment=structured_note,
        )

    declaration_note = _declaration_evidence(factor, haystack, filenames)
    if declaration_note:
        return FactorCheck(
            number=factor.number,
            kind=factor.kind,
            factor=factor.text,
            confirm_docs=factor.confirm_docs,
            presented="ДА",
            complies="ДА",
            comment=declaration_note,
        )

    probe = factor.confirm_docs or factor.text
    need = tokens(probe, limit=10) or tokens(factor.text, limit=8)
    if not need:
        return FactorCheck(
            factor.number,
            factor.kind,
            factor.text,
            factor.confirm_docs,
            "НЕТ",
            "НЕТ",
            "Недостаточно текста требования для автоматической проверки.",
        )
    blob = haystack.lower().replace("ё", "е")
    names = "\n".join(Path(name).name for name in filenames)
    if not _anchor_ok(factor, blob, names):
        return FactorCheck(
            number=factor.number,
            kind=factor.kind,
            factor=factor.text,
            confirm_docs=factor.confirm_docs,
            presented="НЕТ",
            complies="НЕТ",
            comment="В заявке нет целевых формулировок по этому блок-фактору (отсечение ложных совпадений).",
        )
    hits = [token for token in need if token in blob]
    ratio = len(hits) / len(need)
    negative = _negative_near(factor, haystack)
    presented = "ДА" if ratio >= 0.45 else "НЕТ"
    if presented == "ДА" and not negative:
        complies = "ДА"
        comment = ""
        if hits:
            quote = snippet(haystack, hits[0])
            comment = f"Найдено в заявке: {quote}" if quote else "Подтверждение найдено по тексту заявки."
    elif presented == "ДА" and negative:
        complies = "НЕТ"
        comment = f"Документы найдены, но есть оговорка: {negative}"
    else:
        complies = "НЕТ"
        if factor.confirm_docs:
            comment = "Подтверждающие документы из документации в составе заявки не найдены."
        else:
            comment = "В тексте заявки не найдено подтверждение этого блок-фактора."
    return FactorCheck(
        number=factor.number,
        kind=factor.kind,
        factor=factor.text,
        confirm_docs=factor.confirm_docs,
        presented=presented,
        complies=complies,
        comment=collapse(comment)[:400],
    )


def _negative_near(factor: Factor, haystack: str) -> str:
    keys = tokens(factor.text, limit=4)
    if not keys:
        return ""
    lowered = haystack.lower()
    for key in keys:
        start = 0
        while True:
            pos = lowered.find(key, start)
            if pos < 0:
                break
            window = haystack[max(0, pos - 80) : pos + 160]
            match = NEGATIVE_RE.search(window)
            if match and not _benign_declaration(window):
                return collapse(window)[:240]
            start = pos + len(key)
    return ""


def _benign_declaration(window: str) -> bool:
    if BENIGN_DECLARATION_RE.search(window):
        return True
    if LIQUIDATION_OK_RE.search(window):
        return True
    if re.search(r"отсутствует\s+решение.{0,80}банкрот", window, re.IGNORECASE):
        return True
    return False


def _structured_factor_evidence(factor: Factor, haystack: str, filenames: list[str]) -> str:
    text = factor.text.lower().replace("ё", "е")
    names = "\n".join(Path(name).name for name in filenames)
    has_form13 = bool(FORM13_NAME_RE.search(names))

    if "форм" in text and "13" in text and "благонадежн" in text and has_form13:
        return "Форма №13 (критерии благонадежности) приложена к заявке."

    if "реестр" in text and "недобросовестн" in text:
        blob = haystack.lower().replace("ё", "е")
        if "реестр" in blob and "недобросовестн" in blob:
            return "В заявке есть формулировка об отсутствии в реестре недобросовестных поставщиков."
        if has_form13:
            return "Декларация по форме №13; проверьте пункт о реестре недобросовестных поставщиков."

    if "реестр" in text and "иностранн" in text and "255" in text.replace(" ", ""):
        blob = haystack.lower().replace("ё", "е")
        if "реестр" in blob and "иностранн" in blob:
            return "В заявке указано отсутствие в реестре иностранных агентов (255-ФЗ)."
        if has_form13 and FORM1_NAME_RE.search(names):
            return "Формы №1 и №13 в заявке; пункт о реестре иностранных агентов — сверка скана."

    return ""


def _anchor_ok(factor: Factor, blob: str, filenames_joined: str) -> bool:
    text = factor.text.lower().replace("ё", "е")
    if "реестр" in text and "недобросовестн" in text:
        if "реестр" in blob and "недобросовестн" in blob:
            return True
        if FORM13_NAME_RE.search(filenames_joined):
            return True
        return False
    if "реестр" in text and "иностранн" in text:
        if "реестр" in blob and "иностранн" in blob:
            return True
        if FORM13_NAME_RE.search(filenames_joined):
            return True
        return False
    if "форм" in text and "13" in text and "благонадежн" in text:
        return bool(FORM13_NAME_RE.search(filenames_joined))
    return True


def _declaration_evidence(factor: Factor, haystack: str, filenames: list[str]) -> str:
    if factor.confirm_docs:
        return ""
    text = factor.text.lower().replace("ё", "е")
    blob = haystack.lower().replace("ё", "е")
    names = "\n".join(Path(name).name for name in filenames)
    has_form1 = bool(FORM1_NAME_RE.search(names))
    has_form13 = bool(FORM13_NAME_RE.search(names))

    if "соглас" in text and "форм" in text and "договор" in text:
        if CONTRACT_FORM_OK_RE.search(haystack):
            return "Декларация: согласие с формой договора Московской Биржи."
        if re.search(r"соглас\w*.{0,220}договор", blob):
            return "В заявке указано согласие с формой/проектом договора."
        if has_form1 and "соглас" in blob:
            return (
                "Форма №1 в составе заявки; согласие с договором найдено в тексте других документов "
                "(при необходимости сверьте скан формы №1)."
            )

    if "иностранн" in text and "агент" in text:
        if FOREIGN_AGENT_OK_RE.search(haystack):
            return "Декларация: участник не является иностранным агентом."
        if has_form1 and has_form13:
            return (
                "Формы №1 и №13 в заявке; декларация об иностранных агентах в PDF без текстового слоя — "
                "рекомендуется визуальная проверка скана."
            )

    if "арест" in text and has_form13:
        return (
            "Декларация по форме №13 (критерии благонадежности) приложена; "
            "при скане без OCR сверьте пункт об аресте имущества вручную."
        )

    return ""


def _concept_evidence(factor: Factor, filenames: list[str]) -> str:
    if factor.number != "13":
        return ""
    presentations = [
        Path(name).name
        for name in filenames
        if PRESENTATION_NAME_RE.search(name) or name.lower().endswith(".pptx")
    ]
    kp_files = [Path(name).name for name in filenames if KP_FILE_RE.search(name)]
    if presentations and kp_files:
        return (
            "Креативные концепции: презентация "
            f"({presentations[0]}), КП ({kp_files[0]})."
        )
    if presentations:
        return (
            f"Презентация концепций в заявке: {presentations[0]}; "
            "проверьте наличие КП в форматах excel и pdf."
        )
    if kp_files:
        return (
            f"Коммерческое предложение в заявке: {kp_files[0]}; "
            "проверьте презентацию креативных концепций (pdf)."
        )
    return ""


def _experience_bf12_check(factor: Factor, filenames: list[str]) -> FactorCheck | None:
    if factor.number != "12":
        return None
    portfolio_hits = [
        name
        for name in filenames
        if PORTFOLIO_NAME_RE.search(name)
        or ("пример" in name.lower() and "ф8" in name.lower())
    ]
    upd_hits = [name for name in filenames if UPD_EVIDENCE_RE.search(Path(name).name)]
    form8_hits = [name for name in filenames if FORM8_NAME_RE.search(Path(name).name)]
    enough_examples = len(portfolio_hits) >= 2 or (
        len(portfolio_hits) >= 1 and len(upd_hits) >= 2
    )
    if not enough_examples:
        return None
    sample = ", ".join(Path(name).name for name in portfolio_hits[:3]) or "—"
    if upd_hits:
        upd_sample = ", ".join(Path(name).name for name in upd_hits[:2])
        comment = f"Портфолио/примеры: {sample}. Акты/УПД: {upd_sample}."
        complies = "ДА"
    elif form8_hits:
        form8_sample = Path(form8_hits[0]).name
        comment = (
            f"Портфолио/примеры: {sample}. Справка об опыте (форма 8): {form8_sample}. "
            "Копии актов/УПД по именам файлов не найдены — ручная сверка сканов."
        )
        complies = "ДА"
    else:
        comment = (
            f"Портфолио приложено ({sample}), но копии актов/УПД и форма 8 "
            "в заявке не обнаружены (п.2 подтверждающих документов БФ №12)."
        )
        complies = "НЕТ"
    return FactorCheck(
        number=factor.number,
        kind=factor.kind,
        factor=factor.text,
        confirm_docs=factor.confirm_docs,
        presented="ДА",
        complies=complies,
        comment=comment,
    )


PROC_PACKAGE_MISSING_RE = re.compile(
    r"приложени\w*\s*№?\s*[1-5]\s*[-–—]?\s*"
    r"(техническ|блок|проект|методик|закупочн)|"
    r"приложени\w*\s*№\s*3\s*к\s*закупочн",
    re.IGNORECASE,
)


def _missing(required_docs: list[str], haystack: str, filenames: list[str]) -> list[str]:
    blob = (haystack + "\n" + "\n".join(filenames)).lower().replace("ё", "е")
    names = " ".join(filenames).lower().replace("ё", "е")
    missing: list[str] = []
    for doc in required_docs:
        if PROC_PACKAGE_MISSING_RE.search(doc):
            continue
        if re.search(r"демонстрационн\w+\s+образец", doc, re.IGNORECASE):
            if FORM1_NAME_RE.search(names):
                continue
        if re.search(r"актов.*упд|упд.*акт", doc, re.IGNORECASE):
            if re.search(r"\bупд\b|счет-фактура", names, re.IGNORECASE):
                continue
            if FORM8_NAME_RE.search(names) and (
                PORTFOLIO_NAME_RE.search(names) or "пример" in names
            ):
                continue
        need = tokens(doc, limit=6)
        if len(need) < 2:
            continue
        in_name = sum(1 for token in need if token in names)
        in_text = sum(1 for token in need if token in blob)
        if in_name >= 1 or in_text >= max(2, int(len(need) * 0.5)):
            continue
        missing.append(doc)
    return missing[:20]


def _unsigned(filenames: list[str], corpus: str) -> list[str]:
    lowered_names = [name.lower() for name in filenames]
    if any(name.endswith(ext) for name in lowered_names for ext in SIGN_FILE):
        return []
    if SIGN_RE.search(corpus or ""):
        return []
    flagged = [name for name in filenames if FORM_FILE_RE.search(name)]
    if not flagged:
        return []
    return [f"Признаки подписания не найдены: {name}" for name in flagged[:8]]


def blank_fields_from_text(filename: str, text: str) -> list[str]:
    if SKIP_BLANK_FILE_RE.search(filename):
        return []
    if not text or BLANK_RE.search(text) is None:
        return []
    count = len(BLANK_RE.findall(text))
    if count < 3:
        return []
    return [f"{filename}: незаполненные поля (подчёркивания), около {count}"]


def blank_fields_from_rows(filename: str, rows: list[list[str]]) -> list[str]:
    if SKIP_BLANK_FILE_RE.search(filename):
        return []
    if ANKETA_AGENT_FILE_RE.search(filename):
        blob = " ".join(" ".join(row) for row in rows)
        if INN_IN_ROW_RE.search(blob) and len(blob) > 200:
            return []
    found: list[str] = []
    for row in rows:
        row_text = " ".join((cell or "") for cell in row)
        if INN_IN_ROW_RE.search(row_text) and ANKETA_AGENT_FILE_RE.search(filename):
            continue
        for index, cell in enumerate(row):
            label = (cell or "").strip().lower()
            if len(label) > 55:
                continue
            if not any(label.startswith(item) or item in label for item in EMPTY_LABELS):
                continue
            nxt = ""
            for col in range(index + 1, len(row)):
                candidate = (row[col] or "").strip()
                if candidate and candidate not in {"-", "—"}:
                    nxt = candidate
                    break
            if nxt in {"", "-", "—"}:
                found.append(f"{filename}: пустое поле «{collapse(cell)[:80]}»")
            if len(found) >= 8:
                return found
    return found

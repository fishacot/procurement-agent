from __future__ import annotations

from typing import Any

from app.operator.settings import DEFAULT_PROMPT_VERSION, PROMPTS_DIR

_VERSION_FILES: dict[int, list[str]] = {
    1: ["v1-moex-procedure-run.md"],
    2: ["v1-moex-procedure-run.md", "v2-moex-procedure-run.md"],
    3: [
        "v1-moex-procedure-run.md",
        "v2-moex-procedure-run.md",
        "v3-moex-bf-and-incomplete-bids.md",
    ],
    4: ["v4-site-operator-system.md"],
    5: ["v4-site-operator-system.md", "v5-operator-identity-mission.md"],
    6: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
    ],
    7: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
    ],
    8: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
    ],
    9: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
    ],
    10: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
    ],
    11: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
    ],
    12: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
    ],
    13: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
    ],
    14: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
        "v14-rebid-bf-rates-customers.md",
    ],
    15: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
        "v14-rebid-bf-rates-customers.md",
        "v15-vat-columns-and-rebid-dash.md",
    ],
    16: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
        "v14-rebid-bf-rates-customers.md",
        "v15-vat-columns-and-rebid-dash.md",
        "v16-bf-headers-expert-rates-customers.md",
    ],
    17: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
        "v14-rebid-bf-rates-customers.md",
        "v15-vat-columns-and-rebid-dash.md",
        "v16-bf-headers-expert-rates-customers.md",
        "v17-how-to-fill-svod.md",
    ],
    18: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
        "v14-rebid-bf-rates-customers.md",
        "v15-vat-columns-and-rebid-dash.md",
        "v16-bf-headers-expert-rates-customers.md",
        "v17-how-to-fill-svod.md",
        "v18-agent-draws-xlsx.md",
    ],
    19: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
        "v14-rebid-bf-rates-customers.md",
        "v15-vat-columns-and-rebid-dash.md",
        "v16-bf-headers-expert-rates-customers.md",
        "v17-how-to-fill-svod.md",
        "v18-agent-draws-xlsx.md",
        "v19-read-before-cell.md",
    ],
    20: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
        "v14-rebid-bf-rates-customers.md",
        "v15-vat-columns-and-rebid-dash.md",
        "v16-bf-headers-expert-rates-customers.md",
        "v17-how-to-fill-svod.md",
        "v18-agent-draws-xlsx.md",
        "v19-read-before-cell.md",
        "v20-audit-before-delivery.md",
    ],
    21: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
        "v14-rebid-bf-rates-customers.md",
        "v15-vat-columns-and-rebid-dash.md",
        "v16-bf-headers-expert-rates-customers.md",
        "v17-how-to-fill-svod.md",
        "v18-agent-draws-xlsx.md",
        "v19-read-before-cell.md",
        "v20-audit-before-delivery.md",
        "v21-copy-prices-from-sheets.md",
    ],
    22: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
        "v14-rebid-bf-rates-customers.md",
        "v15-vat-columns-and-rebid-dash.md",
        "v16-bf-headers-expert-rates-customers.md",
        "v17-how-to-fill-svod.md",
        "v18-agent-draws-xlsx.md",
        "v19-read-before-cell.md",
        "v20-audit-before-delivery.md",
        "v21-copy-prices-from-sheets.md",
        "v22-bf-sheets-nmc-and-unit-rates.md",
    ],
    23: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
        "v14-rebid-bf-rates-customers.md",
        "v15-vat-columns-and-rebid-dash.md",
        "v16-bf-headers-expert-rates-customers.md",
        "v17-how-to-fill-svod.md",
        "v18-agent-draws-xlsx.md",
        "v19-read-before-cell.md",
        "v20-audit-before-delivery.md",
        "v21-copy-prices-from-sheets.md",
        "v22-bf-sheets-nmc-and-unit-rates.md",
        "v23-each-procurement-is-new.md",
    ],
    24: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
        "v14-rebid-bf-rates-customers.md",
        "v15-vat-columns-and-rebid-dash.md",
        "v16-bf-headers-expert-rates-customers.md",
        "v17-how-to-fill-svod.md",
        "v18-agent-draws-xlsx.md",
        "v19-read-before-cell.md",
        "v20-audit-before-delivery.md",
        "v21-copy-prices-from-sheets.md",
        "v22-bf-sheets-nmc-and-unit-rates.md",
        "v23-each-procurement-is-new.md",
        "v24-confirm-read-and-copy.md",
    ],
    25: [
        "v4-site-operator-system.md",
        "v5-operator-identity-mission.md",
        "v6-operator-quality-and-reporting.md",
        "v7-file-handling-and-archives.md",
        "v8-svod-reference-quality.md",
        "v9-svod-files-as-result.md",
        "v10-general-bf-form1-rule.md",
        "v11-subject-check-and-pairing.md",
        "v12-bf-wording-and-price-sanity.md",
        "v13-general-bf-if-form1-present.md",
        "v14-rebid-bf-rates-customers.md",
        "v15-vat-columns-and-rebid-dash.md",
        "v16-bf-headers-expert-rates-customers.md",
        "v17-how-to-fill-svod.md",
        "v18-agent-draws-xlsx.md",
        "v19-read-before-cell.md",
        "v20-audit-before-delivery.md",
        "v21-copy-prices-from-sheets.md",
        "v22-bf-sheets-nmc-and-unit-rates.md",
        "v23-each-procurement-is-new.md",
        "v24-confirm-read-and-copy.md",
        "v25-etalon-layout-and-lot-blocks.md",
    ],
}

_VERSION_FILES[26] = [*_VERSION_FILES[25], "v26-money-format-and-lot-validation.md"]
_VERSION_FILES[27] = [*_VERSION_FILES[26], "v27-write-after-read.md"]
_VERSION_FILES[28] = [*_VERSION_FILES[21], "v28-ru-money-and-lot-blocks.md"]
_VERSION_FILES[29] = ["v29-unified-system.md"]
_VERSION_FILES[30] = ["v30-always-on.md"]
_VERSION_FILES[31] = ["v31-offer-total.md"]
_VERSION_FILES[32] = ["v32-rates-and-expert.md"]
_VERSION_FILES[33] = ["v33-full-book.md"]
_VERSION_FILES[34] = ["v34-audit-pass.md"]
_VERSION_FILES[35] = ["v35-no-winner-until-bf.md"]
_VERSION_FILES[36] = ["v36-expert-blocks-winner.md"]
_VERSION_FILES[37] = ["v37-general-checklist.md"]
_VERSION_FILES[38] = [*_VERSION_FILES[21], "v38-lots-money-review.md"]
_VERSION_FILES[39] = [*_VERSION_FILES[38], "v39-agent-platform.md"]
_VERSION_FILES[40] = [*_VERSION_FILES[39], "v40-mode-routing.md"]
_VERSION_FILES[41] = ["v41-procurement-workflow.md"]

_SKILL_FILES: tuple[tuple[str, str], ...] = (
    ("reading", "skills/v30-reading.md"),
    ("block_factors", "skills/v30-block-factors.md"),
    ("prices", "skills/v30-prices.md"),
    ("book", "skills/v30-book.md"),
)

_FEW_SHOT = PROMPTS_DIR / "examples" / "operator-few-shot.md"


def available_versions() -> list[int]:
    return sorted(_VERSION_FILES)


def _read_chunks(files: list[str]) -> str:
    chunks: list[str] = []
    for name in files:
        path = PROMPTS_DIR / name
        if path.is_file():
            chunks.append(path.read_text(encoding="utf-8"))
    return "\n\n---\n\n".join(chunks)


def build_system_prompt(version: int | None = None) -> str:
    ver = version if version is not None else DEFAULT_PROMPT_VERSION
    files = _VERSION_FILES.get(ver)
    if files is None:
        ver = DEFAULT_PROMPT_VERSION
        files = _VERSION_FILES[ver]
    body = _read_chunks(files)
    few = ""
    if ver not in {29, 30, 31, 32, 33, 34, 35, 36, 37, 41} and _FEW_SHOT.is_file() and ver >= 4:
        few = "\n\n---\n\n# Примеры (ориентир поведения)\n\n" + _FEW_SHOT.read_text(encoding="utf-8")
    return body + few


def stage_skill_block(progress: dict[str, dict[str, Any]], *, book_written: bool, version: int | None = None) -> str:
    """Все навыки этапа в каждом запросе: отложенная подгрузка прятала правила цен до записи."""
    del progress, book_written
    selected_version = DEFAULT_PROMPT_VERSION if version is None else version
    if selected_version < 30 or selected_version >= 38:
        return ""
    names = {"reading", "block_factors", "prices", "book"}
    skill_files = _SKILL_FILES
    if selected_version >= 37:
        skill_files = (
            ("reading", "skills/v30-reading.md"),
            ("block_factors", "skills/v37-block-factors.md"),
            ("prices", "skills/v30-prices.md"),
            ("book", "skills/v30-book.md"),
        )
    parts: list[str] = []
    for name, filename in skill_files:
        if name not in names:
            continue
        path = PROMPTS_DIR / filename
        if path.is_file():
            parts.append(path.read_text(encoding="utf-8").strip())
    return "\n\n".join(parts)


def build_messages_for_turn(
    existing: list[dict[str, Any]],
    *,
    runtime_block: str,
    version: int | None = None,
) -> list[dict[str, Any]]:
    """Собирает одно system-сообщение выбранной версии, runtime-контекст и историю без старых system."""
    system_text = build_system_prompt(version) + "\n\n" + runtime_block
    history = [m for m in existing if m.get("role") != "system"]
    return [{"role": "system", "content": system_text}] + history

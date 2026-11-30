from __future__ import annotations

from dataclasses import asdict, dataclass, field
from decimal import Decimal
from typing import Any


@dataclass
class Criterion:
    code: str
    title: str
    weight: float


@dataclass
class Factor:
    number: str
    kind: str
    text: str
    confirm_docs: str
    evaluation: str = "Да/Нет"


@dataclass
class DocsInfo:
    subject: str = ""
    nmc: float | None = None
    nmc_note: str = ""
    criteria: list[Criterion] = field(default_factory=list)
    factors: list[Factor] = field(default_factory=list)
    required_docs: list[str] = field(default_factory=list)
    rfi_or_retorg: bool = False
    procedure_kind: str = "закупка"
    warnings: list[str] = field(default_factory=list)


@dataclass
class FactorCheck:
    number: str
    kind: str
    factor: str
    confirm_docs: str
    presented: str
    complies: str
    comment: str


@dataclass
class LineItem:
    name: str
    price: float | None
    section: str = ""


@dataclass
class Participant:
    name: str
    inn: str = ""
    folder: str = ""
    files: list[str] = field(default_factory=list)
    price: float | None = None
    price_ex_vat: float | None = None
    discount_pct: float | None = None
    retorg_price: float | None = None
    final_price: float | None = None
    received_at: str = ""
    late: bool = False
    bf_ok: bool = False
    shortlist: bool = False
    checks: list[FactorCheck] = field(default_factory=list)
    missing_docs: list[str] = field(default_factory=list)
    unsigned: list[str] = field(default_factory=list)
    empty_fields: list[str] = field(default_factory=list)
    price_score: float | None = None
    qual_score: float | None = None
    quality_score: float | None = None
    total_score: float | None = None
    rank: str = ""
    deviation_pct: float | None = None
    dumping: str = "—"
    line_items: list[LineItem] = field(default_factory=list)
    comment: str = ""


@dataclass
class Draft:
    participant: str
    subject: str
    body: str
    missing: list[str] = field(default_factory=list)


@dataclass
class Analysis:
    procedure: str
    generated_at: str
    template: str
    template_label: str
    executor: str
    initiator: str
    event_date: str
    docs: DocsInfo
    participants: list[Participant]
    winner: str | None
    winner_price: float | None
    avg_bf: float | None
    trimmed_mean: float | None
    dumping_threshold: float | None
    savings_amount: float | None
    savings_percent: float | None
    savings_base: str
    savings_note: str
    score_mode: str
    drafts: list[Draft] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    docs_files: int = 0
    bid_files: int = 0


def _json_default(value: Any) -> Any:
    if isinstance(value, Decimal):
        return float(value)
    raise TypeError(f"Не сериализуется: {type(value)!r}")


def analysis_to_dict(analysis: Analysis) -> dict[str, Any]:
    return asdict(analysis)


def dump_analysis(analysis: Analysis) -> str:
    import json

    return json.dumps(
        analysis_to_dict(analysis),
        ensure_ascii=False,
        indent=2,
        default=_json_default,
    )

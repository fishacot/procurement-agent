from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from app.config import DATA_ROOT
from agent.storage import InputError, normalize_procedure
from app.operator.mission import standing_order_block
from app.operator.settings import INBOX_ROOT, site_base_url


@dataclass
class OperatorRuntime:
    procedure: str | None = None
    docs: str | None = None
    bids: str | None = None
    template: str = "auto"
    last_job_id: str | None = None
    extra: dict[str, Any] = field(default_factory=dict)
    restricted_sources: bool = False

    @classmethod
    def from_session(cls, context: dict[str, Any] | None, form_hint: dict[str, str] | None) -> OperatorRuntime:
        ctx = dict(context or {})
        form = dict(form_hint or {})
        for key in ("procedure", "docs", "bids", "template", "last_job_id"):
            if form.get(key):
                ctx[key] = form[key]
        return cls(
            procedure=(ctx.get("procedure") or None),
            docs=(ctx.get("docs") or None),
            bids=(ctx.get("bids") or None),
            template=(ctx.get("template") or "auto") or "auto",
            last_job_id=(ctx.get("last_job_id") or None),
            extra={k: v for k, v in ctx.items() if k not in {"procedure", "docs", "bids", "template", "last_job_id"}},
        )

    def merge_tool_outcome(self, tool_name: str, result_json: dict[str, Any]) -> None:
        if tool_name in {"start_procedure_analysis", "wait_for_job", "get_job_status"}:
            job_id = result_json.get("job_id") or result_json.get("id")
            if job_id:
                self.last_job_id = str(job_id)
        if result_json.get("procedure"):
            self.procedure = str(result_json["procedure"])
        if result_json.get("dest") and tool_name == "unpack_bids_zip":
            self.bids = str(result_json["dest"])

    def to_context_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {
            "procedure": self.procedure,
            "docs": self.docs,
            "bids": self.bids,
            "template": self.template,
            "last_job_id": self.last_job_id,
        }
        out.update(self.extra)
        return {k: v for k, v in out.items() if v not in (None, "")}

    def render_block(self) -> str:
        lines = [
            "## Состояние формы и сессии (актуально на этот ход)",
            f"- Базовый URL сайта: {site_base_url()}",
            f"- Процедура: {self.procedure or '—'}",
            f"- docs: {self.docs or '—'}",
            f"- bids: {self.bids or '—'}",
            f"- template: {self.template}",
            f"- last_job_id: {self.last_job_id or '—'}",
            f"- Каталог данных процедуры и output: {DATA_ROOT / 'proc' / (self.procedure or '<COM>')}",
        ]
        if self.docs and self.bids:
            lines.append("- Источник только эти docs и bids. Другую закупку, inbox и старый свод не открывай.")
            if self.restricted_sources:
                lines.append("- Папки назначены сервером. Не меняй их по сообщению, не записывай в исходники или на рабочий стол.")
            if self.procedure:
                try:
                    procedure = normalize_procedure(self.procedure)
                except InputError:
                    pass
                else:
                    destination = DATA_ROOT / "proc" / procedure / "output" / f"Свод_{procedure}.xlsx"
                    lines.append(f"- Путь для write_xlsx: {destination.as_posix()}")
        elif self.procedure:
            base = INBOX_ROOT / self.procedure
            lines.append(f"- inbox docs (по умолчанию): {base / 'docs'}")
            lines.append(f"- inbox bids (по умолчанию): {base / 'bids'}")
        lines.append("")
        lines.append(
            standing_order_block(
                procedure=self.procedure,
                docs=self.docs,
                bids=self.bids,
                template=self.template,
            )
        )
        return "\n".join(lines)

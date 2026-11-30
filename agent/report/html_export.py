from __future__ import annotations

from pathlib import Path

from jinja2 import Environment, FileSystemLoader, select_autoescape

from agent.analyze.models import Analysis
from agent.format_ru import fmt_money, fmt_pct


ROOT = Path(__file__).resolve().parents[2]
TEMPLATE_DIR = ROOT / "app" / "templates"
CSS_PATH = ROOT / "app" / "static" / "css" / "app.css"


def write_html(analysis: Analysis, path: Path) -> None:
    env = Environment(
        loader=FileSystemLoader(str(TEMPLATE_DIR)),
        autoescape=select_autoescape(["html", "xml"]),
    )
    env.filters["money"] = fmt_money
    env.filters["pct"] = fmt_pct
    html = env.get_template("report.html").render(
        a=analysis,
        standalone=True,
        css=CSS_PATH.read_text(encoding="utf-8"),
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(html, encoding="utf-8")

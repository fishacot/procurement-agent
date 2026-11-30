from __future__ import annotations

from pathlib import Path

from app.config import data_root

DEMO_PROCEDURE = "COM99999999001"


def demo_paths() -> tuple[Path, Path] | None:
    docs = data_root() / "inbox" / DEMO_PROCEDURE / "docs"
    bids = data_root() / "inbox" / DEMO_PROCEDURE / "bids"
    if docs.is_dir() and bids.is_dir():
        return docs.resolve(), bids.resolve()
    return None


def demo_form() -> dict[str, str] | None:
    paths = demo_paths()
    if paths is None:
        return None
    docs, bids = paths
    return {
        "procedure": DEMO_PROCEDURE,
        "docs": str(docs),
        "bids": str(bids),
        "template": "auto",
        "executor": "Демо-тест",
        "initiator": "Procurement Agent",
        "event_date": "06.10.2026",
    }

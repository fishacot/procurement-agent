"""Прогон демо только через HTTP API чата оператора на сайте."""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path
import urllib.error
import urllib.parse
import urllib.request

from app.env_loader import load_dotenv

load_dotenv()

from app.config import DATA_ROOT
from app.demo_fixture import demo_form

BASE = "http://127.0.0.1:8443"


def _get(url: str) -> str:
    with urllib.request.urlopen(url, timeout=30) as resp:
        return resp.read().decode("utf-8")


def _post_json(path: str, payload: dict) -> dict:
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(
        f"{BASE}{path}",
        data=body,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=600) as resp:
        return json.loads(resp.read().decode("utf-8"))


def main() -> int:
    form = demo_form()
    if not form:
        print("Нет демо-фикстуры. Сначала: python scripts/build_demo_fixture.py")
        return 1

    cfg = json.loads(_get(f"{BASE}/api/agent/config"))
    print("config:", json.dumps(cfg, ensure_ascii=False))

    html = _get(f"{BASE}/?demo=1")
    m = re.search(r'AGENT_SESSION\s*=\s*"([a-f0-9]+)"', html)
    if not m:
        print("Не найден AGENT_SESSION на главной")
        return 1
    session_id = m.group(1)

    mission = _post_json("/api/agent/mission-text", {"form": form})
    message = mission.get("message") or ""
    print("\n--- mission ---\n", message[:400], "...\n")

    result = _post_json(
        "/api/agent/chat",
        {"session_id": session_id, "message": message, "form": form},
    )
    out_path = DATA_ROOT / "site_agent_last.json"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    print("engine:", result.get("engine"))
    print("model_used:", result.get("model_used"))
    print("llm_calls:", result.get("llm_calls"))
    print("usage:", json.dumps(result.get("usage") or {}, ensure_ascii=False))
    print("tool_trace:", " -> ".join(result.get("tool_trace") or []))
    print("saved:", out_path)
    reply = result.get("reply") or result.get("error") or ""
    if reply:
        print("\n--- reply (first 2000 chars) ---\n")
        print(reply[:2000])
    return 0 if result.get("engine") == "llm" and result.get("reply") else 2


if __name__ == "__main__":
    sys.exit(main())

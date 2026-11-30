"""Отправить сообщение ИИ-оператору через HTTP API сайта (тот же путь, что чат в браузере).

Использование:
    python scripts/site_chat.py "текст поручения" [--session data/_chat_session.txt] [--out data/_chat_last.json]

Сессия сохраняется в файл, чтобы вести диалог из нескольких сообщений.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import urllib.request
from pathlib import Path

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
    with urllib.request.urlopen(req, timeout=900) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _session_id(path: Path, fresh: bool) -> str:
    if not fresh and path.is_file():
        return path.read_text(encoding="utf-8").strip()
    html = _get(f"{BASE}/")
    match = re.search(r'AGENT_SESSION\s*=\s*"([a-f0-9]+)"', html)
    if not match:
        raise SystemExit("Не найден AGENT_SESSION на главной странице сайта")
    sid = match.group(1)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(sid, encoding="utf-8")
    return sid


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("message")
    parser.add_argument("--session", default="data/_chat_session.txt")
    parser.add_argument("--out", default="data/_chat_last.json")
    parser.add_argument("--new", action="store_true", help="начать новую сессию")
    args = parser.parse_args()

    root = Path(__file__).resolve().parents[1]
    session_file = root / args.session
    sid = _session_id(session_file, args.new)
    result = _post_json("/api/agent/chat", {"session_id": sid, "message": args.message, "form": {}})

    out = root / args.out
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"engine={result.get('engine')} model={result.get('model_used')} "
          f"calls={result.get('llm_calls')} usage={result.get('usage')}")
    print("tools:", " -> ".join(result.get("tool_trace") or []))
    print(f"saved: {out}")
    return 0 if result.get("engine") == "llm" else 2


if __name__ == "__main__":
    sys.exit(main())

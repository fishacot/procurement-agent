"""Отправка формы на локальном сайте (HTTP, как браузер). Требует запущенный run.py."""
from __future__ import annotations

import json
import re
import sys
import time
import urllib.parse
import urllib.request
from pathlib import Path


def _post_form(procedure: str, docs: Path, bids: Path) -> str:
    body = urllib.parse.urlencode(
        {
            "procedure": procedure,
            "docs": str(docs.resolve()),
            "bids": str(bids.resolve()),
            "template": "auto",
            "executor": "",
            "initiator": "",
            "event_date": "",
        }
    ).encode("utf-8")
    req = urllib.request.Request(
        "http://127.0.0.1:8443/analyze",
        data=body,
        method="POST",
        headers={"Content-Type": "application/x-www-form-urlencoded"},
    )
    with urllib.request.urlopen(req, timeout=120) as resp:
        final_url = resp.url
        html = resp.read().decode("utf-8", errors="replace")
    m = re.search(r"/job/([a-f0-9]+)", final_url) or re.search(r"/job/([a-f0-9]+)", html)
    if not m:
        raise RuntimeError(f"Не удалось получить job id (url={final_url})")
    return m.group(1)


def _poll_job(job_id: str, timeout_sec: int = 600) -> dict:
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        with urllib.request.urlopen(f"http://127.0.0.1:8443/api/job/{job_id}", timeout=30) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        if data.get("status") == "done":
            return data
        if data.get("status") == "error":
            raise RuntimeError(data.get("error") or "job error")
        time.sleep(2)
    raise TimeoutError("job timeout")


def main() -> int:
    if len(sys.argv) < 4:
        print("Usage: site_submit_procedure.py <COM> <docs_dir> <bids_dir>")
        return 2
    procedure, docs, bids = sys.argv[1], Path(sys.argv[2]), Path(sys.argv[3])
    job_id = _post_form(procedure, docs, bids)
    print(f"job {job_id} started")
    result = _poll_job(job_id)
    print(f"OK procedure={result.get('procedure')} report=http://127.0.0.1:8443/report/{procedure}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print("FAIL", exc)
        raise SystemExit(1)

from __future__ import annotations

import threading
import traceback
import uuid
from dataclasses import dataclass, field
from pathlib import Path

from agent.pipeline import ProcLogger, run_analysis
from agent.storage import InputError, procedure_dir


@dataclass
class Job:
    id: str
    procedure: str
    status: str = "running"
    messages: list[str] = field(default_factory=list)
    error: str = ""


_JOBS: dict[str, Job] = {}
_LOCK = threading.Lock()


def start_job(
    *,
    procedure: str,
    docs: Path,
    bids: Path,
    template_mode: str,
    executor: str,
    initiator: str,
    event_date: str,
) -> Job:
    job = Job(id=uuid.uuid4().hex[:12], procedure=procedure)
    with _LOCK:
        _JOBS[job.id] = job
    thread = threading.Thread(
        target=_run,
        kwargs={
            "job": job,
            "procedure": procedure,
            "docs": docs,
            "bids": bids,
            "template_mode": template_mode,
            "executor": executor,
            "initiator": initiator,
            "event_date": event_date,
        },
        daemon=True,
    )
    thread.start()
    return job


def get_job(job_id: str) -> Job | None:
    with _LOCK:
        return _JOBS.get(job_id)


def _run(**kwargs) -> None:
    job: Job = kwargs["job"]
    log_path = procedure_dir(job.procedure) / "log" / "run.log"
    log_path.parent.mkdir(parents=True, exist_ok=True)
    log_path.write_text("", encoding="utf-8")

    def sink(line: str) -> None:
        with _LOCK:
            job.messages.append(line)

    logger = ProcLogger(log_path, sink)
    try:
        run_analysis(
            procedure=kwargs["procedure"],
            docs_src=kwargs["docs"],
            bids_src=kwargs["bids"],
            template_mode=kwargs["template_mode"],
            executor=kwargs["executor"],
            initiator=kwargs["initiator"],
            event_date=kwargs["event_date"],
            logger=logger,
        )
    except InputError as exc:
        logger.line(str(exc))
        with _LOCK:
            job.status = "error"
            job.error = str(exc)
        return
    except Exception as exc:
        logger.line(traceback.format_exc())
        with _LOCK:
            job.status = "error"
            job.error = f"Разбор остановился: {exc}"
        return
    with _LOCK:
        job.status = "done"


def snapshot(job: Job) -> dict[str, object]:
    with _LOCK:
        return {
            "id": job.id,
            "procedure": job.procedure,
            "status": job.status,
            "messages": list(job.messages),
            "error": job.error,
        }

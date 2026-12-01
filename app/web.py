from __future__ import annotations

import json
import hashlib
import os
import re
import secrets
import shutil
import threading
import time
import uuid
from collections import deque
from io import BytesIO
from pathlib import Path

from flask import Flask, abort, g, redirect, render_template, request, send_file, send_from_directory, session as browser_session, url_for

from agent.format_ru import fmt_money, fmt_pct
from agent.extract.readers import ocr_capability
from agent.storage import (
    InputError,
    ensure_distinct,
    local_directory,
    normalize_procedure,
    procedure_dir,
)
from app.demo_fixture import demo_form, demo_paths
from app.config import DATA_ROOT, ROOT
from app.sso_sources import assigned_sources
from app.jobs import get_job, snapshot, start_job
from app.operator import create_session, llm_configured, run_turn
from app.operator.llm import LlmError
from app.operator.service import get_session
from app.operator.settings import DEFAULT_PROMPT_VERSION, active_model, active_provider, provider_configuration_error, provider_display_name, provider_is_remote
from app.operator.model_catalog import fetch_model_ids
from app.operator.mission import user_mission_message
from app.operator.report_chat import ReportChatError, answer_report_question
from app.operator.prompts import available_versions
from app.operator.usage_ledger import UsageLedgerError, finalize_usage, track_usage, usage_summary

_ACCESS_LOCK = threading.Lock()
CHAT_MESSAGE_MAX_CHARS = 20_000
CHAT_REQUESTS_PER_MINUTE = 30


def create_app(*, sso_transport=None) -> Flask:
    auth_provider = os.environ.get("AUTH_PROVIDER", "dev").strip().lower()
    if auth_provider not in {"dev", "sso"}:
        raise RuntimeError("AUTH_PROVIDER должен быть dev или sso.")
    sso_enabled = auth_provider == "sso"
    if not sso_enabled and (DATA_ROOT / "auth" / "state.sqlite3").exists():
        raise RuntimeError("AUTH_PROVIDER=dev: используйте отдельное хранилище без данных SSO")

    app = Flask(__name__, template_folder="templates", static_folder="static")
    # A per-process random key is safe for the local single-process test server.
    # Production and multi-worker deployments must provide one stable secret.
    configured_secret = "" if sso_enabled else (os.environ.get("FLASK_SECRET_KEY") or "").strip()
    if configured_secret and len(configured_secret) < 32:
        raise RuntimeError("FLASK_SECRET_KEY must contain at least 32 characters")
    app.secret_key = configured_secret or secrets.token_hex(32)
    app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax")
    app.config["MAX_CONTENT_LENGTH"] = 256 * 1024
    app.json.ensure_ascii = False
    app.jinja_env.filters["money"] = fmt_money
    app.jinja_env.filters["pct"] = fmt_pct

    auth_store = None
    if sso_enabled:
        from app.auth import install_sso

        root_env = os.environ.get("PROCUREMENT_DATA_ROOT", "")
        requested_root = Path(root_env).expanduser()
        if not requested_root.is_absolute() or requested_root.resolve() != DATA_ROOT or DATA_ROOT.is_relative_to(ROOT):
            raise RuntimeError("AUTH_PROVIDER=sso: задайте отдельный абсолютный PROCUREMENT_DATA_ROOT вне репозитория")
        auth_store = install_sso(app, DATA_ROOT, transport=sso_transport)

    @app.get("/health")
    def health():
        return {"status": "ok"}

    @app.errorhandler(413)
    def request_too_large(_error):
        return {"error": "request_too_large", "reply": "Размер запроса превышает лимит 256 КиБ."}, 413

    review_owners: dict[str, str] = {}
    app.extensions["review_owners"] = review_owners
    procedure_owners = auth_store if auth_store else {}
    app.extensions["procedure_owners"] = procedure_owners
    report_chats: dict[str, dict] = {}
    app.extensions["report_chats"] = report_chats
    chat_rate: dict[str, deque[float]] = {}
    app.extensions["chat_rate"] = chat_rate

    def browser_owner() -> str:
        if sso_enabled:
            return g.procurement_identity.owner
        owner = browser_session.get("agent_owner")
        if not isinstance(owner, str) or len(owner) < 32:
            owner = secrets.token_urlsafe(32)
            browser_session["agent_owner"] = owner
        return owner

    def procedure_history(owner: str) -> list[dict[str, str]]:
        procedures = auth_store.procedures(owner) if auth_store else None
        with _ACCESS_LOCK:
            if procedures is None:
                procedures = [procedure for procedure, current_owner in procedure_owners.items() if current_owner == owner]
            verified = {
                entry["procedure"]: artifact_id
                for artifact_id, entry in report_chats.items()
                if entry["owner"] == owner and entry.get("workbook") and not entry.get("draft_session")
            }
        rows = []
        for procedure in reversed(procedures):
            artifact_id = verified.get(procedure)
            row = {"procedure": procedure}
            if artifact_id:
                row["workbook_url"] = url_for("verified_workbook", procedure=procedure, artifact_id=artifact_id)
                row["presentation_url"] = url_for(
                    "verified_workbook", procedure=procedure, artifact_id=artifact_id, format="pptx"
                )
            else:
                try:
                    saved_report = procedure_dir(procedure) / "output" / "analysis.json"
                except InputError:
                    continue
                if saved_report.is_file():
                    row["report_url"] = url_for("report", procedure=procedure)
            rows.append(row)
        return rows

    def get_owned_chat(session_id: str, owner_id: str):
        return get_session(session_id, owner_id=owner_id)

    def chat_rate_limited(owner: str) -> bool:
        now = time.monotonic()
        keys = {f"owner:{owner}", f"ip:{request.remote_addr or 'unknown'}"}
        with _ACCESS_LOCK:
            if len(chat_rate) > 4096:
                for stale_key, stale_samples in list(chat_rate.items()):
                    while stale_samples and now - stale_samples[0] >= 60:
                        stale_samples.popleft()
                    if not stale_samples:
                        chat_rate.pop(stale_key, None)
            for key in keys:
                samples = chat_rate.setdefault(key, deque())
                while samples and now - samples[0] >= 60:
                    samples.popleft()
                if len(samples) >= CHAT_REQUESTS_PER_MINUTE:
                    return True
            for key in keys:
                chat_rate[key].append(now)
        return False

    def usage_after_request(tracker):
        try:
            return finalize_usage(tracker)
        except UsageLedgerError:
            app.logger.exception("Could not read LLM usage totals after request")
            return None, False

    @app.get("/")
    def index():
        owner = browser_owner()
        session = create_session(owner_id=owner, restricted_sources=sso_enabled)
        use_demo = not sso_enabled and request.args.get("demo") in {"1", "true", "yes"}
        form = demo_form() if use_demo and demo_form() else _blank_form()
        return render_template(
            "index.html",
            error="",
            form=form,
            history=procedure_history(owner),
            agent_session_id=session.id,
            agent_engine="llm" if llm_configured() else "disabled",
            agent_model=active_model(),
            agent_provider=provider_display_name(),
            agent_provider_is_remote=llm_configured() and provider_is_remote(),
            agent_ocr=ocr_capability(),
            agent_prompt_version=DEFAULT_PROMPT_VERSION,
            **(_index_demo_context() if not sso_enabled else {}),
        )

    @app.get("/agent")
    def agent_page():
        session = create_session(owner_id=browser_owner(), restricted_sources=sso_enabled)
        return render_template(
            "agent.html",
            session_id=session.id,
            llm_ready=llm_configured(),
            model=active_model(),
            provider_label=provider_display_name(),
            provider_is_remote=llm_configured() and provider_is_remote(),
            ocr=ocr_capability(),
            provider_error=provider_configuration_error(),
            prompt_version=DEFAULT_PROMPT_VERSION,
            prompt_versions=available_versions(),
        )

    @app.post("/api/agent/chat")
    def agent_chat():
        payload = request.get_json(silent=True)
        if not isinstance(payload, dict):
            return {"error": "invalid_request", "reply": "Ожидается JSON-объект запроса."}, 400
        session_id = payload.get("session_id")
        message = payload.get("message")
        if not isinstance(session_id, str) or not isinstance(message, str):
            return {"error": "invalid_request", "reply": "Нужны строковые поля session_id и message."}, 400
        session_id = session_id.strip()
        message = message.strip()
        if not session_id:
            return {"error": "session_required"}, 400
        owner = browser_owner()
        owned_chat = get_owned_chat(session_id, owner)
        if owned_chat is None:
            return {"error": "session_not_found", "reply": "Сессия не найдена или недоступна."}, 404
        if len(message) > CHAT_MESSAGE_MAX_CHARS:
            return {"error": "message_too_long", "reply": f"Сообщение длиннее лимита {CHAT_MESSAGE_MAX_CHARS} символов."}, 413
        if chat_rate_limited(owner):
            return {"error": "rate_limited", "reply": "Слишком много запросов. Подождите минуту и повторите."}, 429
        form_hint = payload.get("form", {})
        if form_hint is None:
            form_hint = {}
        if not isinstance(form_hint, dict):
            return {"error": "invalid_request", "reply": "Поле form должно быть JSON-объектом."}, 400
        if any(value is not None and not isinstance(value, str) for value in form_hint.values()):
            return {"error": "invalid_request", "reply": "Все значения полей form должны быть строками."}, 400
        procedure = (form_hint.get("procedure") or "").strip().upper()
        if auth_store:
            procedure = procedure or owned_chat.context.get("procedure") or ""
            if not procedure:
                return {"error": "procedure_required", "reply": "Укажите номер назначенной вам процедуры."}, 400
            try:
                procedure, docs_path, bids_path = assigned_sources(DATA_ROOT, owner, procedure)
                workspace = DATA_ROOT / "proc" / procedure
                if workspace.resolve() != workspace or (workspace / "output").resolve() != workspace / "output":
                    raise InputError("Некорректный рабочий каталог.")
                if auth_store.get(procedure) is None and workspace.exists():
                    raise InputError("У существующей процедуры не задан владелец.")
                if not auth_store.claim(procedure, owner):
                    raise InputError("Недоступная процедура.")
            except (InputError, OSError, RuntimeError):
                return {"error": "procedure_not_available", "reply": "Процедура недоступна или её папки не подготовлены."}, 404
            form_hint = {
                **{key: form_hint[key] for key in ("template", "executor", "initiator", "event_date") if key in form_hint},
                "procedure": procedure, "docs": docs_path, "bids": bids_path,
            }
        elif procedure:
            try:
                procedure = normalize_procedure(procedure)
            except InputError:
                procedure = ""
            if procedure:
                with _ACCESS_LOCK:
                    current_owner = procedure_owners.get(procedure)
                    if current_owner is not None and current_owner != owner:
                        return {"error": "procedure_not_available", "reply": "Эта процедура недоступна в текущем браузере."}, 404
                    procedure_owners[procedure] = owner
        decision_answers = payload.get("decision_answers")
        if "decision_answers" in payload and not isinstance(decision_answers, dict):
            return {"error": "invalid_request", "reply": "Ответы закупщика должны быть объектом JSON."}, 400
        turn_options = {"form_hint": form_hint}
        if decision_answers is not None:
            turn_options["decision_answers"] = decision_answers
        with track_usage(owner, "agent") as usage_tracker:
            result = run_turn(session_id, message, **turn_options)
        persistent_usage, usage_persisted = usage_after_request(usage_tracker)
        if usage_persisted is not None:
            result["persistent_usage"] = persistent_usage
            result["usage_persisted"] = usage_persisted
        workbook_path = result.pop("workbook_path", None)
        draft_path = result.pop("draft_path", None)
        session_state = get_session(session_id, owner_id=owner)
        if not procedure and session_state:
            try:
                procedure = normalize_procedure(session_state.context.get("procedure") or "")
            except InputError:
                procedure = ""
        if draft_path and result.get("decision_questions") and procedure and _owns_procedure(procedure, owner, procedure_owners):
            existing = _safe_report_workbook(procedure, draft_path)
            if existing and session_state:
                pending_digest = session_state.context.get("procurement_draft_digest")
                with _ACCESS_LOCK:
                    token = next((
                        key for key, value in report_chats.items()
                        if value.get("draft_session") == session_id and value.get("workbook_fingerprint") == pending_digest
                    ), None)
                    if not token and pending_digest and _file_fingerprint(existing) == pending_digest:
                        token = uuid.uuid4().hex
                        out = procedure_dir(procedure) / "output" / f"Черновик_{procedure}_{token}.xlsx"
                        try:
                            shutil.copyfile(existing, out)
                            if _file_fingerprint(str(out)) != pending_digest:
                                out.unlink(missing_ok=True)
                                token = None
                        except OSError:
                            token = None
                        if token:
                            while len(report_chats) >= 2048:
                                report_chats.pop(next(iter(report_chats)))
                            report_chats[token] = {
                                "owner": owner, "procedure": procedure, "draft_session": session_id,
                                "workbook": str(out), "workbook_fingerprint": pending_digest,
                            }
                if token:
                    result["draft_url"] = url_for("verified_workbook", procedure=procedure, artifact_id=token)
        docs_path = (session_state.context.get("docs") or "").strip() if session_state else ""
        bids_path = (session_state.context.get("bids") or "").strip() if session_state else ""
        review_ready = bool((result.get("review") or {}).get("ready"))
        safe_workbook = _safe_report_workbook(procedure, workbook_path) if procedure and review_ready else None
        workbook_fingerprint = _file_fingerprint(safe_workbook)
        source_fingerprint = _source_fingerprint(docs_path, bids_path)
        chat_candidate = review_ready
        reviewed_fingerprint = (result.get("review") or {}).get("workbook_sha256")
        workbook_verified = bool(safe_workbook and workbook_fingerprint and workbook_fingerprint == reviewed_fingerprint)
        if workbook_verified and docs_path and bids_path and source_fingerprint:
            token = uuid.uuid4().hex
            report_state = {
                "procedure": procedure,
                "artifact": "Итоговый Excel-свод",
                "review": result.get("review") or {},
            }
            report_json = json.dumps(report_state, ensure_ascii=False, separators=(",", ":"))
            with _ACCESS_LOCK:
                while len(report_chats) >= 2048:
                    report_chats.pop(next(iter(report_chats)))
                report_chats[token] = {
                    "owner": owner,
                    "procedure": procedure,
                    "report_fingerprint": hashlib.sha256(report_json.encode("utf-8")).hexdigest(),
                    "report": report_state,
                    "docs": docs_path,
                    "bids": bids_path,
                    "source_fingerprint": source_fingerprint,
                    "workbook": safe_workbook,
                    "workbook_fingerprint": workbook_fingerprint,
                    "messages": [],
                    "usage_total": {},
                    "busy": False,
                }
            result["report_chat_id"] = token
            result["report_chat_procedure"] = procedure
            result["workbook_url"] = url_for("verified_workbook", procedure=procedure, artifact_id=token)
            result["presentation_url"] = url_for("verified_workbook", procedure=procedure, artifact_id=token, format="pptx")
        elif procedure and chat_candidate:
            if not workbook_verified:
                result["report_chat_unavailable"] = (
                    "Чат уточнений не открылся: итоговую книгу не удалось найти или проверить. "
                    "Откройте ревью результата и проверьте штатный файл свода в папке output процедуры "
                    "или его копию на рабочем столе."
                )
            else:
                result["report_chat_unavailable"] = (
                    "Чат уточнений не открылся: не удалось проверить обе исходные папки docs и bids. "
                    "Проверьте пути к папкам и повторите прогон."
                )
        review_id = ((result.get("review") or {}).get("url") or "").rsplit("/", 1)[-1]
        if re.fullmatch(r"[0-9a-f]{32}", review_id):
            review_owners[review_id] = owner
        return result

    @app.get("/api/agent/config")
    def agent_config():
        return {
            "llm_ready": llm_configured(),
            "model": active_model(),
            "provider": active_provider(),
            "provider_error": provider_configuration_error(),
            "models_available": fetch_model_ids(),
            "prompt_versions": available_versions(),
            "prompt_version": DEFAULT_PROMPT_VERSION,
            "ocr": ocr_capability(),
        }

    @app.get("/api/agent/usage")
    def agent_usage():
        try:
            totals = usage_summary(owner_id=browser_owner())
        except UsageLedgerError:
            app.logger.exception("Could not read LLM usage totals")
            return {"error": "usage_unavailable", "reply": "Счётчик токенов сейчас недоступен."}, 503
        response = app.response_class(
            response=json.dumps(totals, ensure_ascii=False),
            status=200,
            mimetype="application/json",
        )
        response.headers["Cache-Control"] = "no-store"
        return response

    @app.get("/api/agent/reviews/<review_id>")
    def agent_review(review_id: str):
        if not re.fullmatch(r"[0-9a-f]{32}", review_id):
            abort(404)
        if review_owners.get(review_id) != browser_owner():
            abort(404)
        return send_from_directory(DATA_ROOT / "reviews", f"{review_id}.html")

    @app.post("/api/agent/mission-text")
    def agent_mission_text():
        payload = request.get_json(silent=True) or {}
        if not isinstance(payload, dict):
            return {"error": "invalid_request", "reply": "Ожидается JSON-объект запроса."}, 400
        form = payload.get("form") or {}
        if not isinstance(form, dict):
            return {"error": "invalid_request", "reply": "Ожидается объект form."}, 400
        if sso_enabled:
            try:
                procedure = normalize_procedure(form.get("procedure") or "")
            except (InputError, AttributeError, TypeError):
                return {"error": "procedure_required", "reply": "Укажите номер процедуры."}, 400
            return {"message": f"Выполни полный разбор новой закупки {procedure} по двум назначенным папкам."}
        message = user_mission_message(
            procedure=(form.get("procedure") or "").strip() or None,
            docs=(form.get("docs") or "").strip() or None,
            bids=(form.get("bids") or "").strip() or None,
            template=(form.get("template") or "auto").strip() or "auto",
        )
        return {"message": message}

    @app.post("/analyze")
    def analyze():
        """Разбор только через ИИ-оператор (чат). Прямой запуск формы отключён."""
        form = _read_form(request.form)
        owner = browser_owner()
        session = create_session(owner_id=owner, restricted_sources=sso_enabled)
        return render_template(
            "index.html",
            error=(
                "Разбор закупок запускается только через ИИ-оператор: "
                "заполните поля и нажмите «Запустить разбор» в карточке процедуры."
            ),
            form=form,
            history=procedure_history(owner),
            agent_session_id=session.id,
            agent_engine="llm" if llm_configured() else "disabled",
            agent_model=active_model(),
            agent_provider=provider_display_name(),
            agent_provider_is_remote=llm_configured() and provider_is_remote(),
            agent_ocr=ocr_capability(),
            agent_prompt_version=DEFAULT_PROMPT_VERSION,
            **(_index_demo_context() if not sso_enabled else {}),
        ), 400

    @app.get("/job/<job_id>")
    def job_page(job_id: str):
        job = get_job(job_id)
        if job is None or procedure_owners.get(job.procedure) != browser_owner():
            abort(404)
        return render_template("job.html", job=snapshot(job))

    @app.get("/api/job/<job_id>")
    def job_api(job_id: str):
        job = get_job(job_id)
        if job is None or procedure_owners.get(job.procedure) != browser_owner():
            abort(404)
        return snapshot(job)

    @app.get("/report/<procedure>")
    def report(procedure: str):
        owner = browser_owner()
        try:
            procedure = normalize_procedure(procedure)
        except InputError:
            abort(404)
        if not _owns_procedure(procedure, owner, procedure_owners):
            abort(404)
        data = _load(procedure)
        if data is None:
            abort(404)
        report_json = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
        report_fingerprint = hashlib.sha256(report_json.encode("utf-8")).hexdigest()
        docs_path, bids_path = _report_source_paths(procedure)
        source_fingerprint = _source_fingerprint(docs_path, bids_path)
        if source_fingerprint is None:
            docs_path, bids_path = None, None
        chat_id = uuid.uuid4().hex
        with _ACCESS_LOCK:
            while len(report_chats) >= 2048:
                report_chats.pop(next(iter(report_chats)))
            report_chats[chat_id] = {
                "owner": owner, "procedure": data.get("procedure") or procedure,
                "report_fingerprint": report_fingerprint,
                "docs": docs_path, "bids": bids_path,
                "source_fingerprint": source_fingerprint,
                "messages": [], "usage_total": {}, "busy": False,
            }
        return render_template(
            "report.html", a=data, standalone=False, css="", report_chat_id=chat_id,
            report_chat_ready=llm_configured(), report_sources_available=bool(docs_path and bids_path),
            agent_provider_is_remote=llm_configured() and provider_is_remote(),
            agent_ocr=ocr_capability(),
        )

    @app.get("/api/report/<procedure>/workbook/<artifact_id>")
    def verified_workbook(procedure: str, artifact_id: str):
        owner = browser_owner()
        with _ACCESS_LOCK:
            artifact = report_chats.get(artifact_id)
        if (
            not artifact or artifact["owner"] != owner or artifact["procedure"] != procedure
            or not artifact.get("workbook") or not _owns_procedure(procedure, owner, procedure_owners)
        ):
            abort(404)
        path = Path(artifact["workbook"])
        try:
            content = path.read_bytes()
        except OSError:
            abort(409)
        if artifact.get("draft_session"):
            if request.args.get("format") == "pptx":
                abort(404)
            if hashlib.sha256(content).hexdigest() != artifact["workbook_fingerprint"]:
                abort(409)
            return send_file(BytesIO(content), as_attachment=True, download_name=f"Черновик_{procedure}.xlsx")
        if (
            hashlib.sha256(content).hexdigest() != artifact["workbook_fingerprint"]
            or _source_fingerprint(artifact["docs"], artifact["bids"]) != artifact["source_fingerprint"]
        ):
            abort(409)
        if request.args.get("format") == "pptx":
            from app.operator.report_presentation import build_report_presentation

            return send_file(
                build_report_presentation(content, procedure), as_attachment=True,
                download_name=f"Презентация_Свод_{procedure}.pptx",
            )
        return send_file(BytesIO(content), as_attachment=True, download_name=path.name)

    @app.post("/api/report/<procedure>/chat")
    def report_chat(procedure: str):
        owner = browser_owner()
        try:
            procedure = normalize_procedure(procedure)
        except InputError:
            abort(404)
        if not _owns_procedure(procedure, owner, procedure_owners):
            abort(404)
        payload = request.get_json(silent=True)
        if not isinstance(payload, dict):
            return {"error": "invalid_request", "reply": "Ожидается JSON-объект запроса."}, 400
        chat_id = payload.get("chat_id")
        message = payload.get("message")
        if not isinstance(chat_id, str) or not isinstance(message, str):
            return {"error": "invalid_request", "reply": "Нужны строковые поля chat_id и message."}, 400
        with _ACCESS_LOCK:
            chat = report_chats.get(chat_id)
            if not chat or chat["owner"] != owner or chat["procedure"] != procedure or chat.get("draft_session"):
                abort(404)
        message = message.strip()
        if not message:
            return {"error": "empty_message", "reply": "Введите вопрос."}, 400
        report_message_max = 8_000
        if len(message) > report_message_max:
            return {"error": "message_too_long", "reply": f"Сообщение длиннее лимита {report_message_max} символов."}, 413
        if chat_rate_limited(owner):
            return {"error": "rate_limited", "reply": "Слишком много запросов. Подождите минуту и повторите."}, 429
        if not llm_configured():
            return {"error": "llm_required", "reply": "LLM не настроена. После настройки API чат по отчёту станет доступен."}, 503

        workbook_chat = bool(chat.get("workbook"))
        if workbook_chat:
            data = chat["report"]
            current_workbook_fingerprint = _file_fingerprint(chat["workbook"])
            if current_workbook_fingerprint is None or current_workbook_fingerprint != chat["workbook_fingerprint"]:
                return {"error": "workbook_changed", "reply": "Итоговый свод изменился после открытия чата. Обновите страницу и запустите уточнение для актуальной версии."}, 409
        else:
            data = _load(procedure)
            if data is None:
                abort(404)
            report_json = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
            fingerprint = hashlib.sha256(report_json.encode("utf-8")).hexdigest()
            if fingerprint != chat["report_fingerprint"]:
                return {"error": "report_changed", "reply": "Отчёт изменился после открытия страницы. Обновите страницу, чтобы начать чат по актуальной версии."}, 409
        if workbook_chat:
            current_docs, current_bids = chat["docs"], chat["bids"]
        else:
            current_docs, current_bids = _report_source_paths(procedure)
            if current_docs is None or current_bids is None:
                current_docs, current_bids = None, None
        current_source_fingerprint = _source_fingerprint(current_docs, current_bids)
        if (current_docs, current_bids) != (chat["docs"], chat["bids"]) or current_source_fingerprint != chat["source_fingerprint"]:
            return {"error": "sources_changed", "reply": "Исходные папки изменились после открытия страницы. Обновите её, чтобы начать чат по актуальным файлам."}, 409
        report_json = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
        if len(report_json) > 100_000:
            return {"error": "report_too_large", "reply": "Отчёт слишком большой для этого чата. Уточните вопрос в основном чате оператора."}, 413
        with _ACCESS_LOCK:
            if chat["busy"]:
                return {"error": "chat_busy", "reply": "Предыдущий вопрос ещё обрабатывается. Дождитесь ответа и повторите."}, 409
            chat["busy"] = True
        try:
            with track_usage(owner, "report_chat") as usage_tracker:
                response = answer_report_question(
                    procedure=procedure,
                    report=data,
                    docs=chat["docs"],
                    bids=chat["bids"],
                    workbook_path=chat.get("workbook"),
                    history=chat["messages"],
                    question=message,
                )
            persistent_usage, usage_persisted = usage_after_request(usage_tracker)
            if usage_persisted is not None:
                response["persistent_usage"] = persistent_usage
                response["usage_persisted"] = usage_persisted
            current_docs, current_bids = (chat["docs"], chat["bids"]) if workbook_chat else _report_source_paths(procedure)
            current_source_fingerprint = _source_fingerprint(current_docs, current_bids)
            current_report = chat["report"] if workbook_chat else _load(procedure)
            current_report_fingerprint = (
                hashlib.sha256(json.dumps(current_report, ensure_ascii=False, separators=(",", ":")).encode("utf-8")).hexdigest()
                if current_report is not None else None
            )
            current_workbook_fingerprint = _file_fingerprint(chat["workbook"]) if workbook_chat else None
            if (
                current_report_fingerprint != chat["report_fingerprint"]
                or (current_docs, current_bids) != (chat["docs"], chat["bids"])
                or current_source_fingerprint != chat["source_fingerprint"]
                or (workbook_chat and current_workbook_fingerprint != chat["workbook_fingerprint"])
            ):
                return {"error": "context_changed", "reply": "Отчёт или исходные папки изменились во время ответа. Не использую полученный ответ; обновите страницу и повторите вопрос."}, 409
            answer = response["reply"]
            with _ACCESS_LOCK:
                chat["messages"].extend([{"role": "user", "content": message}, {"role": "assistant", "content": answer.strip()}])
                chat["messages"] = chat["messages"][-10:]
                totals = chat.setdefault("usage_total", {})
                for key in ("prompt_tokens", "completion_tokens", "total_tokens"):
                    value = (response.get("usage") or {}).get(key)
                    if isinstance(value, int) and value >= 0:
                        totals[key] = totals.get(key, 0) + value
                response["session_usage"] = dict(totals)
        except (LlmError, ReportChatError, IndexError, KeyError, TypeError, ValueError) as exc:
            return {"error": "llm_error", "reply": str(exc)}, 502
        finally:
            with _ACCESS_LOCK:
                chat["busy"] = False
        return response

    @app.get("/download/<procedure>/<kind>")
    def download(procedure: str, kind: str):
        if not _owns_procedure(procedure, browser_owner(), procedure_owners):
            abort(404)
        names = {
            "xlsx": "Свод_{0}.xlsx",
            "pptx": "Презентация_Свод_{0}.pptx",
            "html": "Свод_{0}.html",
            "txt": "Черновики_{0}.txt",
        }
        if kind not in names:
            abort(404)
        try:
            folder = procedure_dir(procedure) / "output"
        except InputError:
            abort(404)
        filename = names[kind].format(procedure_dir(procedure).name)
        if not (folder / filename).is_file():
            abort(404)
        return send_from_directory(folder, filename, as_attachment=True)

    return app


def _index_demo_context() -> dict[str, object]:
    df = demo_form()
    return {
        "demo_available": demo_paths() is not None,
        "demo_procedure": df["procedure"] if df else "",
    }


def _blank_form() -> dict[str, str]:
    return {
        "procedure": "",
        "docs": "",
        "bids": "",
        "template": "auto",
        "executor": "",
        "initiator": "",
        "event_date": "",
    }


def _read_form(source) -> dict[str, str]:
    form = _blank_form()
    for key in form:
        form[key] = (source.get(key) or "").strip()
    if not form["template"]:
        form["template"] = "auto"
    return form


def _owns_procedure(procedure: str, owner: str, ownership) -> bool:
    try:
        normalized = normalize_procedure(procedure)
    except InputError:
        return False
    with _ACCESS_LOCK:
        return ownership.get(normalized) == owner


def _load(procedure: str) -> dict | None:
    try:
        path = procedure_dir(procedure) / "output" / "analysis.json"
    except InputError:
        return None
    if not path.is_file():
        return None
    return json.loads(path.read_text(encoding="utf-8"))


def _file_fingerprint(raw: str | None) -> str | None:
    if not raw:
        return None
    try:
        path = Path(raw).resolve(strict=True)
        digest = hashlib.sha256()
        with path.open("rb") as stream:
            for chunk in iter(lambda: stream.read(1024 * 1024), b""):
                digest.update(chunk)
        return digest.hexdigest()
    except (OSError, RuntimeError, ValueError):
        return None


def _safe_report_workbook(procedure: str, raw: str | None) -> str | None:
    """Allow only this procedure's output workbook or its canonical desktop copy."""
    if not raw:
        return None
    try:
        candidate = Path(raw).expanduser().resolve(strict=True)
        if not candidate.is_file() or candidate.suffix.lower() != ".xlsx":
            return None
        try:
            root = procedure_dir(procedure).resolve(strict=True)
            output = (root / "output").resolve(strict=False)
            candidate.relative_to(output)
            return str(candidate)
        except (InputError, OSError, RuntimeError, ValueError):
            pass
        desktop_copy = (Path.home() / "Desktop" / f"Свод_{procedure}.xlsx").resolve(strict=False)
        return str(candidate) if candidate == desktop_copy else None
    except (OSError, RuntimeError, ValueError):
        return None


def _report_source_paths(procedure: str) -> tuple[str | None, str | None]:
    """Return only the canonical docs/bids folders contained in this procedure store."""
    try:
        root = procedure_dir(procedure).resolve(strict=True)
        paths = [(root / name).resolve(strict=True) for name in ("docs", "bids")]
        for path in paths:
            path.relative_to(root)
            if not path.is_dir():
                return None, None
        return str(paths[0]), str(paths[1])
    except (InputError, OSError, RuntimeError, ValueError):
        return None, None


def _source_fingerprint(docs: str | None, bids: str | None) -> str | None:
    """Fingerprint source directory listings and file metadata without reading full contents."""
    if not docs or not bids:
        return None
    digest = hashlib.sha256()
    try:
        for root_raw in (docs, bids):
            root = Path(root_raw).resolve(strict=True)
            digest.update(str(root).encode("utf-8", errors="surrogatepass"))
            for directory, names, files in os.walk(root, followlinks=False):
                base = Path(directory)
                names[:] = sorted(name for name in names if not (base / name).is_symlink())
                for name in sorted(files):
                    path = base / name
                    if path.is_symlink():
                        continue
                    stat = path.stat()
                    rel = path.relative_to(root).as_posix()
                    digest.update(f"{rel}\0{stat.st_size}\0{stat.st_mtime_ns}\0{stat.st_ctime_ns}\n".encode("utf-8", errors="surrogatepass"))
        return digest.hexdigest()
    except (OSError, RuntimeError, ValueError):
        return None

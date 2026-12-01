from __future__ import annotations

import hmac
import os
import secrets
from types import SimpleNamespace

from flask import abort, g, redirect, render_template, request, session, url_for

from app.auth_store import AuthStore, owner_id


def _safe_return(value):
    return value if value in {"/", "/agent"} else "/"


def _endpoint_value(name):
    value = os.environ.get(name, "").strip()
    if not value:
        raise RuntimeError(f"AUTH_PROVIDER=sso: задайте {name}")
    return value


def install_sso(app, data_path, *, transport=None):
    from app.adapters.keycloak.real import Keycloak, https_url

    issuer = _endpoint_value("SSO_ISSUER").rstrip("/")
    client_id = _endpoint_value("SSO_CLIENT_ID")
    client_secret = _endpoint_value("SSO_CLIENT_SECRET")
    redirect_uri = _endpoint_value("SSO_REDIRECT_URI")
    session_secret = _endpoint_value("SESSION_SECRET")
    return_uri = os.environ.get("SSO_POST_LOGOUT_REDIRECT_URI", "").strip()
    ca_bundle = os.environ.get("SSO_CA_BUNDLE", "").strip() or None
    scope = os.environ.get("SSO_SCOPES", "openid profile email").split()
    if len(session_secret) < 32 or hmac.compare_digest(session_secret, client_secret):
        raise RuntimeError("AUTH_PROVIDER=sso: SESSION_SECRET должен быть отдельным секретом от 32 символов")
    if "openid" not in scope or "offline_access" in scope:
        raise RuntimeError("AUTH_PROVIDER=sso: неверный состав SSO_SCOPES")
    try:
        https_url(issuer).port
        callback = https_url(redirect_uri)
        if callback.path != "/auth/callback":
            raise ValueError()
        if return_uri:
            target = https_url(return_uri)
            if (target.hostname, target.port or 443, target.path) != (
                callback.hostname, callback.port or 443, "/auth/signed-out",
            ):
                raise ValueError()
    except ValueError:
        raise RuntimeError("AUTH_PROVIDER=sso: проверьте HTTPS-адреса SSO_ISSUER и redirect URI") from None

    app.config.update(
        SECRET_KEY=session_secret,
        SESSION_COOKIE_NAME="__Host-procurement-sso",
        SESSION_COOKIE_SECURE=True,
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SAMESITE="Lax",
        SESSION_COOKIE_PATH="/",
    )
    store = AuthStore(data_path / "auth" / "state.sqlite3")
    provider = Keycloak(issuer=issuer, client_id=client_id, client_secret=client_secret,
                        redirect_uri=redirect_uri, scope=" ".join(scope), ca_bundle=ca_bundle, transport=transport)

    public = {"sso_login", "sso_callback", "sso_signed_out", "health", "static"}

    def audit(event):
        # No identity, token, callback URL or upstream error body in authentication logs.
        app.logger.warning("sso %s", event)

    def failure(status=400):
        audit("login_failed")
        if status == 503:
            message = "Корпоративный вход недоступен. Попробуйте позже."
        else:
            message = "Не удалось завершить вход. Начните заново."
        return render_template("auth.html", message=message), status

    @app.before_request
    def authenticate():
        if request.endpoint in public:
            return None
        sid = session.get("sso_sid")
        entry = store.session(sid) if isinstance(sid, str) else None
        if entry is None:
            session.pop("sso_sid", None)
            audit("access_denied")
            if request.path.startswith("/api/"):
                return {"error": "authentication_required", "reply": "Войдите снова через корпоративный аккаунт."}, 401
            if request.method not in {"GET", "HEAD"}:
                abort(401)
            return redirect(url_for("sso_login", next=_safe_return(request.path)))
        g.procurement_identity = SimpleNamespace(owner=entry[0], csrf=entry[1])
        if request.method not in {"GET", "HEAD", "OPTIONS"}:
            submitted = request.headers.get("X-CSRF-Token") or request.form.get("csrf_token") or ""
            if not hmac.compare_digest(submitted.encode(), entry[1].encode()):
                audit("csrf_denied")
                if request.path.startswith("/api/"):
                    return {"error": "csrf_invalid", "reply": "Обновите страницу и повторите запрос."}, 403
                abort(403)
        return None

    @app.after_request
    def protect_response(response):
        if request.endpoint != "static":
            response.headers["Cache-Control"] = "no-store"
            response.headers["Referrer-Policy"] = "no-referrer"
        return response

    @app.context_processor
    def auth_context():
        identity = g.get("procurement_identity")
        return {"sso_mode": True, "csrf_token": identity.csrf if identity else None}

    @app.get("/auth/login")
    def sso_login():
        browser = session.get("sso_attempt")
        if not isinstance(browser, str):
            browser = secrets.token_urlsafe(32)
            session["sso_attempt"] = browser
        state = secrets.token_urlsafe(32)
        nonce = secrets.token_urlsafe(32)
        verifier = secrets.token_urlsafe(64)
        try:
            url = provider.authorize(state, nonce, verifier)
        except Exception:
            return failure(503)
        store.begin(state, browser, nonce, verifier, _safe_return(request.args.get("next")))
        return redirect(url)

    @app.get("/auth/callback")
    def sso_callback():
        state_values = request.args.getlist("state")
        code_values = request.args.getlist("code")
        browser = session.get("sso_attempt")
        if len(state_values) != 1 or len(state_values[0]) > 128 or not isinstance(browser, str):
            return failure()
        entry = store.consume(state_values[0], browser)
        callback_issuers = request.args.getlist("iss")
        if (entry is None or request.args.get("error") or len(code_values) != 1 or not code_values[0]
                or len(code_values[0]) > 4096 or (callback_issuers and callback_issuers != [issuer])):
            return failure()
        nonce, verifier, target = entry
        try:
            verified_issuer, subject, expires = provider.exchange(code_values[0], nonce, verifier)
            sid = store.create_session(owner_id(verified_issuer, subject), expires)
        except Exception:
            return failure()
        previous = session.get("sso_sid")
        if isinstance(previous, str):
            store.revoke(previous)
        session.clear()
        session["sso_sid"] = sid
        audit("login_ok")
        return redirect(target)

    @app.post("/auth/logout")
    def sso_logout():
        store.revoke(session["sso_sid"])
        session.clear()
        audit("logout_ok")
        if return_uri:
            try:
                target = provider.logout_url(return_uri)
            except Exception:
                audit("provider_logout_unavailable")
            else:
                if target:
                    return redirect(target, code=303)
        return redirect(url_for("sso_signed_out"), code=303)

    @app.get("/auth/signed-out")
    def sso_signed_out():
        return render_template("auth.html", message="Вы вышли из кабинета закупок.")

    return store

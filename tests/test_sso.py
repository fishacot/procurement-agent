import base64
import hashlib
import os
import re
import secrets
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch
from urllib.parse import parse_qs, urlsplit

import httpx
from joserfc import jwt
from joserfc.jwk import RSAKey

from app.auth_store import owner_id
from app.web import create_app


ISSUER = "https://idp.invalid/auth/realms/test"
SITE = "https://procurement.invalid"
PROCEDURE = "COM11111111111"


class MockKeycloak:
    """Local HTTP fixture for the actual Authlib client and signed-token verification."""

    def __init__(self):
        self.key = RSAKey.generate_key(2048, parameters={"kid": "mock-key"})
        self.wrong = RSAKey.generate_key(2048, parameters={"kid": "mock-key"})
        self.id_claims = {}
        self.logins = {}
        self.fail_discovery = False
        self.override_endpoint = None
        self.wrong_signature = False
        self.exchanges = 0

    def handle(self, request):
        path = str(request.url)
        if path == ISSUER + "/.well-known/openid-configuration":
            if self.fail_discovery:
                raise httpx.ConnectError("synthetic transport failure", request=request)
            return httpx.Response(200, json={
                "issuer": ISSUER,
                "authorization_endpoint": self.override_endpoint or ISSUER + "/authorize",
                "token_endpoint": ISSUER + "/token",
                "jwks_uri": ISSUER + "/certs",
                "end_session_endpoint": ISSUER + "/logout",
                "id_token_signing_alg_values_supported": ["RS256"],
            })
        if path == ISSUER + "/certs":
            assert "authorization" not in request.headers
            return httpx.Response(200, json={"keys": [self.key.as_dict(private=False)]})
        if path == ISSUER + "/token":
            self.exchanges += 1
            form = parse_qs(request.content.decode())
            params, subject = self.logins.pop(form["code"][0])
            verifier = form["code_verifier"][0]
            received = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).decode().rstrip("=")
            assert params["code_challenge"] == [received]
            assert form["redirect_uri"] == [SITE + "/auth/callback"]
            assert request.headers.get("authorization", "").startswith("Basic ")
            now = int(time.time())
            claims = {
                "iss": ISSUER, "sub": subject, "aud": "procurement",
                "iat": now, "exp": now + 600, "nonce": params["nonce"][0], "email": "same@example.invalid",
            } | self.id_claims
            key = self.wrong if self.wrong_signature else self.key
            token = jwt.encode({"alg": "RS256", "kid": "mock-key"}, claims, key)
            return httpx.Response(200, json={"id_token": token, "access_token": secrets.token_urlsafe(20), "token_type": "Bearer"})
        raise AssertionError(f"Unexpected mock request to {request.url.host}")


class SsoTest(unittest.TestCase):
    def setUp(self):
        self.directory = self.enterContext(tempfile.TemporaryDirectory())
        self.root = Path(self.directory).resolve()
        self.idp = MockKeycloak()
        self.env = {
            "AUTH_PROVIDER": "sso", "PROCUREMENT_DATA_ROOT": str(self.root),
            "SSO_ISSUER": ISSUER, "SSO_CLIENT_ID": "procurement", "SSO_CLIENT_SECRET": secrets.token_urlsafe(32),
            "SESSION_SECRET": secrets.token_urlsafe(48), "SSO_POST_LOGOUT_REDIRECT_URI": SITE + "/auth/signed-out",
            "SSO_REDIRECT_URI": SITE + "/auth/callback", "SSO_CA_BUNDLE": "",
            "SSO_SCOPES": "openid profile email", "LLM_ENABLED": "0",
        }
        self.enterContext(patch.dict(os.environ, self.env))
        self.enterContext(patch("app.web.DATA_ROOT", self.root))
        self.enterContext(patch("agent.storage.DATA_ROOT", self.root / "proc"))
        self.app = create_app(sso_transport=httpx.MockTransport(self.idp.handle))
        self.app.testing = True
        self.client = self.app.test_client()

    def start(self, client, subject="employee-a", target="/agent"):
        start = client.get("/auth/login", base_url=SITE, query_string={"next": target})
        self.assertEqual(start.status_code, 302)
        params = parse_qs(urlsplit(start.location).query)
        self.assertEqual(params["code_challenge_method"], ["S256"])
        self.assertEqual(params["response_type"], ["code"])
        code = secrets.token_urlsafe(20)
        self.idp.logins[code] = (params, subject)
        return {"code": code, "state": params["state"][0]}

    def callback(self, client, query):
        return client.get("/auth/callback", base_url=SITE, query_string=query)

    def home(self, client):
        text = client.get("/", base_url=SITE).get_data(as_text=True)
        csrf = re.search(r'name="csrf-token" content="([^"]+)"', text)[1]
        chat = re.search(r'window.AGENT_SESSION = "([a-f0-9]+)"', text)[1]
        return text, csrf, chat

    def stage(self, subject):
        base = self.root / "staged" / owner_id(ISSUER, subject) / PROCEDURE
        (base / "docs").mkdir(parents=True, exist_ok=True)
        (base / "bids").mkdir(parents=True, exist_ok=True)
        return base

    def test_login_csrf_logout_and_replay(self):
        self.assertEqual(self.client.get("/health", base_url=SITE).status_code, 200)
        self.assertEqual(self.client.get("/api/agent/config", base_url=SITE).status_code, 401)
        self.assertEqual(self.client.get("/", base_url=SITE).status_code, 302)
        query = self.start(self.client)
        self.assertEqual(self.callback(self.client, {**query, "state": "not-the-state"}).status_code, 400)
        self.assertEqual(self.callback(self.app.test_client(), query).status_code, 400)
        self.assertEqual(self.idp.exchanges, 0)
        login = self.callback(self.client, query)
        self.assertEqual(login.status_code, 302)
        self.assertEqual(login.location, "/agent")
        for attribute in ("__Host-procurement-sso=", "Secure", "HttpOnly", "SameSite=Lax"):
            self.assertIn(attribute, " ".join(login.headers.getlist("Set-Cookie")))
        self.assertEqual(self.callback(self.client, query).status_code, 400)
        text, csrf, _ = self.home(self.client)
        self.assertNotIn(self.env["SSO_CLIENT_SECRET"], text)
        self.assertNotIn(self.env["SESSION_SECRET"], text)
        self.assertEqual(self.client.post("/auth/logout", base_url=SITE).status_code, 403)
        cookie = self.client.get_cookie("__Host-procurement-sso", domain="procurement.invalid").value
        logout = self.client.post("/auth/logout", base_url=SITE, data={"csrf_token": csrf})
        self.assertEqual(logout.status_code, 303)
        self.assertEqual(urlsplit(logout.location).path, "/auth/realms/test/logout")
        self.assertNotIn("id_token_hint", logout.location)
        self.client.set_cookie("__Host-procurement-sso", cookie, domain="procurement.invalid")
        self.assertEqual(self.client.get("/api/agent/config", base_url=SITE).status_code, 401)

    def test_invalid_claims_and_signature_are_rejected(self):
        variants = [
            {"nonce": "wrong"}, {"iss": "https://other.invalid"}, {"aud": "other-client"},
            {"aud": ["other-client"], "azp": "procurement"},
            {"exp": int(time.time()) - 1}, {"iat": int(time.time()) + 3600}, {},
        ]
        for claims in variants:
            with self.subTest(claims=claims):
                client = self.app.test_client()
                self.idp.id_claims = claims
                self.idp.wrong_signature = not claims
                self.assertEqual(self.callback(client, self.start(client)).status_code, 400)
                self.assertEqual(client.get("/api/agent/config", base_url=SITE).status_code, 401)

    def test_unavailable_discovery_and_unsafe_return(self):
        self.idp.fail_discovery = True
        self.assertEqual(self.client.get("/auth/login", base_url=SITE).status_code, 503)
        self.idp.fail_discovery = False
        self.idp.override_endpoint = "https://unexpected.invalid/login"
        self.assertEqual(self.client.get("/auth/login", base_url=SITE).status_code, 503)
        self.idp.override_endpoint = None
        response = self.callback(self.client, self.start(self.client, target="//unexpected.invalid/"))
        self.assertEqual(response.location, "/")

    def test_ownership_uses_subject_and_paths_come_from_server(self):
        other = self.app.test_client()
        self.callback(self.client, self.start(self.client))
        self.callback(other, self.start(other, subject="employee-b"))
        staged = self.stage("employee-a")
        self.stage("employee-b")
        _, csrf, chat = self.home(self.client)
        _, other_csrf, other_chat = self.home(other)
        form = {"procedure": PROCEDURE, "docs": "/other/docs", "bids": "/other/bids"}
        request = {"session_id": chat, "message": "Сделай разбор", "form": form}
        with patch("app.web.run_turn", return_value={"reply": "synthetic"}) as runner:
            response = self.client.post("/api/agent/chat", base_url=SITE, json=request, headers={"X-CSRF-Token": csrf})
        self.assertEqual(response.status_code, 200)
        self.assertEqual(runner.call_args.kwargs["form_hint"]["docs"], str(staged / "docs"))
        self.assertEqual(runner.call_args.kwargs["form_hint"]["bids"], str(staged / "bids"))
        self.assertEqual(other.post("/api/agent/chat", base_url=SITE, json=request, headers={"X-CSRF-Token": other_csrf}).status_code, 404)
        self.assertEqual(other.post("/api/agent/chat", base_url=SITE, json={**request, "session_id": other_chat}, headers={"X-CSRF-Token": other_csrf}).status_code, 404)
        self.assertIn(PROCEDURE, self.home(self.client)[0])
        self.assertNotIn(PROCEDURE, self.home(other)[0])
        output = self.root / "proc" / PROCEDURE / "output"
        output.mkdir(parents=True)
        (output / f"Свод_{PROCEDURE}.xlsx").write_bytes(b"synthetic test document")
        url = f"/download/{PROCEDURE}/xlsx"
        with self.client.get(url, base_url=SITE) as response:
            self.assertEqual(response.status_code, 200)
        self.assertEqual(other.get(url, base_url=SITE).status_code, 404)

    def test_sso_requires_credentials_only_at_startup(self):
        with patch.dict(os.environ, {"SSO_CLIENT_SECRET": ""}):
            with self.assertRaisesRegex(RuntimeError, "SSO_CLIENT_SECRET"):
                create_app()

    def test_sso_storage_cannot_be_opened_in_dev(self):
        with patch.dict(os.environ, {"AUTH_PROVIDER": "dev"}):
            with self.assertRaisesRegex(RuntimeError, "отдельное хранилище"):
                create_app()

from __future__ import annotations

import ssl
from urllib.parse import urlencode, urlsplit

import httpx
from authlib.integrations.httpx_client import OAuth2Client
from authlib.oidc.core import CodeIDToken
from joserfc import jwt
from joserfc.jwk import KeySet


class IdentityProviderError(Exception):
    """The configured identity provider could not complete an operation."""


def https_url(value: str):
    if not isinstance(value, str) or any(c.isspace() or c == "\\" for c in value):
        raise ValueError("Invalid OIDC URL")
    parsed = urlsplit(value)
    if (
        parsed.scheme != "https" or not parsed.hostname or parsed.username is not None
        or parsed.password is not None or parsed.fragment or parsed.query
    ):
        raise ValueError("Expected HTTPS URL without user info or fragment")
    return parsed


def _origin(parsed):
    return parsed.hostname, parsed.port or 443


class Keycloak:
    def __init__(self, *, issuer, client_id, client_secret, redirect_uri, scope, ca_bundle=None, transport=None):
        self.issuer = issuer
        self.client_id = client_id
        self.client_secret = client_secret
        self.redirect_uri = redirect_uri
        self.scope = scope
        self.ca_bundle = ca_bundle
        self.transport = transport

    def _client(self):
        return OAuth2Client(
            self.client_id, self.client_secret,
            token_endpoint_auth_method="client_secret_basic",
            scope=self.scope, redirect_uri=self.redirect_uri, code_challenge_method="S256",
            verify=ssl.create_default_context(cafile=self.ca_bundle),
            timeout=httpx.Timeout(8.0, connect=3.0),
            trust_env=False, follow_redirects=False, transport=self.transport,
        )

    def _json(self, client, url):
        response = client.request("GET", url, withhold_token=True)
        response.raise_for_status()
        data = response.json()
        if not isinstance(data, dict):
            raise IdentityProviderError()
        return data

    def _endpoint(self, metadata, name):
        url = metadata[name]
        if _origin(https_url(url)) != _origin(https_url(self.issuer)):
            raise IdentityProviderError()
        return url

    def _discover(self, client):
        data = self._json(client, self.issuer + "/.well-known/openid-configuration")
        if data.get("issuer") != self.issuer:
            raise IdentityProviderError()
        algorithms = data.get("id_token_signing_alg_values_supported")
        if not isinstance(algorithms, list) or "RS256" not in algorithms:
            raise IdentityProviderError()
        return data

    def authorize(self, state, nonce, verifier):
        with self._client() as client:
            metadata = self._discover(client)
            url, _ = client.create_authorization_url(
                self._endpoint(metadata, "authorization_endpoint"),
                state=state, nonce=nonce, code_verifier=verifier, response_type="code",
            )
            return url

    def exchange(self, code, nonce, verifier):
        with self._client() as client:
            metadata = self._discover(client)
            token = client.fetch_token(
                self._endpoint(metadata, "token_endpoint"),
                grant_type="authorization_code", code=code, code_verifier=verifier,
            )
            id_token = token.get("id_token")
            if not isinstance(id_token, str) or len(id_token) > 24_000:
                raise IdentityProviderError()
            keys = KeySet.import_key_set(self._json(client, self._endpoint(metadata, "jwks_uri")))
            signed = jwt.decode(id_token, keys, algorithms=["RS256"])
            claims = CodeIDToken(
                signed.claims, signed.header,
                options={
                    "iss": {"essential": True, "value": self.issuer},
                    "aud": {"essential": True, "value": self.client_id},
                    "sub": {"essential": True},
                },
                params={"nonce": nonce, "client_id": self.client_id, "access_token": token.get("access_token")},
            )
            claims.validate()
            subject = claims["sub"]
            if not isinstance(subject, str) or not subject.strip() or len(subject) > 255:
                raise IdentityProviderError()
            return self.issuer, subject, int(claims["exp"])

    def logout_url(self, return_uri):
        with self._client() as client:
            metadata = self._discover(client)
            if not metadata.get("end_session_endpoint"):
                return None
            endpoint = self._endpoint(metadata, "end_session_endpoint")
            query = urlencode({"client_id": self.client_id, "post_logout_redirect_uri": return_uri})
            return f"{endpoint}?{query}"

from __future__ import annotations

import hashlib
import json
import secrets
import sqlite3
import time
from contextlib import closing, contextmanager


def owner_id(issuer: str, subject: str) -> str:
    identity = json.dumps([issuer, subject], ensure_ascii=True)
    return hashlib.sha256(identity.encode()).hexdigest()


def _digest(value):
    return hashlib.sha256(value.encode()).hexdigest()


class AuthStore:
    def __init__(self, path):
        self.path = path
        self.path.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
        with self.connect() as db:
            db.executescript("""
                CREATE TABLE IF NOT EXISTS login_attempts (
                    state TEXT PRIMARY KEY, browser TEXT NOT NULL, nonce TEXT NOT NULL,
                    verifier TEXT NOT NULL, target TEXT NOT NULL, expires INTEGER NOT NULL
                );
                CREATE TABLE IF NOT EXISTS user_sessions (
                    sid TEXT PRIMARY KEY, owner TEXT NOT NULL, csrf TEXT NOT NULL, expires INTEGER NOT NULL
                );
                CREATE TABLE IF NOT EXISTS procedure_owners (
                    procedure TEXT PRIMARY KEY, owner TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS procedure_by_owner ON procedure_owners(owner);
            """)

    @contextmanager
    def connect(self):
        with closing(sqlite3.connect(self.path, timeout=5)) as db, db:
            yield db

    def begin(self, state, browser, nonce, verifier, target):
        now = int(time.time())
        with self.connect() as db:
            db.execute("DELETE FROM login_attempts WHERE expires <= ?", (now,))
            db.execute(
                "INSERT INTO login_attempts VALUES (?, ?, ?, ?, ?, ?)",
                (_digest(state), _digest(browser), nonce, verifier, target, now + 300),
            )

    def consume(self, state, browser):
        with self.connect() as db:
            return db.execute(
                "DELETE FROM login_attempts WHERE state = ? AND browser = ? AND expires > ? "
                "RETURNING nonce, verifier, target",
                (_digest(state), _digest(browser), int(time.time())),
            ).fetchone()

    def create_session(self, owner, token_expiry):
        sid = secrets.token_urlsafe(32)
        csrf = secrets.token_urlsafe(32)
        now = int(time.time())
        expiry = min(token_expiry, now + 8 * 3600)
        if expiry <= now:
            raise ValueError("Expired identity token")
        with self.connect() as db:
            db.execute("DELETE FROM user_sessions WHERE expires <= ?", (now,))
            db.execute("INSERT INTO user_sessions VALUES (?, ?, ?, ?)", (_digest(sid), owner, csrf, expiry))
        return sid

    def session(self, sid):
        with self.connect() as db:
            return db.execute(
                "SELECT owner, csrf FROM user_sessions WHERE sid = ? AND expires > ?",
                (_digest(sid), int(time.time())),
            ).fetchone()

    def revoke(self, sid):
        with self.connect() as db:
            db.execute("DELETE FROM user_sessions WHERE sid = ?", (_digest(sid),))

    def claim(self, procedure, owner):
        with self.connect() as db:
            db.execute(
                "INSERT INTO procedure_owners VALUES (?, ?) ON CONFLICT(procedure) DO NOTHING",
                (procedure, owner),
            )
            return db.execute("SELECT owner FROM procedure_owners WHERE procedure = ?", (procedure,)).fetchone() == (owner,)

    def get(self, procedure):
        with self.connect() as db:
            value = db.execute("SELECT owner FROM procedure_owners WHERE procedure = ?", (procedure,)).fetchone()
            return value[0] if value else None

    def procedures(self, owner):
        with self.connect() as db:
            return [row[0] for row in db.execute(
                "SELECT procedure FROM procedure_owners WHERE owner = ? ORDER BY rowid", (owner,),
            )]

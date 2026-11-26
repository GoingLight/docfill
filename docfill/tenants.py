"""Клиенты DocFill: у каждого свой ключ, папка шаблонов и список сотрудников.

SQLite (DOCFILL_DATA/docfill.db) + файлы в DOCFILL_DATA/clients/<id>/.
Ключи хранятся только как SHA-256; сам ключ показывается один раз — при
создании или перевыпуске.
"""

from __future__ import annotations

import hashlib
import secrets
import shutil
import sqlite3
import time
from dataclasses import dataclass
from pathlib import Path

from docfill.config import DATA_DIR


@dataclass
class Client:
    id: str
    name: str
    locale: str = "ru"
    created_at: float = 0.0
    key_prefix: str = ""

    @property
    def dir(self) -> Path:
        d = DATA_DIR / "clients" / self.id
        d.mkdir(parents=True, exist_ok=True)
        return d

    @property
    def people_file(self) -> Path:
        return self.dir / "people.json"

    @property
    def profile_file(self) -> Path:
        return self.dir / "profile.json"


def _hash(key: str) -> str:
    return hashlib.sha256(key.encode()).hexdigest()


def _db() -> sqlite3.Connection:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(DATA_DIR / "docfill.db", timeout=10)
    con.row_factory = sqlite3.Row
    con.execute("""CREATE TABLE IF NOT EXISTS clients (
        id TEXT PRIMARY KEY, name TEXT NOT NULL, key_hash TEXT NOT NULL UNIQUE,
        key_prefix TEXT NOT NULL, locale TEXT NOT NULL DEFAULT 'ru', created_at REAL NOT NULL)""")
    return con


def _row(r: sqlite3.Row) -> Client:
    return Client(id=r["id"], name=r["name"], locale=r["locale"], created_at=r["created_at"], key_prefix=r["key_prefix"])


def _new_key() -> str:
    return "dk_" + secrets.token_urlsafe(24)


def create(name: str, locale: str = "ru") -> tuple[Client, str]:
    """→ (клиент, ключ). Ключ больше нигде не хранится — передайте его клиенту."""
    cid, key = secrets.token_hex(6), _new_key()
    with _db() as con:
        con.execute("INSERT INTO clients VALUES (?,?,?,?,?,?)", (cid, name, _hash(key), key[:7], locale, time.time()))
    return by_id(cid), key


def rotate_key(cid: str) -> str | None:
    key = _new_key()
    with _db() as con:
        n = con.execute("UPDATE clients SET key_hash=?, key_prefix=? WHERE id=?", (_hash(key), key[:7], cid)).rowcount
    return key if n else None


def delete(cid: str) -> bool:
    with _db() as con:
        n = con.execute("DELETE FROM clients WHERE id=?", (cid,)).rowcount
    if n:
        shutil.rmtree(DATA_DIR / "clients" / cid, ignore_errors=True)
    return bool(n)


def by_key(api_key: str) -> Client | None:
    if not api_key or not api_key.startswith("dk_"):
        return None
    with _db() as con:
        r = con.execute("SELECT * FROM clients WHERE key_hash=?", (_hash(api_key),)).fetchone()
    return _row(r) if r else None


def by_id(cid: str) -> Client | None:
    with _db() as con:
        r = con.execute("SELECT * FROM clients WHERE id=?", (cid,)).fetchone()
    return _row(r) if r else None


def list_all() -> list[Client]:
    with _db() as con:
        return [_row(r) for r in con.execute("SELECT * FROM clients ORDER BY created_at")]

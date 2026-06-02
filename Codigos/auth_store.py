"""Armazenamento local de usuários autorizados do sistema Active Cases."""

from __future__ import annotations

import hashlib
import hmac
import json
import re
import secrets
import sys
from datetime import datetime
from pathlib import Path


if getattr(sys, "frozen", False):
    DATA_DIR = Path(sys.executable).resolve().parent / "Codigos" / "data"
else:
    DATA_DIR = Path(__file__).resolve().parent / "data"
USERS_FILE = DATA_DIR / "users.json"
ITERATIONS = 260_000
INITIAL_ADMIN = {
    "username": "admin",
    "display_name": "Demo Admin",
    "role": "Administrador",
    "is_admin": True,
    "active": True,
    "salt": "00000000000000000000000000000000",
    "password_hash": "39e054131f4053c529e487f62109d5bb8a3213358edd48155b258a1f1b94ae08",
    "created_at": "2026-05-27",
}


def _save(data: dict) -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    USERS_FILE.write_text(json.dumps(data, ensure_ascii=True, indent=2), encoding="utf-8")


def ensure_store() -> None:
    if not USERS_FILE.exists():
        _save({"users": [INITIAL_ADMIN]})


def _load() -> dict:
    ensure_store()
    return json.loads(USERS_FILE.read_text(encoding="utf-8"))


def _derive(password: str, salt: str) -> str:
    return hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), bytes.fromhex(salt), ITERATIONS).hex()


def _password_fields(password: str) -> tuple[str, str]:
    if len(password) < 8:
        raise ValueError("A senha deve conter pelo menos 8 caracteres.")
    salt = secrets.token_hex(16)
    return salt, _derive(password, salt)


def authenticate(username: str, password: str) -> dict | None:
    username = username.strip().casefold()
    for user in _load()["users"]:
        if user["username"].casefold() == username and user.get("active", True):
            digest = _derive(password, user["salt"])
            if hmac.compare_digest(digest, user["password_hash"]):
                return user.copy()
    return None


def list_users() -> list[dict]:
    return [user.copy() for user in _load()["users"]]


def add_user(username: str, display_name: str, password: str, is_admin: bool = False) -> None:
    username = username.strip().lower()
    display_name = display_name.strip()
    if not re.fullmatch(r"[a-z0-9._-]{3,40}", username):
        raise ValueError("Login inválido. Use letras minúsculas, números, ponto ou underscore.")
    if not display_name:
        raise ValueError("Informe o nome da pessoa.")
    data = _load()
    if any(user["username"].casefold() == username.casefold() for user in data["users"]):
        raise ValueError("Este login já está cadastrado.")
    salt, password_hash = _password_fields(password)
    data["users"].append(
        {
            "username": username,
            "display_name": display_name,
            "role": "Administrador" if is_admin else "Operador",
            "is_admin": bool(is_admin),
            "active": True,
            "salt": salt,
            "password_hash": password_hash,
            "created_at": datetime.now().strftime("%Y-%m-%d"),
        }
    )
    _save(data)


def reset_password(username: str, password: str) -> None:
    data = _load()
    salt, password_hash = _password_fields(password)
    for user in data["users"]:
        if user["username"] == username:
            user["salt"] = salt
            user["password_hash"] = password_hash
            _save(data)
            return
    raise ValueError("Usuário não encontrado.")


def set_active(username: str, active: bool) -> None:
    data = _load()
    for user in data["users"]:
        if user["username"] == username:
            user["active"] = bool(active)
            _save(data)
            return
    raise ValueError("Usuário não encontrado.")

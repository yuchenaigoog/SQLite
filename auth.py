import hashlib
import hmac
import secrets
import sqlite3
from datetime import datetime, timedelta, timezone
from typing import Any, Dict, Optional

HASH_ALGORITHM = "pbkdf2_sha256"
DEFAULT_ITERATIONS = 260000


def hash_password(password: str, iterations: int = DEFAULT_ITERATIONS) -> str:
    """Hash a plaintext password using PBKDF2-HMAC-SHA256 with a random 16-byte salt."""
    if not password:
        raise ValueError("Password must not be empty.")
    salt = secrets.token_bytes(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt,
        iterations,
    )
    return "%s$%d$%s$%s" % (HASH_ALGORITHM, iterations, salt.hex(), digest.hex())


def verify_password(password: str, stored_hash: str) -> bool:
    """Verify a plaintext password against a stored PBKDF2-HMAC-SHA256 hash."""
    if not password or not stored_hash:
        return False
    parts = stored_hash.split("$")
    if len(parts) != 4:
        return False
    algorithm, iter_str, salt_hex, expected_hex = parts
    if algorithm != HASH_ALGORITHM:
        return False
    try:
        iterations = int(iter_str)
        salt = bytes.fromhex(salt_hex)
        expected_digest = bytes.fromhex(expected_hex)
    except ValueError:
        return False
    if iterations <= 0:
        return False

    actual_digest = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt,
        iterations,
    )
    return hmac.compare_digest(actual_digest, expected_digest)


def create_session(conn: sqlite3.Connection, user_id: int, ttl_hours: int = 24) -> str:
    """Create a persistent session token in SQLite and return the token string."""
    now = datetime.now(timezone.utc)
    expires_at = now + timedelta(hours=ttl_hours)
    token = secrets.token_urlsafe(32)

    conn.execute(
        "DELETE FROM sessions WHERE expires_at <= ?",
        (now.isoformat(),),
    )
    conn.execute(
        "INSERT INTO sessions (token, user_id, created_at, expires_at) VALUES (?, ?, ?, ?)",
        (token, user_id, now.isoformat(), expires_at.isoformat()),
    )
    conn.commit()
    return token


def get_user_by_session(conn: sqlite3.Connection, token: str) -> Optional[Dict[str, Any]]:
    """Return user details for a valid, unexpired session token, or None."""
    if not token:
        return None
    row = conn.execute(
        """
        SELECT u.id, u.username, u.display_name, u.role, u.ai_model, s.expires_at
        FROM sessions AS s
        JOIN users AS u ON u.id = s.user_id
        WHERE s.token = ?
        """,
        (token,),
    ).fetchone()
    if row is None:
        return None

    try:
        expires_at = datetime.fromisoformat(row["expires_at"])
    except (TypeError, ValueError):
        delete_session(conn, token)
        return None

    if expires_at.tzinfo is None:
        expires_at = expires_at.replace(tzinfo=timezone.utc)

    if expires_at <= datetime.now(timezone.utc):
        delete_session(conn, token)
        return None

    return {
        "id": row["id"],
        "username": row["username"],
        "display_name": row["display_name"],
        "role": row["role"],
        "ai_model": row["ai_model"],
    }


def delete_session(conn: sqlite3.Connection, token: str) -> None:
    """Remove a session token from SQLite."""
    if not token:
        return
    conn.execute("DELETE FROM sessions WHERE token = ?", (token,))
    conn.commit()

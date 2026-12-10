"""Authentication business logic: registration, login, password hashing."""

from __future__ import annotations

import re
from datetime import datetime
from typing import Any

from werkzeug.security import check_password_hash, generate_password_hash

from cineexcel.database import ExcelRepository

EMAIL_PATTERN = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
MIN_PASSWORD_LENGTH = 8
MAX_FULL_NAME_LENGTH = 80


def normalize_email(email: str) -> str:
    """Trim whitespace and lowercase an email for storage/comparison."""
    return (email or "").strip().lower()


def is_valid_email(email: str) -> bool:
    return bool(EMAIL_PATTERN.match(normalize_email(email)))


def hash_password(password: str) -> str:
    """Hash a password with Werkzeug (salted, never stored in plain text)."""
    return generate_password_hash(password)


def verify_password(password_hash: str, password: str) -> bool:
    if not password_hash:
        return False
    return check_password_hash(password_hash, password)


def validate_registration(
    full_name: str,
    email: str,
    password: str,
    confirm_password: str,
    existing_emails: set[str],
) -> list[str]:
    """Validate registration input and return a list of Vietnamese errors.

    An empty list means the input is acceptable. ``existing_emails`` must
    already be normalized (see :func:`normalize_email`).
    """
    errors: list[str] = []
    clean_name = (full_name or "").strip()
    clean_email = normalize_email(email)

    if len(clean_name) < 2:
        errors.append("Họ tên phải có ít nhất 2 ký tự.")
    elif len(clean_name) > MAX_FULL_NAME_LENGTH:
        errors.append(f"Họ tên không được dài quá {MAX_FULL_NAME_LENGTH} ký tự.")

    if not clean_email:
        errors.append("Vui lòng nhập email.")
    elif not is_valid_email(clean_email):
        errors.append("Email chưa đúng định dạng, ví dụ: ban@example.com.")
    elif clean_email in existing_emails:
        errors.append("Email này đã được đăng ký. Hãy đăng nhập hoặc dùng email khác.")

    if len(password or "") < MIN_PASSWORD_LENGTH:
        errors.append(f"Mật khẩu phải có ít nhất {MIN_PASSWORD_LENGTH} ký tự.")
    if password != confirm_password:
        errors.append("Mật khẩu nhập lại chưa khớp với mật khẩu.")

    return errors


def register_user(
    repo: ExcelRepository,
    full_name: str,
    email: str,
    password: str,
    confirm_password: str,
    role: str = "user",
) -> tuple[dict[str, Any] | None, list[str]]:
    """Create a user in the Excel ``Users`` sheet.

    Returns ``(user, [])`` on success or ``(None, errors)`` on failure.
    The ``role`` parameter exists for seeding the admin account; the public
    registration route always uses the default ``"user"`` role.
    """
    users = repo.read_table("Users")
    existing_emails = {normalize_email(str(user.get("email") or "")) for user in users}
    errors = validate_registration(
        full_name, email, password, confirm_password, existing_emails
    )
    if role not in {"user", "admin"}:
        errors.append("Vai trò tài khoản không hợp lệ.")
    if errors:
        return None, errors

    user = repo.append_row(
        "Users",
        {
            "full_name": full_name.strip(),
            "email": normalize_email(email),
            "password_hash": hash_password(password),
            "role": role,
            "is_active": 1,
            "created_at": datetime.now().isoformat(timespec="seconds"),
            "last_login_at": "",
        },
    )
    return user, []


def authenticate_user(
    repo: ExcelRepository, email: str, password: str
) -> tuple[dict[str, Any] | None, str | None]:
    """Check credentials against the Excel ``Users`` sheet.

    Returns ``(user, None)`` on success. On failure returns
    ``(None, error_message)``. Unknown email and wrong password deliberately
    produce the same message so the form does not reveal which emails exist.
    """
    clean_email = normalize_email(email)
    if not clean_email or not password:
        return None, "Vui lòng nhập đầy đủ email và mật khẩu."

    user = repo.find_one("Users", "email", clean_email, case_insensitive=True)
    if user is None or not verify_password(str(user.get("password_hash") or ""), password):
        return None, "Email hoặc mật khẩu không đúng."

    if int(user.get("is_active") or 0) != 1:
        return None, "Tài khoản của bạn đang bị khóa. Hãy liên hệ quản trị viên."

    now = datetime.now().isoformat(timespec="seconds")
    repo.update_row("Users", int(user["id"]), {"last_login_at": now})
    user = dict(user)
    user["last_login_at"] = now
    return user, None


def is_admin(user: dict[str, Any] | None) -> bool:
    return bool(user) and user.get("role") == "admin"

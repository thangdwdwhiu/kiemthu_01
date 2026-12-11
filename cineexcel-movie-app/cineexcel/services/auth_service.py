"""Authentication business logic: registration, login, password hashing."""

from __future__ import annotations

import re
import secrets
from datetime import datetime, timedelta
from typing import Any

from werkzeug.security import check_password_hash, generate_password_hash

from cineexcel.database import ExcelRepository

EMAIL_PATTERN = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
MIN_PASSWORD_LENGTH = 8
MAX_FULL_NAME_LENGTH = 80
RESET_TOKEN_TTL_MINUTES = 30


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


# ----------------------------------------------------------------------
# Đổi mật khẩu (khi đã đăng nhập)
# ----------------------------------------------------------------------
def validate_new_password(new_password: str, confirm_password: str) -> list[str]:
    """Kiểm tra cặp mật khẩu mới, dùng chung cho đổi và đặt lại mật khẩu."""
    errors: list[str] = []
    if len(new_password or "") < MIN_PASSWORD_LENGTH:
        errors.append(f"Mật khẩu mới phải có ít nhất {MIN_PASSWORD_LENGTH} ký tự.")
    if new_password != confirm_password:
        errors.append("Mật khẩu nhập lại chưa khớp với mật khẩu mới.")
    return errors


def validate_password_change(
    current_password: str,
    new_password: str,
    confirm_password: str,
    password_hash: str,
) -> list[str]:
    """Validate form đổi mật khẩu. Trả về danh sách lỗi (rỗng là hợp lệ).

    Các nhánh:
    - thiếu trường nào cũng báo một câu chung (tránh dồn 3 lỗi rối)
    - mật khẩu hiện tại sai
    - mật khẩu mới quá ngắn / nhập lại không khớp
    - mật khẩu mới trùng mật khẩu hiện tại
    """
    if not current_password or not new_password or not confirm_password:
        return ["Vui lòng nhập đầy đủ mật khẩu hiện tại, mật khẩu mới và xác nhận."]

    errors: list[str] = []
    if not verify_password(password_hash, current_password):
        errors.append("Mật khẩu hiện tại không đúng.")

    errors.extend(validate_new_password(new_password, confirm_password))

    if new_password == current_password:
        errors.append("Mật khẩu mới phải khác mật khẩu hiện tại.")

    return errors


def change_password(
    repo: ExcelRepository,
    user_id: int,
    current_password: str,
    new_password: str,
    confirm_password: str,
) -> tuple[bool, list[str]]:
    """Đổi mật khẩu của tài khoản đang đăng nhập."""
    user = repo.get_by_id("Users", user_id)
    if user is None:
        return False, ["Không tìm thấy tài khoản."]

    errors = validate_password_change(
        current_password,
        new_password,
        confirm_password,
        str(user.get("password_hash") or ""),
    )
    if errors:
        return False, errors

    repo.update_row("Users", user_id, {"password_hash": hash_password(new_password)})
    return True, []


# ----------------------------------------------------------------------
# Quên mật khẩu (chưa đăng nhập)
# ----------------------------------------------------------------------
def create_reset_token(now: datetime | None = None) -> tuple[str, str]:
    """Sinh token đặt lại mật khẩu và thời điểm hết hạn (ISO string)."""
    moment = now or datetime.now()
    expires = moment + timedelta(minutes=RESET_TOKEN_TTL_MINUTES)
    return secrets.token_urlsafe(32), expires.isoformat(timespec="seconds")


def is_reset_token_valid(
    user: dict[str, Any] | None, token: str, now: datetime | None = None
) -> bool:
    """Token phải khớp và còn hạn. Hàm thuần, rất hợp để test biên thời gian."""
    if not user:
        return False
    stored = str(user.get("reset_token") or "")
    expires_raw = str(user.get("reset_expires_at") or "")
    if not stored or not token or not expires_raw:
        return False
    if not secrets.compare_digest(stored, token):
        return False
    try:
        expires = datetime.fromisoformat(expires_raw)
    except ValueError:
        return False
    return (now or datetime.now()) < expires


def find_user_by_reset_token(
    repo: ExcelRepository, token: str
) -> dict[str, Any] | None:
    """Tìm user theo token đặt lại mật khẩu (so sánh hằng thời gian)."""
    clean = (token or "").strip()
    if not clean:
        return None
    for user in repo.read_table("Users"):
        stored = str(user.get("reset_token") or "")
        if stored and secrets.compare_digest(stored, clean):
            return user
    return None


def request_password_reset(
    repo: ExcelRepository, email: str
) -> tuple[dict[str, Any] | None, str | None, list[str]]:
    """Tạo token đặt lại mật khẩu cho email.

    Trả về ``(user, token, errors)``. Nếu email không tồn tại thì trả
    ``(None, None, [])`` — route vẫn hiện thông báo chung để không tiết lộ
    email nào đã đăng ký.
    """
    clean_email = normalize_email(email)
    if not clean_email:
        return None, None, ["Vui lòng nhập email."]
    if not is_valid_email(clean_email):
        return None, None, ["Email chưa đúng định dạng, ví dụ: ban@example.com."]

    user = repo.find_one("Users", "email", clean_email, case_insensitive=True)
    if user is None:
        return None, None, []

    token, expires = create_reset_token()
    repo.update_row(
        "Users",
        int(user["id"]),
        {"reset_token": token, "reset_expires_at": expires},
    )
    return user, token, []


def reset_password(
    repo: ExcelRepository,
    token: str,
    new_password: str,
    confirm_password: str,
) -> tuple[bool, list[str]]:
    """Đặt lại mật khẩu bằng token, sau đó xoá token để dùng một lần."""
    user = find_user_by_reset_token(repo, token)
    if user is None or not is_reset_token_valid(user, token):
        return False, ["Liên kết đặt lại mật khẩu không hợp lệ hoặc đã hết hạn."]

    errors = validate_new_password(new_password, confirm_password)
    if errors:
        return False, errors

    repo.update_row(
        "Users",
        int(user["id"]),
        {
            "password_hash": hash_password(new_password),
            "reset_token": "",
            "reset_expires_at": "",
        },
    )
    return True, []

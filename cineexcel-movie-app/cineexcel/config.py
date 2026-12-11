"""Application configuration.

Configuration is intentionally small and explicit so the project is easy to
read and test. Environment variables may override the defaults, but no secret
key or paid API is required to run the app locally.
"""

from __future__ import annotations

import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
DEFAULT_DATABASE_PATH = BASE_DIR / "data" / "database.xlsx"


class Config:
    """Default local-development configuration."""

    SECRET_KEY = os.environ.get(
        "CINEEXCEL_SECRET_KEY",
        "dev-only-change-me-in-production",
    )
    DATABASE_PATH = Path(
        os.environ.get("CINEEXCEL_DATABASE", str(DEFAULT_DATABASE_PATH))
    )
    SESSION_COOKIE_HTTPONLY = True
    SESSION_COOKIE_SAMESITE = "Lax"
    # App demo chạy local, không có mail server: hiện liên kết đặt lại mật khẩu
    # ngay trên trang để thầy/cô xem luồng hoạt động. Đặt biến môi trường
    # CINEEXCEL_SHOW_RESET_LINK=0 khi muốn ẩn (giống production).
    SHOW_RESET_LINK = os.environ.get("CINEEXCEL_SHOW_RESET_LINK", "1") != "0"
    # Keep the session for one day when "remember me" is not used. Flask uses
    # a browser-session cookie by default; this value documents the intent for
    # permanent sessions if that feature is added later.
    PERMANENT_SESSION_LIFETIME = 60 * 60 * 24

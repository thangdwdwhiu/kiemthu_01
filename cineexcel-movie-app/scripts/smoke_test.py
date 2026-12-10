"""End-to-end smoke test using Flask's test client and a temporary database.

It does not touch ``data/database.xlsx``. Run:
    python scripts/smoke_test.py
"""

from __future__ import annotations

import re
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from cineexcel import create_app


def csrf_from(html: str) -> str:
    match = re.search(r'name="csrf_token" value="([^"]+)"', html)
    assert match, "Không tìm thấy CSRF token trong form"
    return match.group(1)


def check(condition: bool, label: str) -> None:
    print(f"{'PASS' if condition else 'FAIL'}  {label}")
    if not condition:
        raise SystemExit(1)


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        database = Path(tmp) / "smoke.xlsx"
        app = create_app({"DATABASE_PATH": database, "TESTING": True})
        client = app.test_client()

        for path, label in [
            ("/", "Trang chủ"),
            ("/movies", "Danh sách phim"),
            ("/movies/3", "Chi tiết phim"),
            ("/login", "Đăng nhập"),
            ("/register", "Đăng ký"),
            ("/health", "Health check"),
        ]:
            response = client.get(path)
            check(response.status_code == 200, f"{label} ({path}) -> 200")

        # Register a brand-new account.
        page = client.get("/register").get_data(as_text=True)
        response = client.post(
            "/register",
            data={
                "csrf_token": csrf_from(page),
                "full_name": "Người Kiểm Thử",
                "email": "kiemthu@example.com",
                "password": "KiemThu@123",
                "confirm_password": "KiemThu@123",
            },
            follow_redirects=True,
        )
        check("Người Kiểm Thử" in response.get_data(as_text=True), "Đăng ký tài khoản mới")

        # Logout, then a wrong password must show a friendly error.
        page = response.get_data(as_text=True)
        client.post("/logout", data={"csrf_token": csrf_from(page)}, follow_redirects=True)
        page = client.get("/login").get_data(as_text=True)
        response = client.post(
            "/login",
            data={
                "csrf_token": csrf_from(page),
                "email": "kiemthu@example.com",
                "password": "sai-mat-khau",
            },
        )
        check(
            "Email hoặc mật khẩu không đúng." in response.get_data(as_text=True),
            "Đăng nhập sai mật khẩu báo lỗi tử tế",
        )

        # Simulate an app restart: a new app instance on the same Excel file
        # must still be able to log the registered account in.
        restarted_app = create_app({"DATABASE_PATH": database, "TESTING": True})
        restarted_client = restarted_app.test_client()
        page = restarted_client.get("/login").get_data(as_text=True)
        response = restarted_client.post(
            "/login",
            data={
                "csrf_token": csrf_from(page),
                "email": "kiemthu@example.com",
                "password": "KiemThu@123",
            },
            follow_redirects=True,
        )
        check(
            "Người Kiểm Thử" in response.get_data(as_text=True),
            "Tài khoản còn tồn tại sau khi khởi động lại app",
        )

        # Admin demo account can open the dashboard.
        admin_client = restarted_app.test_client()
        page = admin_client.get("/login").get_data(as_text=True)
        admin_client.post(
            "/login",
            data={
                "csrf_token": csrf_from(page),
                "email": "admin@cineexcel.local",
                "password": "Admin@123",
            },
            follow_redirects=True,
        )
        check(admin_client.get("/admin").status_code == 200, "Admin mở được /admin")

    print("\nTất cả smoke test đều PASS.")


if __name__ == "__main__":
    main()

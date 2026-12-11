# -*- coding: utf-8 -*-
"""CineExcel - White-box lab cho extension CPH (Competitive Programming Helper).

VÌ SAO CÓ FILE NÀY
------------------
Tool `test_case_demo.py` kiểm thử qua HTTP nên cần chạy app Flask. File này là
bản *thu gọn* của tầng nghiệp vụ (`cineexcel/services/*.py` + vài hàm trong
`routes.py`) để chạy **unit test trực tiếp bằng CPH**, không cần server, không
cần Flask, không cần Excel.

66 test case mức hàm được nhúng sẵn trong biến TESTS ở cuối file. Các case cần
token/HTTP thật (đăng ký qua web, đặt lại mật khẩu bằng liên kết) được kiểm thử
trong `test_case_runner.py` và `scripts/smoke_test.py`.

CÁCH DÙNG VỚI CPH
-----------------
1. Chạy một lần để nạp test vào store của CPH:
       python make_cph_problem.py
   (Script ghi file .cph/.whitebox_lab.py_<md5>.prob - đúng định dạng CPH dùng)
2. Mở file này trong VS Code, bấm nút Run All của CPH -> panel hiện 66 test.
   Nếu panel vẫn trống: Ctrl+Shift+P -> "Developer: Reload Window".
3. Bấm từng test để chạy: AC = đúng, WA = sai.
4. Bản CPH nào có nút "Import Testcases" thì có thể import `cph_testcases.json`
   thay cho bước 1.
5. Muốn xem 1 test trước khi chạy:
       python whitebox_lab.py --case TC-REG-06
   Lệnh này in ra input JSON (dán vào CPH nếu muốn tạo test tay), kết quả
   mong đợi và kết quả thực tế.

CHẠY BẰNG DÒNG LỆNH (không cần CPH)
-----------------------------------
    python whitebox_lab.py --list        # liệt kê 66 test
    python whitebox_lab.py --all         # chạy hết, in PASS/FAIL
    python whitebox_lab.py --case TC-REV-06
    python whitebox_lab.py --export-json # sinh lại cph_testcases.json

CHẠY NHƯ CPH (đọc stdin)
------------------------
CPH gọi:  python whitebox_lab.py  < input.txt
Trong đó input.txt là JSON:
    {"fn": "validate_registration",
     "args": {"full_name": "A", "email": "a@b.vn",
              "password": "12345678", "confirm_password": "12345678"}}
Chương trình in ra đúng 1 dòng kết quả để CPH so với output mong đợi.

GHI CHÚ QUAN TRỌNG
------------------
- Đây là bản sao logic để *kiểm thử hộp trắng*, giữ nguyên cấu trúc nhánh của
  app. Khi sửa logic trong app thì phải sửa lại file này cho khớp.
- Mật khẩu: app thật băm bằng Werkzeug. Ở đây dùng tiền tố "HASH::" để mô phỏng
  đúng cấu trúc nhánh `verify_password()` mà không cần thư viện ngoài.
- Dữ liệu phim là 12 phim mẫu giống `seed_data.py` để kết quả lọc/sắp xếp
  trùng với app.

MẸO DEMO "TEST BẮT ĐƯỢC LỖI"
----------------------------
Sửa 1 dấu trong hàm, ví dụ trong `validate_registration` đổi
    elif len(clean_name) > MAX_FULL_NAME_LENGTH:
thành
    elif len(clean_name) >= MAX_FULL_NAME_LENGTH:
rồi chạy --all: TC-REG-05 sẽ FAIL ngay. Đây là bằng chứng test có giá trị,
không phải test cho có.
"""

from __future__ import annotations

import hmac
import json
import re
import secrets
import sys
import unicodedata
from datetime import datetime, timedelta
from pathlib import Path

# ======================================================================
# 1. DỮ LIỆU MẪU (giống seed_data.py)
# ======================================================================

GENRES = [
    "Hành động",
    "Tình cảm",
    "Khoa học viễn tưởng",
    "Kinh dị",
    "Hài",
    "Hoạt hình",
    "Tâm lý",
    "Phiêu lưu",
]

SORT_OPTIONS = {
    "popular": "Phổ biến nhất",
    "rating": "Đánh giá cao nhất",
    "newest": "Mới nhất",
    "title": "Tên A–Z",
}

# id, title, year, duration, genre, director, cast, rating, views, is_featured
_MOVIE_ROWS = [
    (1, "Thành Phố Không Ngủ", 2025, 128, "Hành động", "Trần Minh Khoa",
     "Lê Hoàng Nam, Phạm Thu Hà, Đỗ Quốc Bảo", 8.7, 98200, 1),
    (2, "Mùa Hạ Cuối Cùng", 2024, 104, "Tình cảm", "Nguyễn Thanh Mai",
     "Vũ Khánh Linh, Hoàng Đức Anh", 8.4, 76400, 1),
    (3, "Tín Hiệu Từ Sao Hỏa", 2026, 141, "Khoa học viễn tưởng", "Phạm Anh Tuấn",
     "Ngô Phương Thảo, Trần Đức Huy, Lý Minh Quân", 9.0, 121500, 1),
    (4, "Căn Nhà Cuối Hẻm", 2023, 97, "Kinh dị", "Đặng Thu Trang",
     "Bùi Ngọc Anh, Phan Văn Sơn", 7.9, 58900, 0),
    (5, "Ông Nội Học Lập Trình", 2025, 102, "Hài", "Lê Quang Huy",
     "Trịnh Văn Đức, Mai Phương Chi, Hồ Anh Tú", 8.2, 84300, 1),
    (6, "Chú Mèo Đi Tìm Mùa Xuân", 2024, 88, "Hoạt hình", "Võ Ngọc Diệp",
     "Giọng đọc: Chu Thanh Vân, Đặng Hải Đăng", 8.8, 91700, 1),
    (7, "Người Giữ Ký Ức", 2022, 119, "Tâm lý", "Hoàng Lan Anh",
     "Dương Thu Hiền, Nguyễn Mạnh Cường", 8.6, 47200, 0),
    (8, "Đảo Mây", 2025, 116, "Phiêu lưu", "Trương Quốc Việt",
     "Phan Khánh Vy, Lưu Đức Thịnh, Tạ Minh Châu", 8.1, 69800, 0),
    (9, "Đường Đua Nửa Đêm", 2023, 109, "Hành động", "Bùi Thanh Tùng",
     "Kiều Anh Tuấn, Võ Thùy Dương", 7.8, 65400, 0),
    (10, "Thư Gửi Ngày Mai", 2026, 101, "Tình cảm", "Nguyễn Thanh Mai",
     "Đỗ Phương Linh, Trần Gia Bảo", 8.5, 72100, 0),
    (11, "Vương Quốc Dưới Biển", 2024, 94, "Hoạt hình", "Võ Ngọc Diệp",
     "Giọng đọc: Phạm Khánh Ngân, Vũ Tiến Đạt", 8.3, 53600, 0),
    (12, "Bóng Ma Trong Máy Chủ", 2025, 112, "Kinh dị", "Đặng Thu Trang",
     "Lý Hoàng Phúc, Chu Mỹ Linh", 8.0, 60800, 0),
]

MOVIES = [
    {
        "id": row[0],
        "title": row[1],
        "year": row[2],
        "duration_minutes": row[3],
        "genre": row[4],
        "director": row[5],
        "cast": row[6],
        "rating": row[7],
        "views": row[8],
        "is_featured": row[9],
    }
    for row in _MOVIE_ROWS
]

# password_hash mô phỏng: "HASH::<mật khẩu thô>"
USERS = [
    {
        "id": 1,
        "full_name": "Quản trị viên CineExcel",
        "email": "admin@cineexcel.local",
        "password_hash": "HASH::Admin@123",
        "role": "admin",
        "is_active": 1,
    },
    {
        "id": 2,
        "full_name": "Người dùng Demo",
        "email": "demo@cineexcel.local",
        "password_hash": "HASH::Demo@123",
        "role": "user",
        "is_active": 1,
    },
    {
        "id": 3,
        "full_name": "Tài khoản bị khóa",
        "email": "locked@cineexcel.local",
        "password_hash": "HASH::Locked@123",
        "role": "user",
        "is_active": 0,
    },
]

# ======================================================================
# 2. LOGIC NGHIỆP VỤ (bản sao từ cineexcel/services/*.py)
# ======================================================================

EMAIL_PATTERN = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
MIN_PASSWORD_LENGTH = 8
MAX_FULL_NAME_LENGTH = 80
MAX_COMMENT_LENGTH = 500


def normalize_email(email: str) -> str:
    """auth_service.normalize_email"""
    return (email or "").strip().lower()


def is_valid_email(email: str) -> bool:
    """auth_service.is_valid_email"""
    return bool(EMAIL_PATTERN.match(normalize_email(email)))


def verify_password(password_hash: str, password: str) -> bool:
    """auth_service.verify_password (bản lab, không dùng Werkzeug)."""
    if not password_hash:
        return False
    return password_hash == f"HASH::{password}"


def validate_registration(
    full_name: str,
    email: str,
    password: str,
    confirm_password: str,
    existing_emails: set[str],
) -> list[str]:
    """auth_service.validate_registration - V(G) ≈ 8."""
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


def authenticate_user(
    users: list[dict], email: str, password: str
) -> tuple[dict | None, str | None]:
    """auth_service.authenticate_user - V(G) ≈ 4."""
    clean_email = normalize_email(email)
    if not clean_email or not password:
        return None, "Vui lòng nhập đầy đủ email và mật khẩu."

    user = next(
        (item for item in users if normalize_email(str(item.get("email") or "")) == clean_email),
        None,
    )
    if user is None or not verify_password(str(user.get("password_hash") or ""), password):
        return None, "Email hoặc mật khẩu không đúng."

    if int(user.get("is_active") or 0) != 1:
        return None, "Tài khoản của bạn đang bị khóa. Hãy liên hệ quản trị viên."

    return user, None


def is_admin(user: dict | None) -> bool:
    """auth_service.is_admin"""
    return bool(user) and user.get("role") == "admin"


RESET_TOKEN_TTL_MINUTES = 30


def validate_new_password(new_password: str, confirm_password: str) -> list[str]:
    """auth_service.validate_new_password - V(G) ≈ 3."""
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
    """auth_service.validate_password_change - V(G) ≈ 6."""
    if not current_password or not new_password or not confirm_password:
        return ["Vui lòng nhập đầy đủ mật khẩu hiện tại, mật khẩu mới và xác nhận."]

    errors: list[str] = []
    if not verify_password(password_hash, current_password):
        errors.append("Mật khẩu hiện tại không đúng.")

    errors.extend(validate_new_password(new_password, confirm_password))

    if new_password == current_password:
        errors.append("Mật khẩu mới phải khác mật khẩu hiện tại.")

    return errors


def create_reset_token(now: datetime | None = None) -> tuple[str, str]:
    """auth_service.create_reset_token"""
    moment = now or datetime.now()
    expires = moment + timedelta(minutes=RESET_TOKEN_TTL_MINUTES)
    return secrets.token_urlsafe(32), expires.isoformat(timespec="seconds")


def is_reset_token_valid(
    user: dict | None, token: str, now: datetime | None = None
) -> bool:
    """auth_service.is_reset_token_valid - V(G) ≈ 7."""
    if not user:
        return False
    stored = str(user.get("reset_token") or "")
    expires_raw = str(user.get("reset_expires_at") or "")
    if not stored or not token or not expires_raw:
        return False
    if not hmac.compare_digest(stored, token):
        return False
    try:
        expires = datetime.fromisoformat(expires_raw)
    except ValueError:
        return False
    return (now or datetime.now()) < expires


def _searchable_text(movie: dict) -> str:
    parts = [
        str(movie.get("title") or ""),
        str(movie.get("genre") or ""),
        str(movie.get("director") or ""),
        str(movie.get("cast") or ""),
    ]
    return " ".join(parts).lower()


def filter_movies(
    movies: list[dict], query: str = "", genre: str = "", sort: str = "popular"
) -> list[dict]:
    """movie_service.filter_movies - V(G) ≈ 10."""
    result = list(movies)
    clean_query = (query or "").strip().lower()
    clean_genre = (genre or "").strip()

    if clean_query:
        result = [movie for movie in result if clean_query in _searchable_text(movie)]
    if clean_genre:
        result = [movie for movie in result if movie.get("genre") == clean_genre]

    if sort == "rating":
        result.sort(
            key=lambda m: (float(m.get("rating") or 0), int(m.get("views") or 0)),
            reverse=True,
        )
    elif sort == "newest":
        result.sort(key=lambda m: (int(m.get("year") or 0), int(m.get("id") or 0)), reverse=True)
    elif sort == "title":
        result.sort(key=lambda m: str(m.get("title") or "").lower())
    else:
        result.sort(
            key=lambda m: (int(m.get("views") or 0), float(m.get("rating") or 0)),
            reverse=True,
        )
    return result


def paginate(items: list[dict], page: int, per_page: int = 9) -> tuple[list[dict], int, int]:
    """movie_service.paginate - V(G) ≈ 2."""
    if per_page < 1:
        per_page = 9
    total_pages = max(1, (len(items) + per_page - 1) // per_page)
    current_page = min(max(1, page), total_pages)
    start = (current_page - 1) * per_page
    return items[start: start + per_page], current_page, total_pages


def validate_review(rating, comment: str) -> tuple[int, str, list[str]]:
    """library_service.validate_review - V(G) ≈ 4."""
    errors: list[str] = []
    try:
        clean_rating = int(str(rating).strip())
    except (TypeError, ValueError):
        clean_rating = 0
    clean_comment = (comment or "").strip()

    if clean_rating < 1 or clean_rating > 5:
        errors.append("Hãy chọn điểm đánh giá từ 1 đến 5 sao.")
    if len(clean_comment) > MAX_COMMENT_LENGTH:
        errors.append(f"Bình luận không được dài quá {MAX_COMMENT_LENGTH} ký tự.")
    return clean_rating, clean_comment, errors


def toggle_watchlist(
    rows: list[dict], user_id: int, movie_id: int
) -> tuple[bool, str]:
    """library_service.toggle_watchlist - V(G) ≈ 3 (chạy trên list trong bộ nhớ)."""
    for row in rows:
        if row.get("user_id") == user_id and row.get("movie_id") == movie_id:
            rows.remove(row)
            return False, "Đã xóa phim khỏi danh sách xem sau."

    rows.append({"user_id": user_id, "movie_id": movie_id})
    return True, "Đã thêm phim vào danh sách xem sau."


def check_csrf(expected: str, supplied: str) -> tuple[bool, str]:
    """routes.check_csrf - V(G) ≈ 2."""
    if not expected or not hmac.compare_digest(expected, supplied):
        return False, "Phiên làm việc đã hết hạn. Hãy tải lại trang và thử lại."
    return True, ""


def safe_next_url(raw: str | None) -> str:
    """routes._safe_next_url - chặn open redirect."""
    if raw and raw.startswith("/") and not raw.startswith("//"):
        return raw
    return "/"


def require_login(user: dict | None, next_path: str) -> str:
    """routes.login_required (rút gọn còn phần quyết định)."""
    if user is not None:
        return "OK"
    return f"302 /login?next={next_path}"


def open_admin(user: dict | None) -> str:
    """routes.admin_required (rút gọn: chưa đăng nhập / không phải admin / hợp lệ)."""
    if user is None:
        return "302 /login?next=/admin"
    return "200" if is_admin(user) else "403"


# ======================================================================
# 3. ADAPTER: biến mỗi test case thành một lời gọi hàm
# ======================================================================


def _user_by_email(email: str) -> dict | None:
    clean = normalize_email(email)
    return next((user for user in USERS if user["email"] == clean), None)


def _registration(payload: dict) -> str:
    args = payload.get("args", {})
    errors = validate_registration(
        full_name=args.get("full_name", ""),
        email=args.get("email", ""),
        password=args.get("password", ""),
        confirm_password=args.get("confirm_password", ""),
        existing_emails={user["email"] for user in USERS},
    )
    return " | ".join(errors) if errors else "OK"


def _login(payload: dict) -> str:
    args = payload.get("args", {})
    user, error = authenticate_user(USERS, args.get("email", ""), args.get("password", ""))
    return f"OK {user['email']}" if user else f"ERR {error}"


def _movie_list(payload: dict) -> str:
    """Ghép routes.movie_list: parse page -> filter -> paginate."""
    args = payload.get("args", {})
    try:
        page = int(str(args.get("page", 1)))
    except ValueError:
        page = 1

    sort = args.get("sort", "popular")
    if sort not in SORT_OPTIONS:
        sort = "popular"

    filtered = filter_movies(
        MOVIES,
        query=args.get("query", ""),
        genre=args.get("genre", ""),
        sort=sort,
    )
    items, current_page, total_pages = paginate(filtered, page=page, per_page=9)
    first = items[0]["id"] if items else 0
    return (
        f"count={len(filtered)}; page={current_page}; "
        f"total={total_pages}; first={first}"
    )


def _review(payload: dict) -> str:
    args = payload.get("args", {})
    clean_rating, _comment, errors = validate_review(
        args.get("rating", ""), args.get("comment", "")
    )
    if errors:
        return " | ".join(errors)
    return f"updated {clean_rating}" if args.get("existing") else f"created {clean_rating}"


def _watchlist(payload: dict) -> str:
    args = payload.get("args", {})
    movie_id = int(args.get("movie_id", 0))
    if movie_id not in {movie["id"] for movie in MOVIES}:
        return "404"
    rows = [dict(row) for row in args.get("rows", [])]
    added, _message = toggle_watchlist(rows, int(args.get("user_id", 2)), movie_id)
    return f"{'added' if added else 'removed'} {movie_id}"


def _csrf(payload: dict) -> str:
    args = payload.get("args", {})
    ok, message = check_csrf(args.get("expected", ""), args.get("supplied", ""))
    return "OK" if ok else f"400 {message}"


def _safe_next(payload: dict) -> str:
    return safe_next_url(payload.get("args", {}).get("raw"))


def _require_login(payload: dict) -> str:
    args = payload.get("args", {})
    return require_login(args.get("user"), args.get("next", "/"))


def _admin(payload: dict) -> str:
    role = payload.get("args", {}).get("role")
    return open_admin({"role": role} if role else None)


def _password_change(payload: dict) -> str:
    args = payload.get("args", {})
    errors = validate_password_change(
        args.get("current", ""),
        args.get("new", ""),
        args.get("confirm", ""),
        args.get("hash", ""),
    )
    return " | ".join(errors) if errors else "OK"


def _reset_token(payload: dict) -> str:
    args = payload.get("args", {})
    user = {
        "reset_token": args.get("stored", ""),
        "reset_expires_at": args.get("expires", ""),
    }
    now_raw = args.get("now")
    now = datetime.fromisoformat(now_raw) if now_raw else None
    return "OK" if is_reset_token_valid(user, args.get("token", ""), now) else "INVALID"


HANDLERS = {
    "validate_registration": _registration,
    "authenticate_user": _login,
    "movie_list": _movie_list,
    "review": _review,
    "watchlist": _watchlist,
    "check_csrf": _csrf,
    "safe_next_url": _safe_next,
    "require_login": _require_login,
    "open_admin": _admin,
    "password_change": _password_change,
    "reset_token": _reset_token,
}


def run_case(payload: dict) -> str:
    fn = payload.get("fn", "")
    handler = HANDLERS.get(fn)
    if handler is None:
        raise ValueError(f"Không biết hàm '{fn}'. Các hàm hợp lệ: {sorted(HANDLERS)}")
    return handler(payload)


# ======================================================================
# 4. TOÀN BỘ TEST CASE (khớp 1-1 với test-cases-cineexcel.xlsx)
# ======================================================================

def _exact_length(seed: str, length: int) -> str:
    """Sinh chuỗi đúng `length` ký tự và không bị .strip() làm đổi độ dài."""
    text = (seed * (length // len(seed) + 1))[:length]
    if text.endswith(" "):
        text = text[:-1] + "x"
    return text


NEW_EMAIL = "tc.moi@cineexcel.local"
NAME_80 = _exact_length("Nguyễn Văn Kiểm Thử ", 80)
NAME_81 = _exact_length("Nguyễn Văn Kiểm Thử ", 81)
COMMENT_500 = _exact_length("Nội dung kiểm thử cho bài kiểm thử hộp trắng. ", 500)
COMMENT_501 = _exact_length("Nội dung kiểm thử cho bài kiểm thử hộp trắng. ", 501)


def _case(tc_id: str, module: str, name: str, fn: str, args: dict, expected: str, note: str = "") -> dict:
    return {
        "id": tc_id,
        "module": module,
        "name": name,
        "payload": {"fn": fn, "args": args},
        "expected": expected,
        "note": note,
    }


TESTS: list[dict] = [
    # ---------------- ĐĂNG KÝ ----------------
    _case("TC-REG-01", "Đăng ký", "Đăng ký thành công với dữ liệu hợp lệ",
          "validate_registration",
          {"full_name": "Nguyễn Văn Test", "email": NEW_EMAIL,
           "password": "MatKhau123", "confirm_password": "MatKhau123"},
          "OK", "Nhánh không lỗi"),
    _case("TC-REG-02", "Đăng ký", "Họ tên để trống",
          "validate_registration",
          {"full_name": "", "email": NEW_EMAIL,
           "password": "MatKhau123", "confirm_password": "MatKhau123"},
          "Họ tên phải có ít nhất 2 ký tự."),
    _case("TC-REG-03", "Đăng ký", "Họ tên 1 ký tự (biên dưới - 1)",
          "validate_registration",
          {"full_name": "A", "email": NEW_EMAIL,
           "password": "MatKhau123", "confirm_password": "MatKhau123"},
          "Họ tên phải có ít nhất 2 ký tự."),
    _case("TC-REG-04", "Đăng ký", "Họ tên đúng 2 ký tự (biên dưới)",
          "validate_registration",
          {"full_name": "An", "email": NEW_EMAIL,
           "password": "MatKhau123", "confirm_password": "MatKhau123"},
          "OK"),
    _case("TC-REG-05", "Đăng ký", "Họ tên 80 ký tự (biên trên)",
          "validate_registration",
          {"full_name": NAME_80, "email": NEW_EMAIL,
           "password": "MatKhau123", "confirm_password": "MatKhau123"},
          "OK"),
    _case("TC-REG-06", "Đăng ký", "Họ tên 81 ký tự (biên trên + 1)",
          "validate_registration",
          {"full_name": NAME_81, "email": NEW_EMAIL,
           "password": "MatKhau123", "confirm_password": "MatKhau123"},
          "Họ tên không được dài quá 80 ký tự."),
    _case("TC-REG-07", "Đăng ký", "Email để trống",
          "validate_registration",
          {"full_name": "Nguyễn Văn Test", "email": "",
           "password": "MatKhau123", "confirm_password": "MatKhau123"},
          "Vui lòng nhập email."),
    _case("TC-REG-08", "Đăng ký", "Email sai định dạng (không có @)",
          "validate_registration",
          {"full_name": "Nguyễn Văn Test", "email": "abc",
           "password": "MatKhau123", "confirm_password": "MatKhau123"},
          "Email chưa đúng định dạng, ví dụ: ban@example.com."),
    _case("TC-REG-09", "Đăng ký", "Email sai định dạng (thiếu tên miền)",
          "validate_registration",
          {"full_name": "Nguyễn Văn Test", "email": "a@b",
           "password": "MatKhau123", "confirm_password": "MatKhau123"},
          "Email chưa đúng định dạng, ví dụ: ban@example.com."),
    _case("TC-REG-10", "Đăng ký", "Email đã tồn tại trong hệ thống",
          "validate_registration",
          {"full_name": "Nguyễn Văn Test", "email": "demo@cineexcel.local",
           "password": "MatKhau123", "confirm_password": "MatKhau123"},
          "Email này đã được đăng ký. Hãy đăng nhập hoặc dùng email khác."),
    _case("TC-REG-11", "Đăng ký", "Email trùng nhưng viết hoa và có khoảng trắng",
          "validate_registration",
          {"full_name": "Nguyễn Văn Test", "email": "  DEMO@CineExcel.Local  ",
           "password": "MatKhau123", "confirm_password": "MatKhau123"},
          "Email này đã được đăng ký. Hãy đăng nhập hoặc dùng email khác.",
          "Kiểm tra normalize_email(): strip + lower"),
    _case("TC-REG-12", "Đăng ký", "Mật khẩu 7 ký tự (biên dưới - 1)",
          "validate_registration",
          {"full_name": "Nguyễn Văn Test", "email": NEW_EMAIL,
           "password": "1234567", "confirm_password": "1234567"},
          "Mật khẩu phải có ít nhất 8 ký tự."),
    _case("TC-REG-13", "Đăng ký", "Mật khẩu đúng 8 ký tự (biên dưới)",
          "validate_registration",
          {"full_name": "Nguyễn Văn Test", "email": NEW_EMAIL,
           "password": "12345678", "confirm_password": "12345678"},
          "OK"),
    _case("TC-REG-14", "Đăng ký", "Nhập lại mật khẩu không khớp",
          "validate_registration",
          {"full_name": "Nguyễn Văn Test", "email": NEW_EMAIL,
           "password": "MatKhau123", "confirm_password": "MatKhau124"},
          "Mật khẩu nhập lại chưa khớp với mật khẩu."),
    _case("TC-REG-15", "Đăng ký", "Nhiều lỗi cùng lúc (gộp thông báo)",
          "validate_registration",
          {"full_name": "A", "email": "", "password": "123", "confirm_password": "456"},
          "Họ tên phải có ít nhất 2 ký tự. | Vui lòng nhập email. | "
          "Mật khẩu phải có ít nhất 8 ký tự. | Mật khẩu nhập lại chưa khớp với mật khẩu.",
          "errors được cộng dồn, không dừng ở lỗi đầu"),
    _case("TC-REG-16", "Đăng ký", "Gửi form thiếu CSRF token",
          "check_csrf",
          {"expected": "", "supplied": ""},
          "400 Phiên làm việc đã hết hạn. Hãy tải lại trang và thử lại."),
    _case("TC-REG-17", "Đăng ký", "Mật khẩu và nhập lại đều rỗng",
          "validate_registration",
          {"full_name": "Nguyễn Văn Test", "email": NEW_EMAIL,
           "password": "", "confirm_password": ""},
          "Mật khẩu phải có ít nhất 8 ký tự."),
    _case("TC-REG-18", "Đăng ký", "Họ tên chỉ gồm khoảng trắng",
          "validate_registration",
          {"full_name": "   ", "email": NEW_EMAIL,
           "password": "MatKhau123", "confirm_password": "MatKhau123"},
          "Họ tên phải có ít nhất 2 ký tự.", "full_name.strip() trước khi đo"),

    # ---------------- ĐĂNG NHẬP ----------------
    _case("TC-LOG-01", "Đăng nhập", "Đăng nhập đúng tài khoản người dùng",
          "authenticate_user",
          {"email": "demo@cineexcel.local", "password": "Demo@123"},
          "OK demo@cineexcel.local"),
    _case("TC-LOG-02", "Đăng nhập", "Email để trống",
          "authenticate_user",
          {"email": "", "password": "Demo@123"},
          "ERR Vui lòng nhập đầy đủ email và mật khẩu."),
    _case("TC-LOG-03", "Đăng nhập", "Mật khẩu để trống",
          "authenticate_user",
          {"email": "demo@cineexcel.local", "password": ""},
          "ERR Vui lòng nhập đầy đủ email và mật khẩu."),
    _case("TC-LOG-04", "Đăng nhập", "Email và mật khẩu đều để trống",
          "authenticate_user",
          {"email": "", "password": ""},
          "ERR Vui lòng nhập đầy đủ email và mật khẩu."),
    _case("TC-LOG-05", "Đăng nhập", "Sai mật khẩu",
          "authenticate_user",
          {"email": "demo@cineexcel.local", "password": "SaiMatKhau"},
          "ERR Email hoặc mật khẩu không đúng."),
    _case("TC-LOG-06", "Đăng nhập", "Email không tồn tại",
          "authenticate_user",
          {"email": "khongtontai@cineexcel.local", "password": "Demo@123"},
          "ERR Email hoặc mật khẩu không đúng.",
          "Cùng thông báo với sai mật khẩu để không lộ email"),
    _case("TC-LOG-07", "Đăng nhập", "Email viết hoa kèm khoảng trắng, mật khẩu đúng",
          "authenticate_user",
          {"email": "  DEMO@CINEEXCEL.LOCAL  ", "password": "Demo@123"},
          "OK demo@cineexcel.local"),
    _case("TC-LOG-08", "Đăng nhập", "Tài khoản đang bị khóa (is_active = 0)",
          "authenticate_user",
          {"email": "locked@cineexcel.local", "password": "Locked@123"},
          "ERR Tài khoản của bạn đang bị khóa. Hãy liên hệ quản trị viên."),
    _case("TC-LOG-09", "Đăng nhập", "Đăng nhập tài khoản quản trị",
          "authenticate_user",
          {"email": "admin@cineexcel.local", "password": "Admin@123"},
          "OK admin@cineexcel.local"),
    _case("TC-LOG-10", "Đăng nhập", "Người dùng thường truy cập /admin",
          "open_admin", {"role": "user"}, "403"),
    _case("TC-LOG-11", "Đăng nhập", "Chưa đăng nhập truy cập /profile",
          "require_login", {"user": None, "next": "/profile"},
          "302 /login?next=/profile"),
    _case("TC-LOG-12", "Đăng nhập", "Quản trị viên mở trang quản trị",
          "open_admin", {"role": "admin"}, "200"),
    _case("TC-LOG-13", "Đăng nhập", "Email chứa chuỗi SQL Injection",
          "authenticate_user",
          {"email": "' OR 1=1 --", "password": "batky"},
          "ERR Email hoặc mật khẩu không đúng."),
    _case("TC-LOG-14", "Đăng nhập", "Mật khẩu đúng nhưng có khoảng trắng cuối",
          "authenticate_user",
          {"email": "demo@cineexcel.local", "password": "Demo@123 "},
          "ERR Email hoặc mật khẩu không đúng.",
          "email được trim, password thì không"),

    # ---------------- TÌM KIẾM ----------------
    _case("TC-SRC-01", "Tìm kiếm phim", "Tìm theo tên phim có kết quả",
          "movie_list", {"query": "sao hỏa", "page": 1},
          "count=1; page=1; total=1; first=3"),
    _case("TC-SRC-02", "Tìm kiếm phim", "Tìm theo tên đạo diễn",
          "movie_list", {"query": "Phạm Anh Tuấn", "page": 1},
          "count=1; page=1; total=1; first=3"),
    _case("TC-SRC-03", "Tìm kiếm phim", "Từ khóa không có kết quả",
          "movie_list", {"query": "zzzzz", "page": 1},
          "count=0; page=1; total=1; first=0"),
    _case("TC-SRC-04", "Tìm kiếm phim", "Lọc theo thể loại Hài",
          "movie_list", {"genre": "Hài", "page": 1},
          "count=1; page=1; total=1; first=5"),
    _case("TC-SRC-05", "Tìm kiếm phim", "Sắp xếp theo điểm đánh giá",
          "movie_list", {"sort": "rating", "page": 1},
          "count=12; page=1; total=2; first=3"),
    _case("TC-SRC-06", "Tìm kiếm phim", "Số trang bằng 0 (biên dưới)",
          "movie_list", {"page": 0},
          "count=12; page=1; total=2; first=3"),
    _case("TC-SRC-07", "Tìm kiếm phim", "Số trang không phải số",
          "movie_list", {"page": "abc"},
          "count=12; page=1; total=2; first=3"),
    _case("TC-SRC-08", "Tìm kiếm phim", "Số trang vượt quá tổng số trang",
          "movie_list", {"page": 999},
          "count=12; page=2; total=2; first=4"),
    _case("TC-SRC-09", "Tìm kiếm phim", "Tham số sắp xếp không hợp lệ",
          "movie_list", {"sort": "khong_hop_le", "page": 1},
          "count=12; page=1; total=2; first=3"),

    # ---------------- ĐÁNH GIÁ ----------------
    _case("TC-REV-01", "Đánh giá phim", "Gửi đánh giá mới 5 sao",
          "review", {"rating": 5, "comment": "Phim rất đáng xem", "existing": False},
          "created 5"),
    _case("TC-REV-02", "Đánh giá phim", "Cập nhật đánh giá đã tồn tại",
          "review", {"rating": 4, "comment": "Đánh giá cập nhật", "existing": True},
          "updated 4"),
    _case("TC-REV-03", "Đánh giá phim", "Điểm đánh giá bằng 0",
          "review", {"rating": 0, "comment": "", "existing": False},
          "Hãy chọn điểm đánh giá từ 1 đến 5 sao."),
    _case("TC-REV-04", "Đánh giá phim", "Điểm đánh giá bằng 6",
          "review", {"rating": 6, "comment": "", "existing": False},
          "Hãy chọn điểm đánh giá từ 1 đến 5 sao."),
    _case("TC-REV-05", "Đánh giá phim", "Điểm đánh giá không phải số",
          "review", {"rating": "abc", "comment": "", "existing": False},
          "Hãy chọn điểm đánh giá từ 1 đến 5 sao."),
    _case("TC-REV-06", "Đánh giá phim", "Bình luận 501 ký tự (vượt giới hạn)",
          "review", {"rating": 5, "comment": COMMENT_501, "existing": False},
          "Bình luận không được dài quá 500 ký tự."),
    _case("TC-REV-07", "Đánh giá phim", "Bình luận đúng 500 ký tự (biên trên)",
          "review", {"rating": 5, "comment": COMMENT_500, "existing": False},
          "created 5"),

    # ---------------- XEM SAU ----------------
    _case("TC-WL-01", "Xem sau", "Thêm phim vào danh sách xem sau",
          "watchlist", {"user_id": 2, "movie_id": 7, "rows": []},
          "added 7"),
    _case("TC-WL-02", "Xem sau", "Lưu phim không tồn tại",
          "watchlist", {"user_id": 2, "movie_id": 9999, "rows": []},
          "404"),
    _case("TC-WL-03", "Xem sau", "Chưa đăng nhập đã bấm lưu phim",
          "require_login", {"user": None, "next": "/movies/7/watchlist"},
          "302 /login?next=/movies/7/watchlist"),

    # ---------------- BẢO MẬT ----------------
    _case("TC-SEC-01", "Bảo mật", "Đăng nhập thiếu CSRF token",
          "check_csrf", {"expected": "", "supplied": ""},
          "400 Phiên làm việc đã hết hạn. Hãy tải lại trang và thử lại."),
    _case("TC-SEC-02", "Bảo mật", "Chặn open redirect qua tham số next",
          "safe_next_url", {"raw": "https://evil.example"}, "/"),
    _case("TC-SEC-03", "Bảo mật", "Chưa đăng nhập mở trang xem phim",
          "require_login", {"user": None, "next": "/watch/3"},
          "302 /login?next=/watch/3"),
    _case("TC-SEC-04", "Bảo mật", "Người dùng thường gọi API xóa phim của admin",
          "open_admin", {"role": "user"}, "403"),

    # ---------------- ĐỔI MẬT KHẨU ----------------
    _case("TC-PWD-01", "Đổi mật khẩu", "Dữ liệu hợp lệ",
          "password_change",
          {"current": "Demo@123", "new": "MatKhauMoi@1",
           "confirm": "MatKhauMoi@1", "hash": "HASH::Demo@123"},
          "OK"),
    _case("TC-PWD-02", "Đổi mật khẩu", "Thiếu mật khẩu hiện tại",
          "password_change",
          {"current": "", "new": "MatKhauMoi@1",
           "confirm": "MatKhauMoi@1", "hash": "HASH::Demo@123"},
          "Vui lòng nhập đầy đủ mật khẩu hiện tại, mật khẩu mới và xác nhận."),
    _case("TC-PWD-03", "Đổi mật khẩu", "Sai mật khẩu hiện tại",
          "password_change",
          {"current": "SaiMatKhau", "new": "MatKhauMoi@1",
           "confirm": "MatKhauMoi@1", "hash": "HASH::Demo@123"},
          "Mật khẩu hiện tại không đúng."),
    _case("TC-PWD-04", "Đổi mật khẩu", "Mật khẩu mới 7 ký tự (biên dưới - 1)",
          "password_change",
          {"current": "Demo@123", "new": "1234567",
           "confirm": "1234567", "hash": "HASH::Demo@123"},
          "Mật khẩu mới phải có ít nhất 8 ký tự."),
    _case("TC-PWD-05", "Đổi mật khẩu", "Nhập lại mật khẩu không khớp",
          "password_change",
          {"current": "Demo@123", "new": "MatKhauMoi@1",
           "confirm": "KhacMatKhau@1", "hash": "HASH::Demo@123"},
          "Mật khẩu nhập lại chưa khớp với mật khẩu mới."),
    _case("TC-PWD-06", "Đổi mật khẩu", "Mật khẩu mới trùng mật khẩu hiện tại",
          "password_change",
          {"current": "Demo@123", "new": "Demo@123",
           "confirm": "Demo@123", "hash": "HASH::Demo@123"},
          "Mật khẩu mới phải khác mật khẩu hiện tại."),

    # ---------------- TOKEN QUÊN MẬT KHẨU ----------------
    _case("TC-TOK-01", "Quên mật khẩu", "Token đúng và còn hạn",
          "reset_token",
          {"stored": "token-abc", "token": "token-abc",
           "expires": "2026-01-01T12:30:00", "now": "2026-01-01T12:00:00"},
          "OK"),
    _case("TC-TOK-02", "Quên mật khẩu", "Token không khớp",
          "reset_token",
          {"stored": "token-abc", "token": "token-xyz",
           "expires": "2026-01-01T12:30:00", "now": "2026-01-01T12:00:00"},
          "INVALID"),
    _case("TC-TOK-03", "Quên mật khẩu", "Đúng thời điểm hết hạn (biên)",
          "reset_token",
          {"stored": "token-abc", "token": "token-abc",
           "expires": "2026-01-01T12:30:00", "now": "2026-01-01T12:30:00"},
          "INVALID"),
    _case("TC-TOK-04", "Quên mật khẩu", "Thời điểm hết hạn không hợp lệ",
          "reset_token",
          {"stored": "token-abc", "token": "token-abc",
           "expires": "khong-phai-ngay", "now": "2026-01-01T12:00:00"},
          "INVALID"),
    _case("TC-TOK-05", "Quên mật khẩu", "Tài khoản chưa có token",
          "reset_token",
          {"stored": "", "token": "token-abc",
           "expires": "2026-01-01T12:30:00", "now": "2026-01-01T12:00:00"},
          "INVALID"),
]


# ======================================================================
# 5. CHẠY THỬ / XUẤT JSON CHO CPH
# ======================================================================


def _pretty(payload: dict) -> str:
    return json.dumps(payload, ensure_ascii=False, indent=2)


def run_all(verbose: bool = True) -> int:
    passed = 0
    failures: list[tuple[dict, str]] = []
    for case in TESTS:
        actual = run_case(case["payload"])
        if actual == case["expected"]:
            passed += 1
        else:
            failures.append((case, actual))

    if verbose:
        for case, actual in failures:
            print(f"[FAIL] {case['id']}  {case['name']}")
            print(f"       mong đợi: {case['expected']}")
            print(f"       thực tế : {actual}")
        print(f"\nTổng: {len(TESTS)} · Pass: {passed} · Fail: {len(failures)}")
    return 0 if not failures else 1


def list_cases() -> None:
    module = None
    for case in TESTS:
        if case["module"] != module:
            module = case["module"]
            print(f"\n== {module} ==")
        print(f"  {case['id']:<12} {case['name']}")


def show_case(tc_id: str) -> int:
    case = next((item for item in TESTS if item["id"].upper() == tc_id.upper()), None)
    if case is None:
        print(f"Không có test case {tc_id}. Dùng --list để xem danh sách.")
        return 2

    actual = run_case(case["payload"])
    ok = actual == case["expected"]

    print(f"{case['id']}  ·  {case['module']}  ·  {case['name']}")
    if case["note"]:
        print(f"Ghi chú: {case['note']}")
    print("\n--- INPUT (dán vào CPH) ---")
    print(_pretty(case["payload"]))
    print("\n--- OUTPUT MONG ĐỢI ---")
    print(case["expected"])
    print("\n--- OUTPUT THỰC TẾ ---")
    print(actual)
    print("\nKẾT QUẢ:", "PASS" if ok else "FAIL")
    return 0 if ok else 1


def export_json(path: Path) -> None:
    data = [
        {"input": _pretty(case["payload"]), "output": case["expected"]}
        for case in TESTS
    ]
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Đã ghi {len(data)} test case vào {path}")
    print("Trong VS Code: mở panel CPH -> Import Testcases -> chọn file này.")


def _force_utf8_io() -> None:
    """Ép UTF-8 cho stdin/stdout/stderr.

    CPH chạy file qua pipe trên Windows: Python lấy encoding theo locale
    (thường là cp1252/cp437), nên in tiếng Việt sẽ ném UnicodeEncodeError và
    test hiện "Traceback" thay vì kết quả. Đây chính là lỗi làm các test có
    thông báo tiếng Việt bị FAIL oan.
    """
    for stream in (sys.stdin, sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def main(argv: list[str]) -> int:
    _force_utf8_io()
    if not argv or argv[0] not in {"--list", "--all", "--case", "--export-json"}:
        raw = sys.stdin.read().strip()
        if not raw:
            print("Không có dữ liệu trên stdin.")
            print("Chạy 'python whitebox_lab.py --list' để xem 66 test case,")
            print("hoặc mở panel CPH và Import Testcases từ cph_testcases.json.")
            return 0
        try:
            payload = json.loads(raw)
        except json.JSONDecodeError as exc:
            print(f"Input không phải JSON hợp lệ: {exc}")
            return 2
        print(run_case(payload))
        return 0

    if argv[0] == "--list":
        list_cases()
        return 0
    if argv[0] == "--all":
        return run_all()
    if argv[0] == "--case":
        if len(argv) < 2:
            print("Thiếu mã test case. Ví dụ: --case TC-REG-06")
            return 2
        return show_case(argv[1])
    if argv[0] == "--export-json":
        target = Path(argv[1]) if len(argv) > 1 else Path(__file__).with_name("cph_testcases.json")
        export_json(target)
        return 0
    return 2


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))

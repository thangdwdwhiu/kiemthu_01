"""Seed data: demo accounts, a fictional movie catalogue and sample reviews.

All movie titles, people and posters in this project are fictional sample
data created for the assignment, so the app needs no external API, no API key
and no copyrighted artwork. Poster files live in ``static/posters/``.
"""

from __future__ import annotations

from datetime import datetime
from typing import Any

from cineexcel.database import ExcelRepository
from cineexcel.services.auth_service import hash_password
from cineexcel.services.movie_service import slugify

DEMO_ADMIN = {
    "full_name": "Quản trị viên CineExcel",
    "email": "admin@cineexcel.local",
    "password": "Admin@123",
    "role": "admin",
}

DEMO_USER = {
    "full_name": "Người dùng Demo",
    "email": "demo@cineexcel.local",
    "password": "Demo@123",
    "role": "user",
}

# Tài khoản bị khóa, dùng làm dữ liệu kiểm thử cho nhánh
# "Tài khoản của bạn đang bị khóa" trong auth_service.authenticate_user().
DEMO_LOCKED = {
    "full_name": "Tài khoản bị khóa",
    "email": "locked@cineexcel.local",
    "password": "Locked@123",
    "role": "user",
}

# Tài khoản riêng cho test đổi mật khẩu, để không làm đổi mật khẩu demo.
DEMO_CHANGEPW = {
    "full_name": "Tài khoản đổi mật khẩu",
    "email": "changepw@cineexcel.local",
    "password": "Change@123",
    "role": "user",
}

# title, year, duration, genre, director, cast, description, rating, views, featured
_MOVIE_ROWS: list[tuple[Any, ...]] = [
    (
        "Thành Phố Không Ngủ",
        2025,
        128,
        "Hành động",
        "Trần Minh Khoa",
        "Lê Hoàng Nam, Phạm Thu Hà, Đỗ Quốc Bảo",
        "Một điều tra viên trẻ truy đuổi mạng lưới tội phạm công nghệ trong "
        "một thành phố không bao giờ tắt đèn, nơi mọi camera đều có thể nói dối.",
        8.7,
        98200,
        1,
    ),
    (
        "Mùa Hạ Cuối Cùng",
        2024,
        104,
        "Tình cảm",
        "Nguyễn Thanh Mai",
        "Vũ Khánh Linh, Hoàng Đức Anh",
        "Hai người bạn thời niên thiếu gặp lại nhau ở thị trấn ven biển sau "
        "mười năm xa cách, đúng vào mùa hè cuối cùng trước khi con đường cũ bị xóa khỏi bản đồ.",
        8.4,
        76400,
        1,
    ),
    (
        "Tín Hiệu Từ Sao Hỏa",
        2026,
        141,
        "Khoa học viễn tưởng",
        "Phạm Anh Tuấn",
        "Ngô Phương Thảo, Trần Đức Huy, Lý Minh Quân",
        "Trạm nghiên cứu trên sao Hỏa nhận được một tín hiệu lặp lại bằng "
        "tiếng Việt. Đội phi hành gia phải quyết định trả lời hay giữ im lặng.",
        9.0,
        121500,
        1,
    ),
    (
        "Căn Nhà Cuối Hẻm",
        2023,
        97,
        "Kinh dị",
        "Đặng Thu Trang",
        "Bùi Ngọc Anh, Phan Văn Sơn",
        "Một cặp vợ chồng chuyển vào căn nhà giá rẻ cuối hẻm và dần nhận ra "
        "hàng xóm chỉ xuất hiện trong gương, không bao giờ ngoài đời thật.",
        7.9,
        58900,
        0,
    ),
    (
        "Ông Nội Học Lập Trình",
        2025,
        102,
        "Hài",
        "Lê Quang Huy",
        "Trịnh Văn Đức, Mai Phương Chi, Hồ Anh Tú",
        "Ở tuổi bảy mươi, ông nội quyết định học lập trình để làm game tặng "
        "cháu gái, và vô tình trở thành hiện tượng trong lớp học toàn sinh viên.",
        8.2,
        84300,
        1,
    ),
    (
        "Chú Mèo Đi Tìm Mùa Xuân",
        2024,
        88,
        "Hoạt hình",
        "Võ Ngọc Diệp",
        "Giọng đọc: Chu Thanh Vân, Đặng Hải Đăng",
        "Chú mèo Mướp rời mái nhà cũ, băng qua khu rừng giấy và dòng sông "
        "ánh sáng để tìm lại mùa xuân cho cả khu phố.",
        8.8,
        91700,
        1,
    ),
    (
        "Người Giữ Ký Ức",
        2022,
        119,
        "Tâm lý",
        "Hoàng Lan Anh",
        "Dương Thu Hiền, Nguyễn Mạnh Cường",
        "Một thủ thư lưu trữ ký ức của người khác trong những chiếc hộp gỗ, "
        "cho đến ngày cô tìm thấy chiếc hộp mang tên chính mình.",
        8.6,
        47200,
        0,
    ),
    (
        "Đảo Mây",
        2025,
        116,
        "Phiêu lưu",
        "Trương Quốc Việt",
        "Phan Khánh Vy, Lưu Đức Thịnh, Tạ Minh Châu",
        "Nhóm bạn trẻ chế tạo khinh khí cầu từ vật liệu tái chế để chạm tới "
        "hòn đảo chỉ xuất hiện phía trên những đám mây sau cơn bão.",
        8.1,
        69800,
        0,
    ),
    (
        "Đường Đua Nửa Đêm",
        2023,
        109,
        "Hành động",
        "Bùi Thanh Tùng",
        "Kiều Anh Tuấn, Võ Thùy Dương",
        "Một tay đua đường phố buộc phải tham gia giải đua bí mật xuyên qua "
        "ba tỉnh trong một đêm để chuộc lại chiếc xe của người cha.",
        7.8,
        65400,
        0,
    ),
    (
        "Thư Gửi Ngày Mai",
        2026,
        101,
        "Tình cảm",
        "Nguyễn Thanh Mai",
        "Đỗ Phương Linh, Trần Gia Bảo",
        "Mỗi sáng, hộp thư trước nhà lại có một lá thư viết bởi chính cô "
        "của ngày mai. Nhưng lá thư cuối cùng chỉ có một dòng: đừng mở cửa.",
        8.5,
        72100,
        0,
    ),
    (
        "Vương Quốc Dưới Biển",
        2024,
        94,
        "Hoạt hình",
        "Võ Ngọc Diệp",
        "Giọng đọc: Phạm Khánh Ngân, Vũ Tiến Đạt",
        "Công chúa cá nhỏ và cậu bé thợ lặn cùng nhau thắp lại ngọn hải đăng "
        "dưới đáy biển trước mùa bão lớn nhất trong một trăm năm.",
        8.3,
        53600,
        0,
    ),
    (
        "Bóng Ma Trong Máy Chủ",
        2025,
        112,
        "Kinh dị",
        "Đặng Thu Trang",
        "Lý Hoàng Phúc, Chu Mỹ Linh",
        "Kỹ sư trực đêm phát hiện một tài khoản không tồn tại vẫn đăng nhập "
        "vào hệ thống lúc 3 giờ sáng, và mỗi lần như vậy một camera lại tắt.",
        8.0,
        60800,
        0,
    ),
]


def build_seed_movies() -> list[dict[str, Any]]:
    movies: list[dict[str, Any]] = []
    for index, row in enumerate(_MOVIE_ROWS, start=1):
        (
            title,
            year,
            duration,
            genre,
            director,
            cast,
            description,
            rating,
            views,
            is_featured,
        ) = row
        movies.append(
            {
                "id": index,
                "title": title,
                "slug": slugify(title),
                "year": year,
                "duration_minutes": duration,
                "genre": genre,
                "director": director,
                "cast": cast,
                "description": description,
                "poster_path": f"posters/movie-{index:02d}.svg",
                "rating": rating,
                "views": views,
                "is_featured": is_featured,
                "created_at": "2026-01-01T09:00:00",
            }
        )
    return movies


def seed_database(repo: ExcelRepository, force: bool = False) -> bool:
    """Populate the workbook with demo data.

    Returns True when seeding happened. Without ``force``, seeding only runs
    when the ``Users`` sheet is empty, so restarting the app never overwrites
    accounts that were registered later.
    """
    repo.ensure_exists()
    if not force and repo.read_table("Users"):
        return False

    if force:
        for sheet_name in ("WatchHistory", "Watchlist", "Reviews", "Movies", "Users"):
            repo.clear_table(sheet_name)

    now = datetime.now().isoformat(timespec="seconds")
    admin = repo.append_row(
        "Users",
        {
            "full_name": DEMO_ADMIN["full_name"],
            "email": DEMO_ADMIN["email"],
            "password_hash": hash_password(DEMO_ADMIN["password"]),
            "role": DEMO_ADMIN["role"],
            "is_active": 1,
            "created_at": now,
            "last_login_at": "",
            "reset_token": "",
            "reset_expires_at": "",
        },
    )
    demo = repo.append_row(
        "Users",
        {
            "full_name": DEMO_USER["full_name"],
            "email": DEMO_USER["email"],
            "password_hash": hash_password(DEMO_USER["password"]),
            "role": DEMO_USER["role"],
            "is_active": 1,
            "created_at": now,
            "last_login_at": "",
            "reset_token": "",
            "reset_expires_at": "",
        },
    )
    repo.append_row(
        "Users",
        {
            "full_name": DEMO_LOCKED["full_name"],
            "email": DEMO_LOCKED["email"],
            "password_hash": hash_password(DEMO_LOCKED["password"]),
            "role": DEMO_LOCKED["role"],
            "is_active": 0,
            "created_at": now,
            "last_login_at": "",
            "reset_token": "",
            "reset_expires_at": "",
        },
    )
    repo.append_row(
        "Users",
        {
            "full_name": DEMO_CHANGEPW["full_name"],
            "email": DEMO_CHANGEPW["email"],
            "password_hash": hash_password(DEMO_CHANGEPW["password"]),
            "role": DEMO_CHANGEPW["role"],
            "is_active": 1,
            "created_at": now,
            "last_login_at": "",
            "reset_token": "",
            "reset_expires_at": "",
        },
    )

    for movie in build_seed_movies():
        repo.append_row("Movies", movie)

    sample_reviews = [
        (3, demo["id"], 5, "Ý tưởng lạ, đoạn cuối rất cuốn. Rất đáng xem cuối tuần."),
        (1, demo["id"], 4, "Nhịp phim nhanh, cảnh thành phố về đêm quay rất đẹp."),
        (6, admin["id"], 5, "Hoạt hình ấm áp, trẻ em và người lớn đều xem được."),
        (2, admin["id"], 4, "Nhẹ nhàng, diễn xuất tự nhiên, nhạc phim hay."),
    ]
    for movie_id, user_id, rating, comment in sample_reviews:
        repo.append_row(
            "Reviews",
            {
                "movie_id": movie_id,
                "user_id": user_id,
                "rating": rating,
                "comment": comment,
                "created_at": now,
            },
        )

    for movie_id in (3, 6):
        repo.append_row(
            "Watchlist",
            {"user_id": demo["id"], "movie_id": movie_id, "added_at": now},
        )
    return True

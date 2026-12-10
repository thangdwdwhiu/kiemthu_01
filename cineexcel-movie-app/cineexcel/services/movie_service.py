"""Movie catalogue business logic: search, filter, sort, validate, CRUD."""

from __future__ import annotations

import re
import unicodedata
from datetime import datetime
from typing import Any

from cineexcel.database import ExcelRepository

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


def slugify(text: str) -> str:
    """Turn a Vietnamese title into a URL-friendly slug.

    Example: ``"Đêm Không Ngủ"`` -> ``"dem-khong-ngu"``.
    """
    normalized = unicodedata.normalize("NFKD", text or "")
    without_accents = "".join(
        char for char in normalized if not unicodedata.combining(char)
    )
    without_accents = without_accents.replace("đ", "d").replace("Đ", "D")
    slug = re.sub(r"[^a-zA-Z0-9]+", "-", without_accents).strip("-").lower()
    return slug or "phim"


def _searchable_text(movie: dict[str, Any]) -> str:
    parts = [
        str(movie.get("title") or ""),
        str(movie.get("genre") or ""),
        str(movie.get("director") or ""),
        str(movie.get("cast") or ""),
    ]
    return " ".join(parts).lower()


def filter_movies(
    movies: list[dict[str, Any]],
    query: str = "",
    genre: str = "",
    sort: str = "popular",
) -> list[dict[str, Any]]:
    """Filter by keyword/genre and sort. Unknown sort keys fall back safely."""
    result = list(movies)
    clean_query = (query or "").strip().lower()
    clean_genre = (genre or "").strip()

    if clean_query:
        result = [movie for movie in result if clean_query in _searchable_text(movie)]
    if clean_genre:
        result = [movie for movie in result if movie.get("genre") == clean_genre]

    if sort == "rating":
        result.sort(key=lambda m: (float(m.get("rating") or 0), int(m.get("views") or 0)), reverse=True)
    elif sort == "newest":
        result.sort(key=lambda m: (int(m.get("year") or 0), int(m.get("id") or 0)), reverse=True)
    elif sort == "title":
        result.sort(key=lambda m: str(m.get("title") or "").lower())
    else:  # "popular" and any unknown value
        result.sort(key=lambda m: (int(m.get("views") or 0), float(m.get("rating") or 0)), reverse=True)
    return result


def paginate(
    items: list[dict[str, Any]], page: int, per_page: int = 9
) -> tuple[list[dict[str, Any]], int, int]:
    """Return ``(page_items, current_page, total_pages)`` with safe bounds."""
    if per_page < 1:
        per_page = 9
    total_pages = max(1, (len(items) + per_page - 1) // per_page)
    current_page = min(max(1, page), total_pages)
    start = (current_page - 1) * per_page
    return items[start : start + per_page], current_page, total_pages


def get_featured_movies(movies: list[dict[str, Any]], limit: int = 5) -> list[dict[str, Any]]:
    featured = [movie for movie in movies if int(movie.get("is_featured") or 0) == 1]
    featured.sort(key=lambda m: int(m.get("views") or 0), reverse=True)
    if featured:
        return featured[:limit]
    return filter_movies(movies, sort="popular")[:limit]


def get_related_movies(
    movie: dict[str, Any], movies: list[dict[str, Any]], limit: int = 4
) -> list[dict[str, Any]]:
    """Same-genre movies first (best rated first), then other top-rated ones."""
    others = [item for item in movies if item.get("id") != movie.get("id")]
    same_genre = [item for item in others if item.get("genre") == movie.get("genre")]
    different_genre = [item for item in others if item.get("genre") != movie.get("genre")]
    same_genre.sort(key=lambda m: float(m.get("rating") or 0), reverse=True)
    different_genre.sort(key=lambda m: float(m.get("rating") or 0), reverse=True)
    return (same_genre + different_genre)[:limit]


def calculate_average_rating(
    reviews: list[dict[str, Any]], movie_id: int, fallback_rating: float
) -> float:
    """Average rating on a 0-10 scale.

    User reviews use 1-5 stars, so their average is doubled to match the
    catalogue rating scale. With no reviews, the catalogue rating is used.
    """
    ratings = [
        float(review["rating"])
        for review in reviews
        if review.get("movie_id") == movie_id and review.get("rating") is not None
    ]
    if not ratings:
        return round(float(fallback_rating or 0), 1)
    return round((sum(ratings) / len(ratings)) * 2, 1)


def genre_counts(movies: list[dict[str, Any]]) -> list[dict[str, Any]]:
    counts: dict[str, int] = {}
    for movie in movies:
        genre = str(movie.get("genre") or "Khác")
        counts[genre] = counts.get(genre, 0) + 1
    return [
        {"genre": genre, "count": counts[genre]}
        for genre in sorted(counts, key=lambda name: (-counts[name], name))
    ]


def _parse_int(value: Any, default: int = 0) -> int:
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        return default


def _parse_float(value: Any, default: float = 0.0) -> float:
    try:
        return float(str(value).strip().replace(",", "."))
    except (TypeError, ValueError):
        return default


def validate_movie_input(data: dict[str, Any]) -> tuple[dict[str, Any], list[str]]:
    """Clean and validate admin movie-form input.

    Returns ``(cleaned_data, errors)``. ``cleaned_data`` is safe to store in
    Excel when ``errors`` is empty.
    """
    errors: list[str] = []
    title = str(data.get("title") or "").strip()
    genre = str(data.get("genre") or "").strip()
    year = _parse_int(data.get("year"), default=0)
    duration = _parse_int(data.get("duration_minutes"), default=0)
    rating = _parse_float(data.get("rating"), default=-1)
    views = _parse_int(data.get("views"), default=0)

    if len(title) < 2:
        errors.append("Tên phim phải có ít nhất 2 ký tự.")
    if genre not in GENRES:
        errors.append("Thể loại phim chưa hợp lệ.")
    if year < 1900 or year > 2100:
        errors.append("Năm phát hành phải nằm trong khoảng 1900–2100.")
    if duration < 1 or duration > 600:
        errors.append("Thời lượng phải nằm trong khoảng 1–600 phút.")
    if rating < 0 or rating > 10:
        errors.append("Điểm đánh giá phải nằm trong khoảng 0–10.")
    if views < 0:
        errors.append("Lượt xem không được âm.")

    cleaned = {
        "title": title,
        "slug": slugify(title),
        "year": year,
        "duration_minutes": duration,
        "genre": genre,
        "director": str(data.get("director") or "").strip(),
        "cast": str(data.get("cast") or "").strip(),
        "description": str(data.get("description") or "").strip(),
        "poster_path": str(data.get("poster_path") or "").strip()
        or "posters/default.svg",
        "rating": round(rating, 1) if rating >= 0 else 0,
        "views": views,
        "is_featured": 1 if str(data.get("is_featured") or "") in {"1", "on", "true"} else 0,
    }
    return cleaned, errors


def create_movie(
    repo: ExcelRepository, data: dict[str, Any]
) -> tuple[dict[str, Any] | None, list[str]]:
    cleaned, errors = validate_movie_input(data)
    if errors:
        return None, errors
    cleaned["created_at"] = datetime.now().isoformat(timespec="seconds")
    return repo.append_row("Movies", cleaned), []


def update_movie(
    repo: ExcelRepository, movie_id: int, data: dict[str, Any]
) -> tuple[bool, list[str]]:
    if repo.get_by_id("Movies", movie_id) is None:
        return False, ["Không tìm thấy phim cần sửa."]
    cleaned, errors = validate_movie_input(data)
    if errors:
        return False, errors
    return repo.update_row("Movies", movie_id, cleaned), []


def delete_movie(repo: ExcelRepository, movie_id: int) -> bool:
    """Delete a movie and its reviews/watchlist/history rows (cascade)."""
    if repo.get_by_id("Movies", movie_id) is None:
        return False
    repo.delete_where("Reviews", "movie_id", movie_id)
    repo.delete_where("Watchlist", "movie_id", movie_id)
    repo.delete_where("WatchHistory", "movie_id", movie_id)
    return repo.delete_row("Movies", movie_id)

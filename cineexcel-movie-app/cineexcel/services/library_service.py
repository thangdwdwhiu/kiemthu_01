"""Per-user library logic: reviews, watchlist and watch history."""

from __future__ import annotations

from datetime import datetime
from typing import Any

from cineexcel.database import ExcelRepository

MAX_COMMENT_LENGTH = 500


def validate_review(rating: Any, comment: str) -> tuple[int, str, list[str]]:
    """Validate a review. Returns ``(clean_rating, clean_comment, errors)``."""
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


def add_or_update_review(
    repo: ExcelRepository,
    user_id: int,
    movie_id: int,
    rating: Any,
    comment: str,
) -> tuple[dict[str, Any] | None, list[str], bool]:
    """Create a review, or update the user's existing review for this movie.

    Returns ``(review, errors, created)`` where ``created`` is False when an
    existing review was updated instead of inserting a duplicate.
    """
    if repo.get_by_id("Movies", movie_id) is None:
        return None, ["Không tìm thấy phim cần đánh giá."], False

    clean_rating, clean_comment, errors = validate_review(rating, comment)
    if errors:
        return None, errors, False

    now = datetime.now().isoformat(timespec="seconds")
    for review in repo.read_table("Reviews"):
        if review.get("user_id") == user_id and review.get("movie_id") == movie_id:
            repo.update_row(
                "Reviews",
                int(review["id"]),
                {"rating": clean_rating, "comment": clean_comment, "created_at": now},
            )
            updated = dict(review)
            updated.update(
                {"rating": clean_rating, "comment": clean_comment, "created_at": now}
            )
            return updated, [], False

    review = repo.append_row(
        "Reviews",
        {
            "movie_id": movie_id,
            "user_id": user_id,
            "rating": clean_rating,
            "comment": clean_comment,
            "created_at": now,
        },
    )
    return review, [], True


def is_in_watchlist(repo: ExcelRepository, user_id: int, movie_id: int) -> bool:
    return any(
        row.get("user_id") == user_id and row.get("movie_id") == movie_id
        for row in repo.read_table("Watchlist")
    )


def toggle_watchlist(
    repo: ExcelRepository, user_id: int, movie_id: int
) -> tuple[bool, str]:
    """Add the movie to the watchlist, or remove it if already present.

    Returns ``(is_now_in_watchlist, message)``.
    """
    for row in repo.read_table("Watchlist"):
        if row.get("user_id") == user_id and row.get("movie_id") == movie_id:
            repo.delete_row("Watchlist", int(row["id"]))
            return False, "Đã xóa phim khỏi danh sách xem sau."

    repo.append_row(
        "Watchlist",
        {
            "user_id": user_id,
            "movie_id": movie_id,
            "added_at": datetime.now().isoformat(timespec="seconds"),
        },
    )
    return True, "Đã thêm phim vào danh sách xem sau."


def record_watch(
    repo: ExcelRepository,
    user_id: int,
    movie_id: int,
    progress_seconds: int = 0,
) -> dict[str, Any] | None:
    """Record a watch event and increment the movie's view counter."""
    movie = repo.get_by_id("Movies", movie_id)
    if movie is None:
        return None

    history = repo.append_row(
        "WatchHistory",
        {
            "user_id": user_id,
            "movie_id": movie_id,
            "watched_at": datetime.now().isoformat(timespec="seconds"),
            "progress_seconds": max(0, int(progress_seconds or 0)),
        },
    )
    repo.update_row(
        "Movies", movie_id, {"views": int(movie.get("views") or 0) + 1}
    )
    return history


def get_user_library(
    repo: ExcelRepository, user_id: int
) -> dict[str, list[dict[str, Any]]]:
    """Return the user's watchlist movies, recent history and reviews."""
    movies_by_id = {movie["id"]: movie for movie in repo.read_table("Movies")}

    watchlist_movies = []
    for row in repo.read_table("Watchlist"):
        if row.get("user_id") == user_id and row.get("movie_id") in movies_by_id:
            item = dict(movies_by_id[row["movie_id"]])
            item["added_at"] = row.get("added_at")
            watchlist_movies.append(item)

    history_items = []
    history_rows = [
        row for row in repo.read_table("WatchHistory") if row.get("user_id") == user_id
    ]
    history_rows.sort(key=lambda row: str(row.get("watched_at") or ""), reverse=True)
    seen_movie_ids: set[int] = set()
    for row in history_rows:
        movie_id = row.get("movie_id")
        if movie_id in movies_by_id and movie_id not in seen_movie_ids:
            item = dict(movies_by_id[movie_id])
            item["watched_at"] = row.get("watched_at")
            history_items.append(item)
            seen_movie_ids.add(movie_id)

    reviews = [
        review for review in repo.read_table("Reviews") if review.get("user_id") == user_id
    ]
    for review in reviews:
        movie = movies_by_id.get(review.get("movie_id"))
        review["movie_title"] = movie.get("title") if movie else "(phim đã xóa)"

    return {
        "watchlist": watchlist_movies,
        "history": history_items[:12],
        "reviews": reviews,
    }

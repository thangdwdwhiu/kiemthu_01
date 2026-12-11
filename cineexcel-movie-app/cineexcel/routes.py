"""HTTP routes.

Routes are deliberately thin: parse the request, call a business service in
``cineexcel/services/``, then render a template or redirect with a flash
message. Validation and rules do not live here.
"""

from __future__ import annotations

import secrets
from functools import wraps
from pathlib import Path
from typing import Any, Callable

from flask import (
    Blueprint,
    abort,
    current_app,
    flash,
    g,
    jsonify,
    redirect,
    render_template,
    request,
    session,
    url_for,
)

from cineexcel import get_repo
from cineexcel.services import auth_service, library_service, movie_service

main_blueprint = Blueprint("main", __name__)


# ----------------------------------------------------------------------
# Small HTTP helpers
# ----------------------------------------------------------------------
def check_csrf() -> None:
    """Reject POST requests whose CSRF token does not match the session."""
    expected = session.get("csrf_token", "")
    supplied = request.form.get("csrf_token", "")
    if not expected or not secrets.compare_digest(expected, supplied):
        abort(400, description="Phiên làm việc đã hết hạn. Hãy tải lại trang và thử lại.")


def login_required(view: Callable[..., Any]) -> Callable[..., Any]:
    @wraps(view)
    def wrapped(*args: Any, **kwargs: Any) -> Any:
        if getattr(g, "current_user", None) is None:
            flash("Hãy đăng nhập để tiếp tục.", "warning")
            return redirect(url_for("main.login", next=request.path))
        return view(*args, **kwargs)

    return wrapped


def admin_required(view: Callable[..., Any]) -> Callable[..., Any]:
    @wraps(view)
    def wrapped(*args: Any, **kwargs: Any) -> Any:
        if getattr(g, "current_user", None) is None:
            flash("Hãy đăng nhập bằng tài khoản quản trị viên.", "warning")
            return redirect(url_for("main.login", next=request.path))
        if not auth_service.is_admin(g.current_user):
            abort(403)
        return view(*args, **kwargs)

    return wrapped


def _safe_next_url(raw_next: str | None) -> str:
    """Only allow local redirect targets after login (no open redirects)."""
    if raw_next and raw_next.startswith("/") and not raw_next.startswith("//"):
        return raw_next
    return url_for("main.index")


# ----------------------------------------------------------------------
# Public pages
# ----------------------------------------------------------------------
@main_blueprint.route("/")
def index() -> str:
    repo = get_repo()
    movies = repo.read_table("Movies")
    featured = movie_service.get_featured_movies(movies, limit=5)
    trending = movie_service.filter_movies(movies, sort="popular")[:8]
    newest = movie_service.filter_movies(movies, sort="newest")[:8]
    top_rated = movie_service.filter_movies(movies, sort="rating")[:8]
    return render_template(
        "index.html",
        hero_movie=featured[0] if featured else None,
        featured=featured,
        trending=trending,
        newest=newest,
        top_rated=top_rated,
        genre_counts=movie_service.genre_counts(movies),
        total_movies=len(movies),
    )


@main_blueprint.route("/movies")
def movie_list() -> str:
    repo = get_repo()
    query = request.args.get("q", "").strip()
    genre = request.args.get("genre", "").strip()
    sort = request.args.get("sort", "popular").strip()
    if sort not in movie_service.SORT_OPTIONS:
        sort = "popular"
    try:
        page = int(request.args.get("page", "1"))
    except ValueError:
        page = 1

    filtered = movie_service.filter_movies(
        repo.read_table("Movies"), query=query, genre=genre, sort=sort
    )
    page_items, current_page, total_pages = movie_service.paginate(
        filtered, page=page, per_page=9
    )
    return render_template(
        "movies.html",
        movies=page_items,
        total=len(filtered),
        query=query,
        genre=genre,
        sort=sort,
        genres=movie_service.GENRES,
        sort_options=movie_service.SORT_OPTIONS,
        page=current_page,
        total_pages=total_pages,
    )


@main_blueprint.route("/movies/<int:movie_id>")
def movie_detail(movie_id: int) -> str:
    repo = get_repo()
    movie = repo.get_by_id("Movies", movie_id)
    if movie is None:
        abort(404)

    movies = repo.read_table("Movies")
    reviews = [
        review for review in repo.read_table("Reviews") if review.get("movie_id") == movie_id
    ]
    users_by_id = {user["id"]: user for user in repo.read_table("Users")}
    for review in reviews:
        author = users_by_id.get(review.get("user_id"))
        review["author_name"] = author.get("full_name") if author else "Người dùng ẩn danh"
    reviews.sort(key=lambda review: str(review.get("created_at") or ""), reverse=True)

    in_watchlist = False
    if getattr(g, "current_user", None) is not None:
        in_watchlist = library_service.is_in_watchlist(
            repo, int(g.current_user["id"]), movie_id
        )

    return render_template(
        "movie_detail.html",
        movie=movie,
        reviews=reviews,
        average_rating=movie_service.calculate_average_rating(
            reviews, movie_id, float(movie.get("rating") or 0)
        ),
        related=movie_service.get_related_movies(movie, movies, limit=4),
        in_watchlist=in_watchlist,
    )


@main_blueprint.route("/health")
def health() -> Any:
    """Small JSON health check, handy for smoke tests and deployment checks."""
    database_path = Path(current_app.config["DATABASE_PATH"])
    return jsonify({"status": "ok", "database": database_path.name})


# ----------------------------------------------------------------------
# Authentication
# ----------------------------------------------------------------------
@main_blueprint.route("/register", methods=["GET", "POST"])
def register() -> Any:
    if getattr(g, "current_user", None) is not None:
        return redirect(url_for("main.index"))

    errors: list[str] = []
    form_values = {"full_name": "", "email": ""}
    if request.method == "POST":
        check_csrf()
        form_values = {
            "full_name": request.form.get("full_name", "").strip(),
            "email": request.form.get("email", "").strip(),
        }
        user, errors = auth_service.register_user(
            get_repo(),
            full_name=form_values["full_name"],
            email=form_values["email"],
            password=request.form.get("password", ""),
            confirm_password=request.form.get("confirm_password", ""),
        )
        if user is not None:
            session.clear()
            session["user_id"] = int(user["id"])
            flash(f"Đăng ký thành công. Chào mừng {user['full_name']} đến với CineExcel!", "success")
            return redirect(url_for("main.index"))

    return render_template("register.html", errors=errors, form=form_values)


@main_blueprint.route("/login", methods=["GET", "POST"])
def login() -> Any:
    if getattr(g, "current_user", None) is not None:
        return redirect(url_for("main.index"))

    error: str | None = None
    email = ""
    if request.method == "POST":
        check_csrf()
        email = request.form.get("email", "").strip()
        user, error = auth_service.authenticate_user(
            get_repo(), email=email, password=request.form.get("password", "")
        )
        if user is not None:
            session.clear()
            session["user_id"] = int(user["id"])
            flash(f"Xin chào {user['full_name']}!", "success")
            return redirect(_safe_next_url(request.args.get("next")))

    return render_template("login.html", error=error, email=email)


@main_blueprint.route("/logout", methods=["POST"])
def logout() -> Any:
    check_csrf()
    session.clear()
    flash("Bạn đã đăng xuất. Hẹn gặp lại!", "info")
    return redirect(url_for("main.index"))


@main_blueprint.route("/forgot-password", methods=["GET", "POST"])
def forgot_password() -> Any:
    """Bước 1 của quên mật khẩu: nhận email, tạo token đặt lại."""
    if getattr(g, "current_user", None) is not None:
        return redirect(url_for("main.index"))

    errors: list[str] = []
    email = ""
    sent = False
    reset_link: str | None = None

    if request.method == "POST":
        check_csrf()
        email = request.form.get("email", "").strip()
        user, token, errors = auth_service.request_password_reset(get_repo(), email)
        if not errors:
            sent = True
            if token and current_app.config.get("SHOW_RESET_LINK", True):
                reset_link = url_for("main.reset_password", token=token)

    return render_template(
        "forgot_password.html",
        errors=errors,
        email=email,
        sent=sent,
        reset_link=reset_link,
    )


@main_blueprint.route("/reset-password/<token>", methods=["GET", "POST"])
def reset_password(token: str) -> Any:
    """Bước 2: đổi mật khẩu bằng token một lần."""
    if getattr(g, "current_user", None) is not None:
        return redirect(url_for("main.index"))

    repo = get_repo()
    user = auth_service.find_user_by_reset_token(repo, token)
    valid = auth_service.is_reset_token_valid(user, token)
    errors: list[str] = []
    if not valid:
        errors.append("Liên kết đặt lại mật khẩu không hợp lệ hoặc đã hết hạn.")

    if request.method == "POST":
        check_csrf()
        ok, errors = auth_service.reset_password(
            repo,
            token,
            request.form.get("password", ""),
            request.form.get("confirm_password", ""),
        )
        if ok:
            flash(
                "Đặt lại mật khẩu thành công. Hãy đăng nhập bằng mật khẩu mới.",
                "success",
            )
            return redirect(url_for("main.login"))

    return render_template(
        "reset_password.html", token=token, errors=errors, valid=valid
    )


# ----------------------------------------------------------------------
# Logged-in user actions
# ----------------------------------------------------------------------
@main_blueprint.route("/profile/password", methods=["POST"])
@login_required
def change_password() -> Any:
    """Đổi mật khẩu khi đang đăng nhập."""
    check_csrf()
    ok, errors = auth_service.change_password(
        get_repo(),
        int(g.current_user["id"]),
        request.form.get("current_password", ""),
        request.form.get("new_password", ""),
        request.form.get("confirm_password", ""),
    )
    if ok:
        flash("Đã đổi mật khẩu thành công.", "success")
    else:
        for error in errors:
            flash(error, "danger")
    return redirect(url_for("main.profile"))
@main_blueprint.route("/profile")
@login_required
def profile() -> str:
    library = library_service.get_user_library(get_repo(), int(g.current_user["id"]))
    return render_template("profile.html", library=library)


@main_blueprint.route("/movies/<int:movie_id>/watch", methods=["POST"])
@login_required
def start_watching(movie_id: int) -> Any:
    check_csrf()
    history = library_service.record_watch(
        get_repo(), int(g.current_user["id"]), movie_id
    )
    if history is None:
        abort(404)
    return redirect(url_for("main.watch", movie_id=movie_id))


@main_blueprint.route("/watch/<int:movie_id>")
@login_required
def watch(movie_id: int) -> str:
    repo = get_repo()
    movie = repo.get_by_id("Movies", movie_id)
    if movie is None:
        abort(404)
    related = movie_service.get_related_movies(movie, repo.read_table("Movies"), limit=4)
    return render_template("watch.html", movie=movie, related=related)


@main_blueprint.route("/movies/<int:movie_id>/watchlist", methods=["POST"])
@login_required
def toggle_watchlist(movie_id: int) -> Any:
    check_csrf()
    repo = get_repo()
    if repo.get_by_id("Movies", movie_id) is None:
        abort(404)
    _, message = library_service.toggle_watchlist(
        repo, int(g.current_user["id"]), movie_id
    )
    flash(message, "success")
    return redirect(url_for("main.movie_detail", movie_id=movie_id))


@main_blueprint.route("/movies/<int:movie_id>/reviews", methods=["POST"])
@login_required
def create_review(movie_id: int) -> Any:
    check_csrf()
    _, errors, created = library_service.add_or_update_review(
        get_repo(),
        user_id=int(g.current_user["id"]),
        movie_id=movie_id,
        rating=request.form.get("rating", ""),
        comment=request.form.get("comment", ""),
    )
    if errors:
        for error in errors:
            flash(error, "danger")
    elif created:
        flash("Cảm ơn bạn đã đánh giá phim!", "success")
    else:
        flash("Đã cập nhật đánh giá của bạn.", "success")
    return redirect(url_for("main.movie_detail", movie_id=movie_id))


# ----------------------------------------------------------------------
# Admin
# ----------------------------------------------------------------------
@main_blueprint.route("/admin")
@admin_required
def admin_dashboard() -> str:
    repo = get_repo()
    movies = movie_service.filter_movies(repo.read_table("Movies"), sort="title")
    users = repo.read_table("Users")
    # Never send password hashes to a template.
    safe_users = [
        {key: value for key, value in user.items() if key != "password_hash"}
        for user in users
    ]
    stats = {
        "movies": len(movies),
        "users": len(users),
        "reviews": len(repo.read_table("Reviews")),
        "watch_events": len(repo.read_table("WatchHistory")),
    }
    return render_template(
        "admin.html", movies=movies, users=safe_users, stats=stats
    )


@main_blueprint.route("/admin/movies/new", methods=["GET", "POST"])
@admin_required
def admin_movie_new() -> Any:
    errors: list[str] = []
    form: dict[str, Any] = {}
    if request.method == "POST":
        check_csrf()
        form = dict(request.form)
        movie, errors = movie_service.create_movie(get_repo(), form)
        if movie is not None:
            flash(f"Đã thêm phim “{movie['title']}”.", "success")
            return redirect(url_for("main.admin_dashboard"))
    return render_template(
        "admin_movie_form.html",
        errors=errors,
        form=form,
        genres=movie_service.GENRES,
        page_title="Thêm phim mới",
        submit_label="Thêm phim",
    )


@main_blueprint.route("/admin/movies/<int:movie_id>/edit", methods=["GET", "POST"])
@admin_required
def admin_movie_edit(movie_id: int) -> Any:
    repo = get_repo()
    movie = repo.get_by_id("Movies", movie_id)
    if movie is None:
        abort(404)

    errors: list[str] = []
    form: dict[str, Any] = dict(movie)
    if request.method == "POST":
        check_csrf()
        form = dict(request.form)
        updated, errors = movie_service.update_movie(repo, movie_id, form)
        if updated:
            flash("Đã cập nhật thông tin phim.", "success")
            return redirect(url_for("main.admin_dashboard"))
    return render_template(
        "admin_movie_form.html",
        errors=errors,
        form=form,
        genres=movie_service.GENRES,
        page_title=f"Sửa phim: {movie['title']}",
        submit_label="Lưu thay đổi",
    )


@main_blueprint.route("/admin/movies/<int:movie_id>/delete", methods=["POST"])
@admin_required
def admin_movie_delete(movie_id: int) -> Any:
    check_csrf()
    if movie_service.delete_movie(get_repo(), movie_id):
        flash("Đã xóa phim khỏi hệ thống.", "success")
    else:
        flash("Không tìm thấy phim cần xóa.", "danger")
    return redirect(url_for("main.admin_dashboard"))

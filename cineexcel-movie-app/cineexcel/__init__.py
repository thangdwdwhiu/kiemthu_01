"""Flask application factory for CineExcel."""

from __future__ import annotations

import secrets
from pathlib import Path
from typing import Any

from flask import Flask, g, render_template, session

from cineexcel.config import Config
from cineexcel.database import ExcelRepository
from cineexcel.seed_data import seed_database


def create_app(test_config: dict[str, Any] | None = None) -> Flask:
    """Create and configure the Flask application.

    ``test_config`` lets tests point the app at a temporary Excel file, e.g.
    ``create_app({"DATABASE_PATH": tmp_path / "test.xlsx", "TESTING": True})``.
    """
    app = Flask(__name__)
    app.config.from_object(Config)
    if test_config:
        app.config.update(test_config)

    database_path = Path(app.config["DATABASE_PATH"])
    repo = ExcelRepository(database_path)
    repo.ensure_exists()
    # Seed demo accounts/movies only on first run (empty Users sheet).
    seed_database(repo)
    app.extensions["excel_repo"] = repo

    from cineexcel.routes import main_blueprint

    app.register_blueprint(main_blueprint)

    @app.before_request
    def load_current_user() -> None:
        """Expose the logged-in user (if any) as ``g.current_user``."""
        g.current_user = None
        user_id = session.get("user_id")
        if user_id is not None:
            user = repo.get_by_id("Users", int(user_id))
            if user is not None and int(user.get("is_active") or 0) == 1:
                g.current_user = user
            else:
                session.pop("user_id", None)

    @app.context_processor
    def inject_globals() -> dict[str, Any]:
        if "csrf_token" not in session:
            session["csrf_token"] = secrets.token_urlsafe(32)
        return {
            "current_user": getattr(g, "current_user", None),
            "csrf_token": session["csrf_token"],
        }

    @app.errorhandler(404)
    def page_not_found(error: Any) -> tuple[str, int]:
        return render_template("404.html"), 404

    @app.errorhandler(403)
    def forbidden(error: Any) -> tuple[str, int]:
        return render_template("403.html"), 403

    return app


def get_repo() -> ExcelRepository:
    """Return the Excel repository bound to the current Flask app."""
    from flask import current_app

    return current_app.extensions["excel_repo"]

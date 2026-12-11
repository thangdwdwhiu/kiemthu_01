"""Unit tests for the business services and Excel repository.

Run with the standard library only (no extra test dependency):
    python -m unittest discover -s tests -v
"""

from __future__ import annotations

import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from cineexcel.database import ExcelRepository
from cineexcel.seed_data import seed_database
from cineexcel.services import auth_service, library_service, movie_service


class AuthServiceTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.repo = ExcelRepository(Path(self.tmp.name) / "test.xlsx")
        self.repo.ensure_exists()

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_register_then_login(self) -> None:
        user, errors = auth_service.register_user(
            self.repo, "Nguyễn Văn A", "A@Example.com", "MatKhau123", "MatKhau123"
        )
        self.assertEqual(errors, [])
        self.assertIsNotNone(user)
        self.assertEqual(user["email"], "a@example.com")
        self.assertNotIn("MatKhau123", user["password_hash"])

        logged_in, error = auth_service.authenticate_user(
            self.repo, "a@example.com", "MatKhau123"
        )
        self.assertIsNone(error)
        self.assertEqual(logged_in["id"], user["id"])
        self.assertTrue(logged_in["last_login_at"])

    def test_wrong_password_and_unknown_email_share_message(self) -> None:
        auth_service.register_user(
            self.repo, "Nguyễn Văn A", "a@example.com", "MatKhau123", "MatKhau123"
        )
        _, wrong_error = auth_service.authenticate_user(
            self.repo, "a@example.com", "SaiMatKhau"
        )
        _, unknown_error = auth_service.authenticate_user(
            self.repo, "khong-ton-tai@example.com", "MatKhau123"
        )
        self.assertEqual(wrong_error, "Email hoặc mật khẩu không đúng.")
        self.assertEqual(wrong_error, unknown_error)

    def test_registration_validation_branches(self) -> None:
        errors = auth_service.validate_registration(
            "A", "email-sai", "123", "456", set()
        )
        self.assertGreaterEqual(len(errors), 3)
        duplicate = auth_service.validate_registration(
            "Nguyễn Văn A",
            "a@example.com",
            "MatKhau123",
            "MatKhau123",
            {"a@example.com"},
        )
        self.assertTrue(any("đã được đăng ký" in error for error in duplicate))


class MovieServiceTest(unittest.TestCase):
    def setUp(self) -> None:
        self.movies = [
            {"id": 1, "title": "Đêm Không Ngủ", "genre": "Hành động", "director": "A", "cast": "B", "year": 2024, "rating": 8.0, "views": 100},
            {"id": 2, "title": "Mùa Hạ", "genre": "Tình cảm", "director": "C", "cast": "D", "year": 2026, "rating": 9.0, "views": 50},
            {"id": 3, "title": "Sao Hỏa", "genre": "Khoa học viễn tưởng", "director": "E", "cast": "F", "year": 2025, "rating": 8.5, "views": 200},
        ]

    def test_slugify_vietnamese(self) -> None:
        self.assertEqual(movie_service.slugify("Đêm Không Ngủ"), "dem-khong-ngu")
        self.assertEqual(movie_service.slugify("  !!!  "), "phim")

    def test_filter_search_genre_and_sort(self) -> None:
        self.assertEqual(
            [m["id"] for m in movie_service.filter_movies(self.movies, query="mùa")], [2]
        )
        self.assertEqual(
            [m["id"] for m in movie_service.filter_movies(self.movies, genre="Hành động")], [1]
        )
        self.assertEqual(
            [m["id"] for m in movie_service.filter_movies(self.movies, sort="rating")],
            [2, 3, 1],
        )
        self.assertEqual(
            [m["id"] for m in movie_service.filter_movies(self.movies, sort="khong-hop-le")],
            [3, 1, 2],
        )

    def test_paginate_bounds(self) -> None:
        items, page, total = movie_service.paginate(self.movies, page=99, per_page=2)
        self.assertEqual((page, total, len(items)), (2, 2, 1))
        items, page, total = movie_service.paginate([], page=0, per_page=9)
        self.assertEqual((items, page, total), ([], 1, 1))

    def test_average_rating_uses_ten_point_scale(self) -> None:
        reviews = [
            {"movie_id": 1, "rating": 5},
            {"movie_id": 1, "rating": 4},
            {"movie_id": 2, "rating": 1},
        ]
        self.assertEqual(movie_service.calculate_average_rating(reviews, 1, 8.0), 9.0)
        self.assertEqual(movie_service.calculate_average_rating(reviews, 99, 7.26), 7.3)

    def test_validate_movie_input(self) -> None:
        _, errors = movie_service.validate_movie_input(
            {"title": "A", "genre": "Sai", "year": 1800, "duration_minutes": 0, "rating": 11, "views": -1}
        )
        self.assertEqual(len(errors), 6)
        cleaned, errors = movie_service.validate_movie_input(
            {
                "title": "Phim Hay",
                "genre": "Hài",
                "year": "2025",
                "duration_minutes": "100",
                "rating": "8,5",
                "views": "10",
                "is_featured": "on",
            }
        )
        self.assertEqual(errors, [])
        self.assertEqual(cleaned["slug"], "phim-hay")
        self.assertEqual(cleaned["rating"], 8.5)
        self.assertEqual(cleaned["is_featured"], 1)


class LibraryAndSeedTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.repo = ExcelRepository(Path(self.tmp.name) / "test.xlsx")
        self.assertTrue(seed_database(self.repo))

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_seed_is_idempotent_without_force(self) -> None:
        self.assertFalse(seed_database(self.repo))
        self.assertEqual(len(self.repo.read_table("Movies")), 12)
        # admin + demo + tài khoản bị khóa + tài khoản test đổi mật khẩu
        self.assertEqual(len(self.repo.read_table("Users")), 4)

    def test_review_update_watchlist_and_watch_history(self) -> None:
        demo = self.repo.find_one("Users", "email", "demo@cineexcel.local")
        # Movie 4 has no seeded review from the demo user, so the first
        # call creates a review and the second one updates it.
        review, errors, created = library_service.add_or_update_review(
            self.repo, demo["id"], 4, "5", "Rất hay"
        )
        self.assertEqual((errors, created), ([], True))
        _, errors, created = library_service.add_or_update_review(
            self.repo, demo["id"], 4, "4", "Hay"
        )
        self.assertEqual((errors, created), ([], False))

        in_list, _ = library_service.toggle_watchlist(self.repo, demo["id"], 2)
        self.assertTrue(in_list)
        in_list, _ = library_service.toggle_watchlist(self.repo, demo["id"], 2)
        self.assertFalse(in_list)

        views_before = self.repo.get_by_id("Movies", 1)["views"]
        history = library_service.record_watch(self.repo, demo["id"], 1)
        self.assertIsNotNone(history)
        self.assertEqual(self.repo.get_by_id("Movies", 1)["views"], views_before + 1)

    def test_delete_movie_cascades(self) -> None:
        self.assertTrue(movie_service.delete_movie(self.repo, 3))
        self.assertIsNone(self.repo.get_by_id("Movies", 3))
        self.assertFalse(
            any(row["movie_id"] == 3 for row in self.repo.read_table("Reviews"))
        )
        self.assertFalse(movie_service.delete_movie(self.repo, 9999))


class PasswordChangeAndResetTest(unittest.TestCase):
    """Đổi mật khẩu (đã đăng nhập) và quên/đặt lại mật khẩu (chưa đăng nhập)."""

    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.repo = ExcelRepository(Path(self.tmp.name) / "test.xlsx")
        seed_database(self.repo)
        self.user = self.repo.find_one("Users", "email", "demo@cineexcel.local")

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_validate_password_change_branches(self) -> None:
        password_hash = str(self.user["password_hash"])

        self.assertEqual(
            auth_service.validate_password_change("", "x", "x", password_hash),
            ["Vui lòng nhập đầy đủ mật khẩu hiện tại, mật khẩu mới và xác nhận."],
        )

        errors = auth_service.validate_password_change(
            "SaiMatKhau", "MatKhauMoi@1", "MatKhauMoi@1", password_hash
        )
        self.assertIn("Mật khẩu hiện tại không đúng.", errors)

        errors = auth_service.validate_password_change(
            "Demo@123", "123", "123", password_hash
        )
        self.assertIn("Mật khẩu mới phải có ít nhất 8 ký tự.", errors)

        errors = auth_service.validate_password_change(
            "Demo@123", "MatKhauMoi@1", "Khac@123", password_hash
        )
        self.assertIn("Mật khẩu nhập lại chưa khớp với mật khẩu mới.", errors)

        errors = auth_service.validate_password_change(
            "Demo@123", "Demo@123", "Demo@123", password_hash
        )
        self.assertIn("Mật khẩu mới phải khác mật khẩu hiện tại.", errors)

        self.assertEqual(
            auth_service.validate_password_change(
                "Demo@123", "MatKhauMoi@1", "MatKhauMoi@1", password_hash
            ),
            [],
        )

    def test_change_password_updates_hash(self) -> None:
        ok, errors = auth_service.change_password(
            self.repo, self.user["id"], "Demo@123", "MatKhauMoi@1", "MatKhauMoi@1"
        )
        self.assertEqual((ok, errors), (True, []))

        _, new_error = auth_service.authenticate_user(
            self.repo, "demo@cineexcel.local", "MatKhauMoi@1"
        )
        self.assertIsNone(new_error)

        _, old_error = auth_service.authenticate_user(
            self.repo, "demo@cineexcel.local", "Demo@123"
        )
        self.assertIsNotNone(old_error)

        ok, errors = auth_service.change_password(self.repo, 9999, "a", "b", "b")
        self.assertFalse(ok)

    def test_reset_token_expiry_boundary(self) -> None:
        now = datetime(2026, 1, 1, 12, 0, 0)
        token, expires = auth_service.create_reset_token(now=now)
        user = {"reset_token": token, "reset_expires_at": expires}

        self.assertTrue(auth_service.is_reset_token_valid(user, token, now=now))
        self.assertFalse(auth_service.is_reset_token_valid(user, "token-sai", now=now))
        self.assertFalse(
            auth_service.is_reset_token_valid(
                user, token, now=datetime(2026, 1, 1, 12, 30, 0)
            ),
            "Đúng thời điểm hết hạn phải bị coi là không hợp lệ",
        )
        self.assertFalse(
            auth_service.is_reset_token_valid(
                {"reset_token": token, "reset_expires_at": "khong-phai-ngay"}, token, now
            )
        )
        self.assertFalse(auth_service.is_reset_token_valid(None, token, now))
        self.assertFalse(auth_service.is_reset_token_valid(user, "", now))

    def test_forgot_and_reset_flow(self) -> None:
        user, token, errors = auth_service.request_password_reset(
            self.repo, "  DEMO@CineExcel.Local "
        )
        self.assertEqual(errors, [])
        self.assertIsNotNone(user)
        self.assertIsNotNone(token)

        ok, errors = auth_service.reset_password(
            self.repo, token, "MatKhauMoi@1", "MatKhauMoi@1"
        )
        self.assertEqual((ok, errors), (True, []))
        _, error = auth_service.authenticate_user(
            self.repo, "demo@cineexcel.local", "MatKhauMoi@1"
        )
        self.assertIsNone(error)

        # Token là dùng một lần.
        ok, errors = auth_service.reset_password(
            self.repo, token, "KhacMatKhau@1", "KhacMatKhau@1"
        )
        self.assertFalse(ok)
        self.assertIn("không hợp lệ hoặc đã hết hạn", errors[0])

    def test_forgot_password_validation_and_hidden_email(self) -> None:
        _, _, errors = auth_service.request_password_reset(self.repo, "")
        self.assertEqual(errors, ["Vui lòng nhập email."])

        _, _, errors = auth_service.request_password_reset(self.repo, "abc")
        self.assertIn("chưa đúng định dạng", errors[0])

        user, token, errors = auth_service.request_password_reset(
            self.repo, "khong-ton-tai@cineexcel.local"
        )
        self.assertEqual((user, token, errors), (None, None, []))

    def test_reset_password_validates_new_password(self) -> None:
        _, token, _ = auth_service.request_password_reset(
            self.repo, "demo@cineexcel.local"
        )
        ok, errors = auth_service.reset_password(self.repo, token, "123", "123")
        self.assertFalse(ok)
        self.assertIn("ít nhất 8 ký tự", errors[0])

        ok, errors = auth_service.reset_password(
            self.repo, token, "MatKhauMoi@1", "KhacMatKhau@1"
        )
        self.assertFalse(ok)
        self.assertIn("chưa khớp", errors[0])


if __name__ == "__main__":
    unittest.main()

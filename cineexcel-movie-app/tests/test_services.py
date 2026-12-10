"""Unit tests for the business services and Excel repository.

Run with the standard library only (no extra test dependency):
    python -m unittest discover -s tests -v
"""

from __future__ import annotations

import sys
import tempfile
import unittest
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
        self.assertEqual(len(self.repo.read_table("Users")), 2)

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


if __name__ == "__main__":
    unittest.main()

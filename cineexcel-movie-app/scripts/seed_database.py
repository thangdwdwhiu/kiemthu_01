"""Create or reset ``data/database.xlsx`` with demo data.

Usage:
    python scripts/seed_database.py          # only seed when Users is empty
    python scripts/seed_database.py --force  # wipe and re-seed (demo accounts)
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from cineexcel.config import DEFAULT_DATABASE_PATH
from cineexcel.database import ExcelRepository
from cineexcel.seed_data import DEMO_ADMIN, DEMO_USER, seed_database


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--force",
        action="store_true",
        help="Xóa toàn bộ dữ liệu hiện tại và tạo lại dữ liệu demo.",
    )
    args = parser.parse_args()

    repo = ExcelRepository(DEFAULT_DATABASE_PATH)
    created = seed_database(repo, force=args.force)
    if created:
        print(f"Đã tạo dữ liệu demo tại: {DEFAULT_DATABASE_PATH}")
        print(f"  Admin: {DEMO_ADMIN['email']} / {DEMO_ADMIN['password']}")
        print(f"  Demo : {DEMO_USER['email']} / {DEMO_USER['password']}")
    else:
        print("Database đã có tài khoản, không seed lại. Dùng --force để tạo lại từ đầu.")


if __name__ == "__main__":
    main()

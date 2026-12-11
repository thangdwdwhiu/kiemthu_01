"""Excel-backed data access layer.

The whole database is one ``.xlsx`` workbook. Each sheet is one table and the
first row of every sheet is the header row. This module is the only place that
knows how rows are physically stored in Excel; the business services in
``cineexcel/services/`` work with plain dictionaries.

Design notes (useful when reading the code for white-box testing):
- Every public method reloads the workbook, so changes made by another
  request are visible immediately.
- Writes hold a lock, save to a temporary file in the same directory, then
  atomically replace the database file with ``os.replace``. A crash during
  saving therefore does not leave a half-written database behind.
- Flag columns (``is_active``, ``is_featured``) are stored as 1/0 integers so
  the workbook stays easy to inspect in Excel/LibreOffice.
- Dates are stored as ISO-8601 strings, e.g. ``2026-12-10T16:30:00``.
"""

from __future__ import annotations

import os
import threading
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook

# Sheet name -> ordered column names. This is the database schema.
SCHEMAS: dict[str, list[str]] = {
    "Users": [
        "id",
        "full_name",
        "email",
        "password_hash",
        "role",
        "is_active",
        "created_at",
        "last_login_at",
        "reset_token",
        "reset_expires_at",
    ],
    "Movies": [
        "id",
        "title",
        "slug",
        "year",
        "duration_minutes",
        "genre",
        "director",
        "cast",
        "description",
        "poster_path",
        "rating",
        "views",
        "is_featured",
        "created_at",
    ],
    "Reviews": [
        "id",
        "movie_id",
        "user_id",
        "rating",
        "comment",
        "created_at",
    ],
    "Watchlist": [
        "id",
        "user_id",
        "movie_id",
        "added_at",
    ],
    "WatchHistory": [
        "id",
        "user_id",
        "movie_id",
        "watched_at",
        "progress_seconds",
    ],
}


class ExcelRepository:
    """Read and write tables stored as sheets in one Excel workbook."""

    def __init__(self, database_path: str | Path) -> None:
        self.database_path = Path(database_path)
        self._lock = threading.RLock()

    # ------------------------------------------------------------------
    # Workbook lifecycle
    # ------------------------------------------------------------------
    def ensure_exists(self) -> None:
        """Create the workbook with empty, correctly headed sheets if needed.

        Existing sheets are kept; missing sheets/headers are repaired. This
        makes first run (and recovery from a deleted sheet) predictable.
        """
        with self._lock:
            self.database_path.parent.mkdir(parents=True, exist_ok=True)
            if not self.database_path.exists():
                workbook = Workbook()
                workbook.remove(workbook.active)
                for sheet_name, columns in SCHEMAS.items():
                    sheet = workbook.create_sheet(sheet_name)
                    sheet.append(columns)
                    self._style_header(sheet, len(columns))
                self._save_workbook(workbook)
                return

            workbook = load_workbook(self.database_path)
            changed = False
            for sheet_name, columns in SCHEMAS.items():
                if sheet_name not in workbook.sheetnames:
                    sheet = workbook.create_sheet(sheet_name)
                    sheet.append(columns)
                    self._style_header(sheet, len(columns))
                    changed = True
                    continue
                sheet = workbook[sheet_name]
                headers = [cell.value for cell in sheet[1]][: len(columns)]
                if headers != columns:
                    for index, column in enumerate(columns, start=1):
                        sheet.cell(row=1, column=index, value=column)
                    self._style_header(sheet, len(columns))
                    changed = True
            if changed:
                self._save_workbook(workbook)

    def _style_header(self, sheet: Any, column_count: int) -> None:
        """Make the header row readable when the file is opened in Excel."""
        from openpyxl.styles import Font, PatternFill

        fill = PatternFill(start_color="1F2A44", end_color="1F2A44", fill_type="solid")
        font = Font(color="FFFFFF", bold=True)
        for column in range(1, column_count + 1):
            cell = sheet.cell(row=1, column=column)
            cell.fill = fill
            cell.font = font
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

    def _save_workbook(self, workbook: Workbook) -> None:
        """Save atomically: write a temp file, then replace the database."""
        temp_path = self.database_path.with_suffix(".tmp.xlsx")
        workbook.save(temp_path)
        os.replace(temp_path, self.database_path)

    # ------------------------------------------------------------------
    # Generic table operations
    # ------------------------------------------------------------------
    def read_table(self, sheet_name: str) -> list[dict[str, Any]]:
        """Return every data row of a sheet as a list of dictionaries."""
        self._check_sheet(sheet_name)
        with self._lock:
            self.ensure_exists()
            workbook = load_workbook(self.database_path, data_only=True)
            sheet = workbook[sheet_name]
            columns = SCHEMAS[sheet_name]
            rows: list[dict[str, Any]] = []
            for values in sheet.iter_rows(min_row=2, values_only=True):
                if values is None or all(value is None for value in values):
                    continue
                row = {
                    column: (values[index] if index < len(values) else None)
                    for index, column in enumerate(columns)
                }
                rows.append(row)
            return rows

    def append_row(self, sheet_name: str, values: dict[str, Any]) -> dict[str, Any]:
        """Append one row, assigning the next integer id when not supplied."""
        self._check_sheet(sheet_name)
        with self._lock:
            rows = self.read_table(sheet_name)
            row = dict(values)
            if not row.get("id"):
                row["id"] = self.next_id(rows)

            workbook = load_workbook(self.database_path)
            sheet = workbook[sheet_name]
            sheet.append([row.get(column) for column in SCHEMAS[sheet_name]])
            self._save_workbook(workbook)
            return row

    def update_row(
        self, sheet_name: str, row_id: int, updates: dict[str, Any]
    ) -> bool:
        """Update the row with ``row_id``. Return True when a row changed."""
        self._check_sheet(sheet_name)
        with self._lock:
            workbook = load_workbook(self.database_path)
            sheet = workbook[sheet_name]
            columns = SCHEMAS[sheet_name]
            id_index = columns.index("id")
            for excel_row in sheet.iter_rows(min_row=2):
                if excel_row[id_index].value == row_id:
                    for column, value in updates.items():
                        if column in columns and column != "id":
                            sheet.cell(
                                row=excel_row[0].row,
                                column=columns.index(column) + 1,
                                value=value,
                            )
                    self._save_workbook(workbook)
                    return True
            return False

    def delete_row(self, sheet_name: str, row_id: int) -> bool:
        """Delete the row with ``row_id``. Return True when a row was removed."""
        return self.delete_where(sheet_name, "id", row_id) > 0

    def delete_where(self, sheet_name: str, field: str, value: Any) -> int:
        """Delete every row where ``field == value``; return the count."""
        self._check_sheet(sheet_name)
        if field not in SCHEMAS[sheet_name]:
            raise ValueError(f"Unknown column {field!r} for sheet {sheet_name!r}")
        with self._lock:
            workbook = load_workbook(self.database_path)
            sheet = workbook[sheet_name]
            field_index = SCHEMAS[sheet_name].index(field)
            rows_to_delete = [
                excel_row[0].row
                for excel_row in sheet.iter_rows(min_row=2)
                if excel_row[field_index].value == value
            ]
            # Delete bottom-up so earlier row numbers stay valid.
            for row_number in reversed(rows_to_delete):
                sheet.delete_rows(row_number)
            if rows_to_delete:
                self._save_workbook(workbook)
            return len(rows_to_delete)

    def clear_table(self, sheet_name: str) -> None:
        """Remove all data rows from a sheet, keeping the header row."""
        self._check_sheet(sheet_name)
        with self._lock:
            workbook = load_workbook(self.database_path)
            sheet = workbook[sheet_name]
            if sheet.max_row > 1:
                sheet.delete_rows(2, sheet.max_row - 1)
                self._save_workbook(workbook)

    # ------------------------------------------------------------------
    # Lookup helpers
    # ------------------------------------------------------------------
    @staticmethod
    def next_id(rows: list[dict[str, Any]]) -> int:
        """Return max(existing ids) + 1, or 1 for an empty table."""
        ids = [row["id"] for row in rows if isinstance(row.get("id"), int)]
        return max(ids, default=0) + 1

    def find_one(
        self,
        sheet_name: str,
        field: str,
        value: Any,
        *,
        case_insensitive: bool = False,
    ) -> dict[str, Any] | None:
        """Return the first row matching ``field == value``, or None."""
        for row in self.read_table(sheet_name):
            current = row.get(field)
            if case_insensitive and isinstance(current, str) and isinstance(value, str):
                if current.strip().lower() == value.strip().lower():
                    return row
            elif current == value:
                return row
        return None

    def get_by_id(self, sheet_name: str, row_id: int) -> dict[str, Any] | None:
        return self.find_one(sheet_name, "id", row_id)

    def _check_sheet(self, sheet_name: str) -> None:
        if sheet_name not in SCHEMAS:
            raise ValueError(f"Unknown sheet: {sheet_name!r}")

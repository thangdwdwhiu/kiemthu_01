"""Đọc/ghi file Excel test case hộp đen và chấm kết quả mong đợi.

Tách khỏi giao diện để dễ kiểm thử và dễ đọc:
- load_cases()      : đọc sheet TestCases -> danh sách BlackboxCase
- evaluate()       : so khớp trang hiện tại với JSON ở cột output
- update_status()  : ghi PASS/FAIL vào cột "trạng thái" và tô màu
"""

from __future__ import annotations

import json
import os
import subprocess
import tempfile
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")

SUPPORTED_ACTIONS = {"fill", "select", "click", "goto", "sleep"}


def _ascii(text: Any) -> str:
    """Bỏ dấu tiếng Việt, viết thường — dùng để so tên cột linh hoạt."""
    normalized = unicodedata.normalize("NFKD", str(text or ""))
    plain = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    return plain.replace("đ", "d").replace("Đ", "D").strip().lower()


@dataclass
class BlackboxCase:
    row: int
    tc_id: str
    module: str
    description: str
    page: str
    steps: list[dict] = field(default_factory=list)
    expect: dict = field(default_factory=dict)
    parse_error: str = ""
    sheet_name: str = "TestCases"
    status_col: int = 6
    status: str = ""

    @property
    def title(self) -> str:
        if self.description:
            return self.description
        return self.tc_id or f"Dòng {self.row}"


def load_cases(excel_path: str | Path) -> tuple[list[BlackboxCase], str]:
    """Đọc file Excel. Trả về (danh sách case, thông báo lỗi mềm nếu có)."""
    excel_path = Path(excel_path)
    wb = load_workbook(excel_path, data_only=True)

    sheet_name = "TestCases" if "TestCases" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]
    header_row = None
    columns: dict[str, int] = {}

    for row_idx in range(1, min(ws.max_row, 10) + 1):
        found: dict[str, int] = {}
        for col_idx in range(1, ws.max_column + 1):
            key = _ascii(ws.cell(row=row_idx, column=col_idx).value)
            if key:
                found[key] = col_idx
        if "input" in found and "output" in found:
            header_row = row_idx
            columns = found
            break

    if header_row is None:
        raise ValueError(
            "Không tìm thấy cột 'input' và 'output' ở dòng tiêu đề. "
            "File cần có tiêu đề: Mã | Module | Mô tả | input | output | trạng thái."
        )

    input_col = columns["input"]
    output_col = columns["output"]
    status_col = (
        columns.get("trang thai")
        or columns.get("trang thai (pass/fail)")
        or columns.get("status")
    )
    if status_col is None:
        raise ValueError("Không tìm thấy cột 'trạng thái' trong file Excel.")

    id_col = columns.get("ma") or columns.get("tc id") or columns.get("id")
    module_col = columns.get("module")
    desc_col = columns.get("mo ta") or columns.get("ten testcase") or columns.get("description")

    def cell(row: int, col: int | None) -> str:
        if not col:
            return ""
        value = ws.cell(row=row, column=col).value
        return "" if value is None else str(value).strip()

    cases: list[BlackboxCase] = []
    for row_idx in range(header_row + 1, ws.max_row + 1):
        raw_input = cell(row_idx, input_col)
        raw_output = cell(row_idx, output_col)
        if not raw_input and not raw_output and not cell(row_idx, id_col):
            continue

        case = BlackboxCase(
            row=row_idx,
            tc_id=cell(row_idx, id_col) or f"TC-{row_idx - header_row:02d}",
            module=cell(row_idx, module_col) or "Khác",
            description=cell(row_idx, desc_col),
            page="/",
            sheet_name=sheet_name,
            status_col=status_col,
            status=cell(row_idx, status_col),
        )

        try:
            spec = json.loads(raw_input)
            if not isinstance(spec, dict):
                raise ValueError("input phải là JSON object")
            case.page = str(spec.get("page") or "/")
            steps = spec.get("steps") or []
            if not isinstance(steps, list):
                raise ValueError("'steps' phải là danh sách")
            for step in steps:
                action = str(step.get("action", "")).lower()
                if action not in SUPPORTED_ACTIONS:
                    raise ValueError(f"action không hỗ trợ: {action!r}")
            case.steps = steps
        except Exception as exc:  # noqa: BLE001
            case.parse_error = f"input không hợp lệ: {exc}"

        try:
            expect = json.loads(raw_output) if raw_output else {}
            if not isinstance(expect, dict):
                expect = {"text": [str(raw_output)]}
            case.expect = expect
        except json.JSONDecodeError:
            case.expect = {"text": [raw_output]} if raw_output else {}

        cases.append(case)

    return cases, ""


# ----------------------------------------------------------------------
# Chấm kết quả
# ----------------------------------------------------------------------


def _as_list(value: Any) -> list[str]:
    if value is None:
        return []
    if isinstance(value, (list, tuple)):
        return [str(item) for item in value]
    return [str(value)]


def _norm(text: Any) -> str:
    return " ".join(str(text or "").split())


def evaluate(expect: dict, page: dict) -> tuple[bool, str]:
    """So khớp điều kiện mong đợi với trang hiện tại.

    page = {"url": ..., "title": ..., "text": ...}
    """
    url = str(page.get("url") or "")
    body = _norm(page.get("text") or "")
    failures: list[str] = []

    for part in _as_list(expect.get("url_contains")):
        if part and part not in url:
            failures.append(f"URL phải chứa “{part}” (hiện tại: {url})")

    for part in _as_list(expect.get("url_not_contains")):
        if part and part in url:
            failures.append(f"URL không được chứa “{part}” (hiện tại: {url})")

    for part in _as_list(expect.get("text")):
        needle = _norm(part)
        if needle and needle not in body:
            failures.append(f"thiếu nội dung “{part}”")

    any_parts = [_norm(part) for part in _as_list(expect.get("text_any")) if _norm(part)]
    if any_parts and not any(part in body for part in any_parts):
        failures.append("không có nội dung nào trong: " + " | ".join(any_parts))

    for part in _as_list(expect.get("not_text")):
        needle = _norm(part)
        if needle and needle in body:
            failures.append(f"không được xuất hiện “{part}” nhưng lại có")

    if failures:
        return False, "; ".join(failures)
    return True, "Khớp kết quả mong đợi"


# ----------------------------------------------------------------------
# Ghi trạng thái
# ----------------------------------------------------------------------


_PS_UPDATE = r"""
param([string]$Path, [string]$Sheet, [int]$Row, [int]$Col, [string]$Status)
$ErrorActionPreference = 'Stop'
try {
  $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
} catch { exit 11 }
$wb = $null
foreach ($w in $xl.Workbooks) { if ($w.FullName -eq $Path) { $wb = $w; break } }
if ($null -eq $wb) { exit 12 }
$ws = $wb.Worksheets.Item($Sheet)
$cell = $ws.Cells.Item($Row, $Col)
$cell.Value2 = $Status
if ($Status -eq 'PASS') {
  $cell.Interior.Color = 0xCEEFC6
  $cell.Font.Color = 0x006100
} else {
  $cell.Interior.Color = 0xCEC7FF
  $cell.Font.Color = 0x06009C
}
$cell.Font.Bold = $true
$wb.Save()
exit 0
"""

_PS_CLEAR = r"""
param([string]$Path, [string]$Sheet, [int]$Col, [string]$Rows)
$ErrorActionPreference = 'Stop'
try {
  $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
} catch { exit 11 }
$wb = $null
foreach ($w in $xl.Workbooks) { if ($w.FullName -eq $Path) { $wb = $w; break } }
if ($null -eq $wb) { exit 12 }
$ws = $wb.Worksheets.Item($Sheet)
foreach ($r in $Rows.Split(',')) {
  $cell = $ws.Cells.Item([int]$r, $Col)
  $cell.ClearContents() | Out-Null
  $cell.Interior.ColorIndex = -4142
  $cell.Font.Bold = $false
}
$wb.Save()
exit 0
"""


def _run_powershell(script: str, args: list[str], timeout: int = 25) -> bool:
    """Chạy một đoạn PowerShell tạm (dùng để ghi vào workbook Excel đang mở)."""
    if os.name != "nt":
        return False
    script_path = ""
    try:
        with tempfile.NamedTemporaryFile(
            "w", suffix=".ps1", delete=False, encoding="ascii"
        ) as handle:
            handle.write(script)
            script_path = handle.name
        for shell in ("powershell", "pwsh"):
            try:
                result = subprocess.run(
                    [shell, "-NoProfile", "-ExecutionPolicy", "Bypass",
                     "-File", script_path, *args],
                    capture_output=True, text=True, timeout=timeout,
                )
                return result.returncode == 0
            except FileNotFoundError:
                continue
            except subprocess.TimeoutExpired:
                return False
        return False
    except Exception:  # noqa: BLE001
        return False
    finally:
        if script_path:
            try:
                os.remove(script_path)
            except OSError:
                pass


def clear_statuses(
    excel_path: str | Path, sheet_name: str, rows: list[int], col: int
) -> None:
    """Xoá kết quả cũ ở cột trạng thái (gọi trước mỗi lần chạy lại).

    Nếu file đang mở trong Excel (bị khoá ghi), thử ghi thẳng vào workbook
    đang mở thông qua Excel COM rồi lưu lại.
    """
    path = Path(excel_path).resolve()
    wb = load_workbook(path)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb[wb.sheetnames[0]]
    for row in rows:
        cell = ws.cell(row=row, column=col)
        cell.value = None
        cell.fill = PatternFill(fill_type=None)
        cell.font = Font(bold=False)
    try:
        wb.save(path)
    except PermissionError:
        ok = _run_powershell(
            _PS_CLEAR,
            ["-Path", str(path), "-Sheet", sheet_name, "-Col", str(col),
             "-Rows", ",".join(str(r) for r in rows)],
        )
        if not ok:
            raise


def update_status(
    excel_path: str | Path, sheet_name: str, row: int, col: int, status: str
) -> None:
    """Ghi đè PASS/FAIL vào ô trạng thái rồi lưu lại file Excel.

    Nếu file đang mở trong Excel (bị khoá ghi), thử ghi thẳng vào workbook
    đang mở thông qua Excel COM rồi lưu lại.
    """
    path = Path(excel_path).resolve()
    wb = load_workbook(path)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb[wb.sheetnames[0]]
    cell = ws.cell(row=row, column=col, value=status)
    if status == "PASS":
        cell.fill = GREEN_FILL
        cell.font = Font(bold=True, color="006100")
    else:
        cell.fill = RED_FILL
        cell.font = Font(bold=True, color="9C0006")
    try:
        wb.save(path)
    except PermissionError:
        ok = _run_powershell(
            _PS_UPDATE,
            ["-Path", str(path), "-Sheet", sheet_name,
             "-Row", str(row), "-Col", str(col), "-Status", status],
        )
        if not ok:
            raise

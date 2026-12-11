"""Engine đọc file Excel test case và thực thi tự động trên app CineExcel.

Dùng trực tiếp (chế độ dòng lệnh):

    python test_case_runner.py --all
    python test_case_runner.py --id TC-LOG-05
    python test_case_runner.py --module "Đăng nhập"
    python test_case_runner.py --all --export ket-qua.xlsx

Hoặc import từ giao diện test_case_demo.py.
"""

from __future__ import annotations

import argparse
import html as html_module
import json
import re
import sys
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from http.cookiejar import CookieJar
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

DEFAULT_EXCEL = Path(__file__).resolve().parent / "test-cases-cineexcel.xlsx"
DEFAULT_BASE_URL = "http://127.0.0.1:5000"
TIMEOUT = 20

CSRF_RE = re.compile(r'name="csrf_token"\s+value="([^"]*)"')
FLASH_RE = re.compile(r'class="flash[^"]*"[^>]*>(.*?)</div>', re.S)
ALERT_RE = re.compile(r'class="alert[^"]*"[^>]*>(.*?)</div>', re.S)
LI_RE = re.compile(r"<li[^>]*>(.*?)</li>", re.S)
TAG_RE = re.compile(r"<[^>]+>")

# ----------------------------------------------------------------------
# Dữ liệu
# ----------------------------------------------------------------------


@dataclass
class TestCase:
    tc_id: str
    module: str
    name: str
    loai: str
    ky_thuat: str
    uu_tien: str
    tien_dk: str
    dau_vao: str
    buoc: str
    mong_doi: str
    auto: bool
    session: str
    method: str
    path: str
    form: dict[str, str]
    csrf_path: str
    expect_status: int
    expect_text: str
    expect_text_any: str
    expect_not_text: str
    expect_url: str
    ghi_chu: str
    raw: dict[str, Any] = field(default_factory=dict)


@dataclass
class Result:
    tc_id: str
    module: str
    name: str
    status: str = "SKIP"          # PASS / FAIL / ERROR / SKIP
    message: str = ""
    http_status: int | None = None
    url: str = ""
    elapsed: float = 0.0
    actual_messages: list[str] = field(default_factory=list)

    @property
    def passed(self) -> bool:
        return self.status == "PASS"


# ----------------------------------------------------------------------
# Đọc Excel
# ----------------------------------------------------------------------


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def load_workbook_data(path: str | Path = DEFAULT_EXCEL) -> tuple[list[TestCase], dict[str, str]]:
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"Không tìm thấy file Excel: {path}")

    wb = load_workbook(path, data_only=True)
    if "TestCases" not in wb.sheetnames:
        raise ValueError("File Excel thiếu sheet 'TestCases'.")

    ws = wb["TestCases"]
    headers = [_text(cell.value) for cell in ws[1]]
    cases: list[TestCase] = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        data = {headers[index]: row[index] for index in range(len(headers)) if index < len(row)}
        tc_id = _text(data.get("TC_ID"))
        if not tc_id:
            continue

        form_raw = _text(data.get("FormData"))
        form: dict[str, str] = {}
        if form_raw:
            try:
                parsed = json.loads(form_raw)
                form = {str(k): "" if v is None else str(v) for k, v in parsed.items()}
            except json.JSONDecodeError as exc:
                raise ValueError(f"{tc_id}: cột FormData không phải JSON hợp lệ ({exc})") from exc

        try:
            expect_status = int(data.get("ExpectStatus") or 200)
        except (TypeError, ValueError):
            expect_status = 200

        cases.append(
            TestCase(
                tc_id=tc_id,
                module=_text(data.get("Module")) or "Khác",
                name=_text(data.get("TenTestcase")),
                loai=_text(data.get("Loai")),
                ky_thuat=_text(data.get("KyThuat")),
                uu_tien=_text(data.get("DoUuTien")),
                tien_dk=_text(data.get("TienDieuKien")),
                dau_vao=_text(data.get("DuLieuDauVao")),
                buoc=_text(data.get("BuocThucHien")),
                mong_doi=_text(data.get("KetQuaMongDoi")),
                auto=_text(data.get("Auto")) not in {"0", "false", "False", ""},
                session=(_text(data.get("Session")) or "none").lower(),
                method=(_text(data.get("Method")) or "GET").upper(),
                path=_text(data.get("Path")) or "/",
                form=form,
                csrf_path=_text(data.get("CsrfPath")),
                expect_status=expect_status,
                expect_text=_text(data.get("ExpectText")),
                expect_text_any=_text(data.get("ExpectTextAny")),
                expect_not_text=_text(data.get("ExpectNotText")),
                expect_url=_text(data.get("ExpectUrl")),
                ghi_chu=_text(data.get("GhiChu")),
                raw=data,
            )
        )

    config: dict[str, str] = {}
    if "CauHinh" in wb.sheetnames:
        for row in wb["CauHinh"].iter_rows(min_row=2, values_only=True):
            if row and row[0]:
                config[_text(row[0])] = _text(row[1]) if len(row) > 1 else ""

    return cases, config


# ----------------------------------------------------------------------
# Tiện ích HTTP
# ----------------------------------------------------------------------


class AppSession:
    """Một phiên HTTP riêng (cookie riêng) cho từng test case."""

    def __init__(self, base_url: str) -> None:
        self.base_url = base_url.rstrip("/")
        self.jar = CookieJar()
        self.opener = urllib.request.build_opener(
            urllib.request.HTTPCookieProcessor(self.jar)
        )
        self.last_url = ""

    def request(self, method: str, path: str, form: dict[str, str] | None = None) -> tuple[int, str, str]:
        url = self.base_url + encode_path(path)
        data = None
        if form is not None:
            data = urllib.parse.urlencode(form).encode("utf-8")
        request = urllib.request.Request(url, data=data, method=method)
        request.add_header("User-Agent", "CineExcel-TestCase-Runner/1.0")
        if data is not None:
            request.add_header("Content-Type", "application/x-www-form-urlencoded")
        try:
            with self.opener.open(request, timeout=TIMEOUT) as response:
                body = response.read().decode("utf-8", "replace")
                self.last_url = response.geturl()
                return response.status, self.last_url, body
        except urllib.error.HTTPError as exc:
            body = exc.read().decode("utf-8", "replace")
            self.last_url = exc.geturl()
            return exc.code, self.last_url, body


def encode_path(path: str) -> str:
    """Mã hóa path/query, giữ nguyên dấu '/' và cho phép tiếng Việt trong query."""
    if "?" not in path:
        return urllib.parse.quote(path, safe="/")
    base, _, query = path.partition("?")
    pairs = urllib.parse.parse_qsl(query, keep_blank_values=True)
    return urllib.parse.quote(base, safe="/") + "?" + urllib.parse.urlencode(pairs)


def extract_csrf(html: str) -> str:
    match = CSRF_RE.search(html)
    return match.group(1) if match else ""


def extract_messages(html: str) -> list[str]:
    messages: list[str] = []
    for pattern in (FLASH_RE, ALERT_RE, LI_RE):
        for raw in pattern.findall(html):
            text = html_module.unescape(TAG_RE.sub(" ", raw))
            text = " ".join(text.split())
            if text and text not in messages:
                messages.append(text)
    return messages[:8]


def strip_accents(text: str) -> str:
    normalized = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in normalized if not unicodedata.combining(ch))


# ----------------------------------------------------------------------
# Placeholder
# ----------------------------------------------------------------------


class Placeholders:
    def __init__(self, base_url: str) -> None:
        self.base_url = base_url.rstrip("/")
        self.counter = 0
        self.stamp = str(int(time.time() * 1000))[-6:]

    def new_token(self) -> str:
        self.counter += 1
        return f"{self.stamp}{self.counter:02d}"

    @staticmethod
    def exact_length(seed: str, length: int) -> str:
        """Chuỗi đúng `length` ký tự, không bị strip() làm lệch độ dài."""
        text = (seed * (length // len(seed) + 1))[:length]
        if text.endswith(" "):
            text = text[:-1] + "x"
        return text

    def values(self) -> dict[str, str]:
        token = self.new_token()
        comment = "Nội dung kiểm thử cho bài kiểm thử hộp trắng. "
        return {
            "{{base}}": self.base_url,
            "{{unique}}": token,
            "{{email}}": f"tc{token}@cineexcel.local",
            "{{name}}": f"Người Test {token}",
            "{{name80}}": self.exact_length("Nguyễn Văn Kiểm Thử ", 80),
            "{{name81}}": self.exact_length("Nguyễn Văn Kiểm Thử ", 81),
            "{{comment500}}": self.exact_length(comment, 500),
            "{{comment501}}": self.exact_length(comment, 501),
        }

    def resolve(self, value: str, extra: dict[str, str] | None = None) -> str:
        result = value
        for key, replacement in self.values().items():
            if key in result:
                result = result.replace(key, replacement)
        for key, replacement in (extra or {}).items():
            result = result.replace(key, replacement)
        return result


# ----------------------------------------------------------------------
# Chạy một test case
# ----------------------------------------------------------------------


def _all_present(body: str, spec: str) -> tuple[bool, list[str]]:
    missing = [part for part in spec.split("||") if part.strip() and part not in body]
    return (not missing), missing


def _any_present(body: str, spec: str) -> bool:
    parts = [part for part in spec.split("||") if part.strip()]
    return any(part in body for part in parts) if parts else True


def run_case(
    case: TestCase,
    base_url: str = DEFAULT_BASE_URL,
    config: dict[str, str] | None = None,
) -> Result:
    config = config or {}
    result = Result(tc_id=case.tc_id, module=case.module, name=case.name)
    if not case.auto:
        result.status = "SKIP"
        result.message = "Test case đánh dấu thủ công (Auto = 0)."
        return result

    filler = Placeholders(base_url)
    session = AppSession(base_url)
    started = time.perf_counter()

    try:
        if case.session and case.session != "none":
            defaults = {
                "user": ("demo@cineexcel.local", "Demo@123"),
                "admin": ("admin@cineexcel.local", "Admin@123"),
            }
            default_email, default_password = defaults.get(case.session, ("", ""))
            email = config.get(f"{case.session}_email", default_email)
            password = config.get(f"{case.session}_password", default_password)
            if not email or not password:
                result.status = "ERROR"
                result.message = f"Thiếu cấu hình tài khoản cho session '{case.session}'."
                result.elapsed = time.perf_counter() - started
                return result
            status, _, page = session.request("GET", "/login")
            token = extract_csrf(page)
            status, _, page = session.request(
                "POST", "/login",
                {"csrf_token": token, "email": email, "password": password},
            )
            if "Đăng xuất" not in page and "Xin chào" not in page:
                result.status = "ERROR"
                result.message = f"Không đăng nhập được tài khoản {case.session} ({email})."
                result.elapsed = time.perf_counter() - started
                return result

        form = {key: filler.resolve(value) for key, value in case.form.items()}

        if any(value == "{{csrf}}" for value in form.values()):
            token = ""
            for csrf_path in filter(None, [case.csrf_path, case.path.split("?")[0]]):
                _, _, page = session.request("GET", csrf_path)
                token = extract_csrf(page)
                if token:
                    break
            if not token:
                result.status = "ERROR"
                result.message = "Không lấy được CSRF token (trang không trả về form)."
                result.elapsed = time.perf_counter() - started
                return result
            form = {key: token if value == "{{csrf}}" else value for key, value in form.items()}

        path = filler.resolve(case.path)
        status, url, body = session.request(
            case.method, path, form if case.method in {"POST", "PUT", "PATCH"} else None
        )
        result.http_status = status
        result.url = url
        result.actual_messages = extract_messages(body)

        problems: list[str] = []
        if status != case.expect_status:
            problems.append(f"mong đợi HTTP {case.expect_status}, nhận {status}")

        if case.expect_text:
            ok, missing = _all_present(body, case.expect_text)
            if not ok:
                problems.append("thiếu chuỗi: " + ", ".join(f"“{item}”" for item in missing))

        if case.expect_text_any and not _any_present(body, case.expect_text_any):
            options = ", ".join(f"“{item}”" for item in case.expect_text_any.split("||"))
            problems.append(f"không có chuỗi nào trong: {options}")

        if case.expect_not_text:
            for part in case.expect_not_text.split("||"):
                if part.strip() and part in body:
                    problems.append(f"không được có chuỗi “{part}” nhưng lại có")

        if case.expect_url:
            expected = filler.resolve(case.expect_url)
            if url.rstrip("/") != expected.rstrip("/"):
                problems.append(f"URL cuối là {url}, mong đợi {expected}")

        result.status = "PASS" if not problems else "FAIL"
        if problems:
            hint = "; ".join(result.actual_messages) if result.actual_messages else "không thấy thông báo nào"
            result.message = " | ".join(problems) + f" — app trả về: {hint}"
        else:
            result.message = f"HTTP {status} · {url}"
    except Exception as exc:  # noqa: BLE001 - tool demo cần báo mọi lỗi
        result.status = "ERROR"
        result.message = f"{type(exc).__name__}: {exc}"
    finally:
        result.elapsed = time.perf_counter() - started

    return result


def run_cases(
    cases: list[TestCase],
    base_url: str = DEFAULT_BASE_URL,
    config: dict[str, str] | None = None,
    on_result=None,
) -> list[Result]:
    results: list[Result] = []
    for case in cases:
        result = run_case(case, base_url, config)
        results.append(result)
        if on_result:
            on_result(result)
    return results


# ----------------------------------------------------------------------
# Kiểm tra app & xuất kết quả
# ----------------------------------------------------------------------


def check_app(base_url: str, timeout: float = 3.0) -> bool:
    try:
        with urllib.request.urlopen(base_url.rstrip("/") + "/health", timeout=timeout) as response:
            payload = response.read().decode("utf-8", "replace")
            return response.status == 200 and '"ok"' in payload
    except Exception:  # noqa: BLE001
        return False


def export_results(results: list[Result], path: str | Path) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "KetQua"
    headers = ["TC_ID", "Module", "TenTestcase", "KetQua", "HTTP", "ThoiGian(s)", "ThongDiep"]
    for index, title in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=index, value=title)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F2937")
        ws.column_dimensions[cell.column_letter].width = [12, 20, 44, 10, 8, 12, 70][index - 1]

    for row_index, result in enumerate(results, start=2):
        values = [
            result.tc_id, result.module, result.name, result.status,
            result.http_status, round(result.elapsed, 2), result.message,
        ]
        for col_index, value in enumerate(values, start=1):
            cell = ws.cell(row=row_index, column=col_index, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if col_index == 4:
                color = {"PASS": "16A34A", "FAIL": "DC2626"}.get(result.status, "6B7280")
                cell.font = Font(bold=True, color=color)

    passed = sum(1 for item in results if item.status == "PASS")
    ws.cell(row=len(results) + 3, column=1, value="Tổng").font = Font(bold=True)
    ws.cell(row=len(results) + 3, column=2, value=len(results))
    ws.cell(row=len(results) + 4, column=1, value="Pass").font = Font(bold=True)
    ws.cell(row=len(results) + 4, column=2, value=passed)
    ws.cell(row=len(results) + 5, column=1, value="Fail/Error").font = Font(bold=True)
    ws.cell(row=len(results) + 5, column=2, value=len(results) - passed)

    path = Path(path)
    wb.save(path)
    return path


# ----------------------------------------------------------------------
# CLI
# ----------------------------------------------------------------------


def main() -> int:
    parser = argparse.ArgumentParser(description="Chạy test case CineExcel từ file Excel")
    parser.add_argument("--excel", default=str(DEFAULT_EXCEL))
    parser.add_argument("--base-url", default=DEFAULT_BASE_URL)
    parser.add_argument("--id", dest="ids", action="append", help="Chạy test case theo ID (lặp lại được)")
    parser.add_argument("--module", help="Chạy tất cả test case của một module")
    parser.add_argument("--all", action="store_true", help="Chạy tất cả")
    parser.add_argument("--export", help="Xuất kết quả ra file Excel")
    parser.add_argument("--quiet", action="store_true")
    args = parser.parse_args()

    cases, config = load_workbook_data(args.excel)

    if args.ids:
        wanted = {item.upper() for item in args.ids}
        selected = [case for case in cases if case.tc_id.upper() in wanted]
    elif args.module:
        key = strip_accents(args.module).lower()
        selected = [case for case in cases if key in strip_accents(case.module).lower()]
    else:
        selected = cases

    if not selected:
        print("Không có test case nào khớp bộ lọc.")
        return 2

    if not check_app(args.base_url):
        print(f"App chưa chạy ở {args.base_url}. Chạy 'python app.py' trước rồi thử lại.")
        return 2

    print(f"Chạy {len(selected)} test case trên {args.base_url}\n")

    def report(result: Result) -> None:
        if args.quiet and result.status == "PASS":
            return
        icon = {"PASS": "PASS", "FAIL": "FAIL", "ERROR": "ERR ", "SKIP": "SKIP"}[result.status]
        print(f"[{icon}] {result.tc_id:<12} {result.name}")
        if result.status != "PASS":
            print(f"       {result.message}")

    results = run_cases(selected, args.base_url, config, on_result=report)

    passed = sum(1 for item in results if item.status == "PASS")
    failed = sum(1 for item in results if item.status == "FAIL")
    errors = sum(1 for item in results if item.status == "ERROR")
    skipped = sum(1 for item in results if item.status == "SKIP")
    print(f"\nTổng: {len(results)} · Pass: {passed} · Fail: {failed} · Error: {errors} · Skip: {skipped}")

    if args.export:
        path = export_results(results, args.export)
        print(f"Đã xuất kết quả: {path}")

    return 0 if failed == 0 and errors == 0 else 1


if __name__ == "__main__":
    sys.exit(main())

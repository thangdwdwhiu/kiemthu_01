"""Sinh file Excel test case cho KIỂM THỬ HỘP ĐEN (black-box) của CineExcel.

Chạy:
    python build_blackbox_cases.py

Kết quả: test-cases-blackbox.xlsx cùng thư mục.

Cấu trúc sheet `TestCases` (dòng 1 là tiêu đề):
    Mã | Module | Mô tả | input | output | trạng thái

- `input`  : JSON mô tả kịch bản UI mà tool sẽ thao tác trực tiếp trên trình duyệt:
        {"page": "/login",
         "steps": [{"action": "fill", "selector": "input[name=email]", "value": "..."},
                   {"action": "click", "selector": "form.form-stack button[type=submit]"}]}
    Các action hỗ trợ: fill, select, click, goto, sleep.
- `output` : JSON điều kiện mong đợi để tool tự chấm PASS/FAIL:
        {"url_contains": "/login",
         "url_not_contains": "/register",
         "text": ["..."], "text_any": ["..."], "not_text": ["..."]}
- `trạng thái`: để trống, tool ghi PASS / FAIL sau khi chạy.
"""

from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUTPUT = Path(__file__).resolve().parent / "test-cases-blackbox.xlsx"

COLUMNS = [
    ("Mã", 13),
    ("Module", 18),
    ("Mô tả", 40),
    ("input", 66),
    ("output", 46),
    ("trạng thái", 13),
]

LOGIN_DEMO = [
    {"action": "fill", "selector": "input[name=email]", "value": "demo@cineexcel.local"},
    {"action": "fill", "selector": "input[name=password]", "value": "Demo@123"},
    {"action": "click", "selector": "form.form-stack button[type=submit]"},
]

PROFILE_PWD_BTN = 'form[action="/profile/password"] button[type=submit]'


def steps(*items: dict) -> list[dict]:
    return list(items)


def fill(selector: str, value: str) -> dict:
    return {"action": "fill", "selector": selector, "value": value}


def select(selector: str, value: str) -> dict:
    return {"action": "select", "selector": selector, "value": value}


def click(selector: str) -> dict:
    return {"action": "click", "selector": selector}


def goto(path: str) -> dict:
    return {"action": "goto", "value": path}


def tc(tc_id: str, module: str, mo_ta: str, page: str, flow: list[dict], expect: dict) -> dict:
    return {
        "Mã": tc_id,
        "Module": module,
        "Mô tả": mo_ta,
        "input": json.dumps({"page": page, "steps": flow}, ensure_ascii=False),
        "output": json.dumps(expect, ensure_ascii=False),
        "trạng thái": "",
    }


REG_SUBMIT = "form.form-stack button[type=submit]"
LOGIN_SUBMIT = "form.form-stack button[type=submit]"
FORGOT_SUBMIT = "form.form-stack button[type=submit]"
FILTER_SUBMIT = "form.filter-bar button[type=submit]"


def reg_flow(full_name: str, email: str, password: str, confirm: str) -> list[dict]:
    return [
        fill("input[name=full_name]", full_name),
        fill("input[name=email]", email),
        fill("input[name=password]", password),
        fill("input[name=confirm_password]", confirm),
        click(REG_SUBMIT),
    ]


CASES: list[dict] = [
    # ============================== ĐĂNG KÝ ==============================
    tc("BB-REG-01", "Đăng ký", "Đăng ký tài khoản mới thành công",
       "/register",
       reg_flow("Nguyễn Văn Blackbox", "bb.moi@cineexcel.local", "MatKhau123", "MatKhau123"),
       {"url_not_contains": "/register", "text": ["Đăng ký thành công"]}),
    tc("BB-REG-02", "Đăng ký", "Nhập lại mật khẩu không khớp",
       "/register",
       reg_flow("Nguyễn Văn Blackbox", "bb.moi@cineexcel.local", "MatKhau123", "MatKhau124"),
       {"url_contains": "/register", "text": ["chưa khớp với mật khẩu"]}),
    tc("BB-REG-03", "Đăng ký", "Mật khẩu 7 ký tự (dưới giới hạn 8)",
       "/register",
       reg_flow("Nguyễn Văn Blackbox", "bb.moi@cineexcel.local", "1234567", "1234567"),
       {"url_contains": "/register", "text": ["ít nhất 8 ký tự"]}),
    tc("BB-REG-04", "Đăng ký", "Email sai định dạng",
       "/register",
       reg_flow("Nguyễn Văn Blackbox", "abc", "MatKhau123", "MatKhau123"),
       {"url_contains": "/register", "text": ["Email chưa đúng định dạng"]}),
    tc("BB-REG-05", "Đăng ký", "Email đã được đăng ký trước đó",
       "/register",
       reg_flow("Nguyễn Văn Blackbox", "demo@cineexcel.local", "MatKhau123", "MatKhau123"),
       {"url_contains": "/register", "text": ["đã được đăng ký"]}),
    tc("BB-REG-06", "Đăng ký", "Họ tên chỉ 1 ký tự",
       "/register",
       reg_flow("A", "bb.moi@cineexcel.local", "MatKhau123", "MatKhau123"),
       {"url_contains": "/register", "text": ["Họ tên phải có ít nhất 2 ký tự."]}),

    # ============================== ĐĂNG NHẬP ============================
    tc("BB-LOG-01", "Đăng nhập", "Đăng nhập đúng tài khoản demo",
       "/login",
       LOGIN_DEMO,
       {"url_not_contains": "/login", "text": ["Xin chào"]}),
    tc("BB-LOG-02", "Đăng nhập", "Sai mật khẩu",
       "/login",
       steps(
           fill("input[name=email]", "demo@cineexcel.local"),
           fill("input[name=password]", "SaiMatKhau"),
           click(LOGIN_SUBMIT),
       ),
       {"url_contains": "/login", "text": ["Email hoặc mật khẩu không đúng."]}),
    tc("BB-LOG-03", "Đăng nhập", "Email không tồn tại",
       "/login",
       steps(
           fill("input[name=email]", "khongtontai@cineexcel.local"),
           fill("input[name=password]", "Demo@123"),
           click(LOGIN_SUBMIT),
       ),
       {"url_contains": "/login", "text": ["Email hoặc mật khẩu không đúng."]}),
    tc("BB-LOG-04", "Đăng nhập", "Bỏ trống cả email và mật khẩu",
       "/login",
       steps(click(LOGIN_SUBMIT)),
       {"url_contains": "/login", "text": ["Vui lòng nhập đầy đủ email và mật khẩu."]}),
    tc("BB-LOG-05", "Đăng nhập", "Tài khoản đang bị khóa",
       "/login",
       steps(
           fill("input[name=email]", "locked@cineexcel.local"),
           fill("input[name=password]", "Locked@123"),
           click(LOGIN_SUBMIT),
       ),
       {"url_contains": "/login", "text": ["đang bị khóa"]}),

    # ============================== QUÊN MẬT KHẨU ========================
    tc("BB-FPW-01", "Quên mật khẩu", "Email đã đăng ký nhận liên kết đặt lại",
       "/forgot-password",
       steps(
           fill("input[name=email]", "demo@cineexcel.local"),
           click(FORGOT_SUBMIT),
       ),
       {"text": ["Nếu email này đã đăng ký", "Mở trang đặt lại mật khẩu"]}),
    tc("BB-FPW-02", "Quên mật khẩu", "Email chưa đăng ký vẫn báo chung, không lộ",
       "/forgot-password",
       steps(
           fill("input[name=email]", "khongtontai@cineexcel.local"),
           click(FORGOT_SUBMIT),
       ),
       {"text": ["Nếu email này đã đăng ký"], "not_text": ["Mở trang đặt lại mật khẩu"]}),
    tc("BB-FPW-03", "Quên mật khẩu", "Bỏ trống email",
       "/forgot-password",
       steps(click(FORGOT_SUBMIT)),
       {"text": ["Vui lòng nhập email."]}),
    tc("BB-FPW-04", "Quên mật khẩu", "Email sai định dạng",
       "/forgot-password",
       steps(
           fill("input[name=email]", "abc"),
           click(FORGOT_SUBMIT),
       ),
       {"text": ["Email chưa đúng định dạng"]}),

    # ============================== TÌM KIẾM / LỌC PHIM ==================
    tc("BB-SRC-01", "Tìm kiếm phim", "Tìm theo từ khóa có kết quả",
       "/movies",
       steps(
           fill("input[name=q]", "sao hỏa"),
           click(FILTER_SUBMIT),
       ),
       {"text": ["Tín Hiệu Từ Sao Hỏa"]}),
    tc("BB-SRC-02", "Tìm kiếm phim", "Từ khóa không có kết quả",
       "/movies",
       steps(
           fill("input[name=q]", "zzzzz"),
           click(FILTER_SUBMIT),
       ),
       {"text": ["Không tìm thấy phim phù hợp"]}),
    tc("BB-SRC-03", "Tìm kiếm phim", "Lọc theo thể loại Hài (tự động submit)",
       "/movies",
       steps(select("select[name=genre]", "Hài")),
       {"text": ["Ông Nội Học Lập Trình"]}),
    tc("BB-SRC-04", "Tìm kiếm phim", "Sắp xếp theo đánh giá cao nhất",
       "/movies",
       steps(select("select[name=sort]", "rating")),
       {"text": ["Tín Hiệu Từ Sao Hỏa"]}),

    # ============================== ĐỔI MẬT KHẨU =========================
    tc("BB-PWD-01", "Đổi mật khẩu", "Mật khẩu hiện tại nhập sai",
       "/login",
       LOGIN_DEMO + [
           goto("/profile"),
           fill("input[name=current_password]", "SaiMatKhau"),
           fill("input[name=new_password]", "MatKhauMoi@1"),
           fill("input[name=confirm_password]", "MatKhauMoi@1"),
           click(PROFILE_PWD_BTN),
       ],
       {"text": ["Mật khẩu hiện tại không đúng."]}),
    tc("BB-PWD-02", "Đổi mật khẩu", "Đổi mật khẩu thành công",
       "/login",
       LOGIN_DEMO + [
           goto("/profile"),
           fill("input[name=current_password]", "Demo@123"),
           fill("input[name=new_password]", "MatKhauMoi@1"),
           fill("input[name=confirm_password]", "MatKhauMoi@1"),
           click(PROFILE_PWD_BTN),
       ],
       {"text": ["Đã đổi mật khẩu thành công."]}),
    tc("BB-PWD-03", "Đổi mật khẩu", "Nhập lại mật khẩu mới không khớp",
       "/login",
       LOGIN_DEMO + [
           goto("/profile"),
           fill("input[name=current_password]", "Demo@123"),
           fill("input[name=new_password]", "MatKhauMoi@1"),
           fill("input[name=confirm_password]", "KhacMatKhau@1"),
           click(PROFILE_PWD_BTN),
       ],
       {"text": ["chưa khớp với mật khẩu mới"]}),
]


# ----------------------------------------------------------------------
# Ghi Excel
# ----------------------------------------------------------------------
HEADER_FILL = PatternFill("solid", fgColor="1F2937")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
THIN = Side(style="thin", color="D1D5DB")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def build() -> None:
    wb = Workbook()

    doc = wb.active
    doc.title = "HuongDan"
    doc.column_dimensions["A"].width = 24
    doc.column_dimensions["B"].width = 110
    doc["A1"] = "CineExcel — Bộ test case KIỂM THỬ HỘP ĐEN (black-box)"
    doc["A1"].font = Font(size=15, bold=True, color="B91C1C")
    guide = [
        ("Mục đích", "Kiểm thử hộp đen app CineExcel qua giao diện người dùng: tool mở trình duyệt nhúng, "
                     "tự điền dữ liệu và bấm nút trên web app, quan sát kết quả hiển thị rồi tự chấm PASS/FAIL."),
        ("Số lượng", f"{len(CASES)} test case, chia theo module (cột Module)."),
        ("Cách chạy", "Nháy đúp run_blackbox.bat, chọn file Excel này, bấm Chạy test case hoặc Chạy tất cả."),
        ("Cột input", "JSON: {\"page\": \"/login\", \"steps\": [...]}. Tool đọc trực tiếp ô này để thao tác."),
        ("Action trong steps", "fill: gõ từng ký tự vào ô (selector, value) | select: chọn option | "
                               "click: bấm nút | goto: chuyển trang | sleep: chờ (ms)."),
        ("Cột output", "JSON điều kiện mong đợi: url_contains, url_not_contains, text (phải có đủ các chuỗi), "
                       "text_any (có một chuỗi là đủ), not_text (không được có)."),
        ("Cột trạng thái", "Ban đầu để trống. Mỗi lần chạy, tool XOÁ kết quả cũ rồi ghi đè PASS/FAIL mới "
                           "vào cột này ngay trong file Excel (tô xanh/đỏ)."),
        ("Cột ẩn", "Ba cột Mã, Module, Mô tả được ẩn sẵn trong Excel cho gọn (bôi đen cột lân cận → Unhide để xem). "
                   "Tool vẫn đọc bình thường các cột ẩn này."),
        ("Tài khoản demo", "admin@cineexcel.local / Admin@123; demo@cineexcel.local / Demo@123; "
                           "locked@cineexcel.local / Locked@123 (bị khóa)."),
        ("Ghi chú", "Mỗi test case được chạy trên bản sao database tạm và được đặt lại trước mỗi case, "
                    "nên chạy lại nhiều lần vẫn cho kết quả như nhau và không làm bẩn data/database.xlsx thật."),
    ]
    for index, (label, value) in enumerate(guide, start=3):
        doc.cell(row=index, column=1, value=label).font = Font(bold=True)
        cell = doc.cell(row=index, column=2, value=value)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        doc.row_dimensions[index].height = 40

    ws = wb.create_sheet("TestCases")
    for col_index, (title, width) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_index, value=title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(col_index)].width = width
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"

    band = PatternFill("solid", fgColor="F3F4F6")
    for row_index, case in enumerate(CASES, start=2):
        for col_index, (title, _width) in enumerate(COLUMNS, start=1):
            value = case[title]
            cell = ws.cell(row=row_index, column=col_index, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = BORDER
            if row_index % 2 == 0:
                cell.fill = band
        ws.row_dimensions[row_index].height = 92

    ws.auto_filter.ref = f"A1:F{len(CASES) + 1}"

    # Ẩn 3 cột mô tả (Mã, Module, Mô tả) — Excel chỉ hiện input | output | trạng thái.
    # Tool vẫn đọc bình thường các cột ẩn này.
    for column_letter in ("A", "B", "C"):
        ws.column_dimensions[column_letter].hidden = True

    wb.save(OUTPUT)
    print(f"Đã tạo {OUTPUT} với {len(CASES)} test case hộp đen.")
    for module in dict.fromkeys(case["Module"] for case in CASES):
        count = sum(1 for case in CASES if case["Module"] == module)
        print(f"  - {module}: {count}")


if __name__ == "__main__":
    build()

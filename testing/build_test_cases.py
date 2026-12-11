"""Sinh file Excel test case cho app CineExcel.

Chạy:
    python build_test_cases.py

Kết quả: test-cases-cineexcel.xlsx (cùng thư mục).

Mỗi test case được thiết kế bám theo một nhánh cụ thể trong
cineexcel/services/*.py nên có thể dùng làm tài liệu kiểm thử hộp trắng.
Các cột Auto/Method/Path/FormData/... là phần "máy đọc được" để
test_case_runner.py thực thi tự động.
"""

from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUTPUT = Path(__file__).resolve().parent / "test-cases-cineexcel.xlsx"

# ----------------------------------------------------------------------
# Định nghĩa cột
# ----------------------------------------------------------------------
COLUMNS = [
    ("TC_ID", 12),
    ("Module", 20),
    ("TenTestcase", 42),
    ("Loai", 11),
    ("KyThuat", 18),
    ("DoUuTien", 10),
    ("TienDieuKien", 34),
    ("DuLieuDauVao", 40),
    ("BuocThucHien", 44),
    ("KetQuaMongDoi", 40),
    ("Auto", 7),
    ("Session", 9),
    ("Method", 8),
    ("Path", 34),
    ("FormData", 46),
    ("CsrfPath", 18),
    ("ExpectStatus", 12),
    ("ExpectText", 34),
    ("ExpectTextAny", 34),
    ("ExpectNotText", 26),
    ("ExpectUrl", 26),
    ("GhiChu", 40),
]

DEFAULT_DB = "..\\cineexcel-movie-app\\data\\database.xlsx"


def case(
    tc_id: str,
    module: str,
    name: str,
    *,
    loai: str = "Positive",
    ky_thuat: str = "Branch",
    uu_tien: str = "Cao",
    tien_dk: str = "",
    dau_vao: str = "",
    buoc: str = "",
    mong_doi: str = "",
    auto: int = 1,
    session: str = "none",
    method: str = "GET",
    path: str = "/",
    form: dict | None = None,
    csrf: str = "",
    status: int = 200,
    text: str = "",
    text_any: str = "",
    not_text: str = "",
    url: str = "",
    ghi_chu: str = "",
) -> dict:
    return {
        "TC_ID": tc_id,
        "Module": module,
        "TenTestcase": name,
        "Loai": loai,
        "KyThuat": ky_thuat,
        "DoUuTien": uu_tien,
        "TienDieuKien": tien_dk,
        "DuLieuDauVao": dau_vao,
        "BuocThucHien": buoc,
        "KetQuaMongDoi": mong_doi,
        "Auto": auto,
        "Session": session,
        "Method": method,
        "Path": path,
        "FormData": json.dumps(form, ensure_ascii=False) if form else "",
        "CsrfPath": csrf,
        "ExpectStatus": status,
        "ExpectText": text,
        "ExpectTextAny": text_any,
        "ExpectNotText": not_text,
        "ExpectUrl": url,
        "GhiChu": ghi_chu,
    }


REG_FORM = {
    "csrf_token": "{{csrf}}",
    "full_name": "{{name}}",
    "email": "{{email}}",
    "password": "MatKhau123",
    "confirm_password": "MatKhau123",
}


def reg_form(**overrides) -> dict:
    data = dict(REG_FORM)
    for key, value in overrides.items():
        if value is None:
            data.pop(key, None)
        else:
            data[key] = value
    return data


LOGIN_FORM = {
    "csrf_token": "{{csrf}}",
    "email": "demo@cineexcel.local",
    "password": "Demo@123",
}


def login_form(**overrides) -> dict:
    data = dict(LOGIN_FORM)
    for key, value in overrides.items():
        if value is None:
            data.pop(key, None)
        else:
            data[key] = value
    return data


CASES: list[dict] = [
    # ==================================================================
    # MODULE: ĐĂNG KÝ  (validate_registration + register_user)
    # ==================================================================
    case(
        "TC-REG-01", "Đăng ký", "Đăng ký thành công với dữ liệu hợp lệ",
        uu_tien="Cao", ky_thuat="Branch (happy path)",
        tien_dk="Email chưa tồn tại trong sheet Users",
        dau_vao="full_name=Nguyễn Văn Test; email=<email mới>; password=MatKhau123",
        buoc="1. Mở /register\n2. Nhập đủ 4 trường\n3. Bấm Đăng ký",
        mong_doi="Tạo user mới trong Excel, tự đăng nhập, hiện thông báo Đăng ký thành công",
        method="POST", path="/register", form=reg_form(), csrf="/register",
        text="Đăng ký thành công",
        ghi_chu="Phủ nhánh không lỗi của validate_registration()",
    ),
    case(
        "TC-REG-02", "Đăng ký", "Họ tên để trống",
        loai="Negative", ky_thuat="Branch",
        dau_vao="full_name=''",
        buoc="1. Mở /register\n2. Bỏ trống họ tên\n3. Bấm Đăng ký",
        mong_doi="Báo lỗi: Họ tên phải có ít nhất 2 ký tự.",
        method="POST", path="/register", form=reg_form(full_name=""), csrf="/register",
        text="Họ tên phải có ít nhất 2 ký tự.",
        ghi_chu="Nhánh len(clean_name) < 2",
    ),
    case(
        "TC-REG-03", "Đăng ký", "Họ tên 1 ký tự (biên dưới - 1)",
        loai="Boundary", ky_thuat="Boundary value",
        dau_vao="full_name='A'",
        buoc="1. Mở /register\n2. Nhập họ tên 1 ký tự\n3. Bấm Đăng ký",
        mong_doi="Báo lỗi: Họ tên phải có ít nhất 2 ký tự.",
        method="POST", path="/register", form=reg_form(full_name="A"), csrf="/register",
        text="Họ tên phải có ít nhất 2 ký tự.",
        ghi_chu="Kiểm tra biên dưới của độ dài họ tên",
    ),
    case(
        "TC-REG-04", "Đăng ký", "Họ tên đúng 2 ký tự (biên dưới)",
        loai="Boundary", ky_thuat="Boundary value",
        dau_vao="full_name='An'",
        buoc="1. Mở /register\n2. Nhập họ tên đúng 2 ký tự\n3. Bấm Đăng ký",
        mong_doi="Đăng ký thành công",
        method="POST", path="/register", form=reg_form(full_name="An"), csrf="/register",
        text="Đăng ký thành công",
        ghi_chu="Giá trị biên dưới hợp lệ (len == 2)",
    ),
    case(
        "TC-REG-05", "Đăng ký", "Họ tên 80 ký tự (biên trên)",
        loai="Boundary", ky_thuat="Boundary value",
        dau_vao="full_name gồm đúng 80 ký tự",
        buoc="1. Mở /register\n2. Nhập họ tên 80 ký tự\n3. Bấm Đăng ký",
        mong_doi="Đăng ký thành công",
        method="POST", path="/register", form=reg_form(full_name="{{name80}}"), csrf="/register",
        text="Đăng ký thành công",
        ghi_chu="Giá trị biên trên hợp lệ (len == 80)",
    ),
    case(
        "TC-REG-06", "Đăng ký", "Họ tên 81 ký tự (biên trên + 1)",
        loai="Boundary", ky_thuat="Boundary value",
        dau_vao="full_name gồm 81 ký tự",
        buoc="1. Mở /register\n2. Nhập họ tên 81 ký tự\n3. Bấm Đăng ký",
        mong_doi="Báo lỗi: Họ tên không được dài quá 80 ký tự.",
        method="POST", path="/register", form=reg_form(full_name="{{name81}}"), csrf="/register",
        text="Họ tên không được dài quá 80 ký tự.",
        ghi_chu="Nhánh elif len(clean_name) > MAX_FULL_NAME_LENGTH",
    ),
    case(
        "TC-REG-07", "Đăng ký", "Email để trống",
        loai="Negative", ky_thuat="Branch",
        dau_vao="email=''",
        buoc="1. Mở /register\n2. Bỏ trống email\n3. Bấm Đăng ký",
        mong_doi="Báo lỗi: Vui lòng nhập email.",
        method="POST", path="/register", form=reg_form(email=""), csrf="/register",
        text="Vui lòng nhập email.",
        ghi_chu="Nhánh if not clean_email",
    ),
    case(
        "TC-REG-08", "Đăng ký", "Email sai định dạng (không có @)",
        loai="Negative", ky_thuat="Branch",
        dau_vao="email='abc'",
        buoc="1. Mở /register\n2. Nhập email 'abc'\n3. Bấm Đăng ký",
        mong_doi="Báo lỗi: Email chưa đúng định dạng...",
        method="POST", path="/register", form=reg_form(email="abc"), csrf="/register",
        text="Email chưa đúng định dạng",
        ghi_chu="Nhánh not is_valid_email()",
    ),
    case(
        "TC-REG-09", "Đăng ký", "Email sai định dạng (thiếu phần tên miền)",
        loai="Negative", ky_thuat="Branch",
        dau_vao="email='a@b'",
        buoc="1. Mở /register\n2. Nhập email 'a@b'\n3. Bấm Đăng ký",
        mong_doi="Báo lỗi: Email chưa đúng định dạng...",
        method="POST", path="/register", form=reg_form(email="a@b"), csrf="/register",
        text="Email chưa đúng định dạng",
        ghi_chu="EMAIL_PATTERN yêu cầu có dấu chấm ở phần tên miền",
    ),
    case(
        "TC-REG-10", "Đăng ký", "Email đã tồn tại trong hệ thống",
        loai="Negative", ky_thuat="Branch",
        tien_dk="Tài khoản demo@cineexcel.local đã có trong sheet Users",
        dau_vao="email='demo@cineexcel.local'",
        buoc="1. Mở /register\n2. Nhập email đã đăng ký\n3. Bấm Đăng ký",
        mong_doi="Báo lỗi: Email này đã được đăng ký...",
        method="POST", path="/register", form=reg_form(email="demo@cineexcel.local"), csrf="/register",
        text="Email này đã được đăng ký",
        ghi_chu="Nhánh clean_email in existing_emails",
    ),
    case(
        "TC-REG-11", "Đăng ký", "Email trùng nhưng viết hoa và có khoảng trắng",
        loai="Negative", ky_thuat="Condition / normalize",
        tien_dk="Tài khoản demo@cineexcel.local đã tồn tại",
        dau_vao="email='  DEMO@CineExcel.Local  '",
        buoc="1. Mở /register\n2. Nhập email viết hoa kèm khoảng trắng\n3. Bấm Đăng ký",
        mong_doi="Chuẩn hóa email rồi phát hiện trùng, báo Email này đã được đăng ký",
        method="POST", path="/register",
        form=reg_form(email="  DEMO@CineExcel.Local  "), csrf="/register",
        text="Email này đã được đăng ký",
        ghi_chu="Kiểm tra normalize_email(): strip + lower trước khi so sánh",
    ),
    case(
        "TC-REG-12", "Đăng ký", "Mật khẩu 7 ký tự (biên dưới - 1)",
        loai="Boundary", ky_thuat="Boundary value",
        dau_vao="password='1234567'; confirm='1234567'",
        buoc="1. Mở /register\n2. Nhập mật khẩu 7 ký tự\n3. Bấm Đăng ký",
        mong_doi="Báo lỗi: Mật khẩu phải có ít nhất 8 ký tự.",
        method="POST", path="/register",
        form=reg_form(password="1234567", confirm_password="1234567"), csrf="/register",
        text="Mật khẩu phải có ít nhất 8 ký tự.",
        ghi_chu="Nhánh len(password) < MIN_PASSWORD_LENGTH",
    ),
    case(
        "TC-REG-13", "Đăng ký", "Mật khẩu đúng 8 ký tự (biên dưới)",
        loai="Boundary", ky_thuat="Boundary value",
        dau_vao="password='12345678'; confirm='12345678'",
        buoc="1. Mở /register\n2. Nhập mật khẩu 8 ký tự\n3. Bấm Đăng ký",
        mong_doi="Đăng ký thành công",
        method="POST", path="/register",
        form=reg_form(password="12345678", confirm_password="12345678"), csrf="/register",
        text="Đăng ký thành công",
        ghi_chu="Biên dưới hợp lệ (len == 8)",
    ),
    case(
        "TC-REG-14", "Đăng ký", "Nhập lại mật khẩu không khớp",
        loai="Negative", ky_thuat="Branch",
        dau_vao="password='MatKhau123'; confirm='MatKhau124'",
        buoc="1. Mở /register\n2. Nhập 2 mật khẩu khác nhau\n3. Bấm Đăng ký",
        mong_doi="Báo lỗi: Mật khẩu nhập lại chưa khớp với mật khẩu.",
        method="POST", path="/register",
        form=reg_form(password="MatKhau123", confirm_password="MatKhau124"), csrf="/register",
        text="Mật khẩu nhập lại chưa khớp với mật khẩu.",
        ghi_chu="Nhánh password != confirm_password",
    ),
    case(
        "TC-REG-15", "Đăng ký", "Nhiều lỗi cùng lúc (gộp thông báo)",
        loai="Negative", ky_thuat="Condition coverage",
        dau_vao="full_name='A'; email=''; password='123'; confirm='456'",
        buoc="1. Mở /register\n2. Nhập dữ liệu sai ở cả 4 trường\n3. Bấm Đăng ký",
        mong_doi="Hiển thị đồng thời cả 4 thông báo lỗi",
        method="POST", path="/register",
        form=reg_form(full_name="A", email="", password="123", confirm_password="456"),
        csrf="/register",
        text="Họ tên phải có ít nhất 2 ký tự.||Vui lòng nhập email.||"
             "Mật khẩu phải có ít nhất 8 ký tự.||Mật khẩu nhập lại chưa khớp với mật khẩu.",
        ghi_chu="Kiểm tra errors được cộng dồn chứ không dừng ở lỗi đầu tiên",
    ),
    case(
        "TC-REG-16", "Đăng ký", "Gửi form thiếu CSRF token",
        loai="Security", ky_thuat="Security / CSRF", uu_tien="Cao",
        dau_vao="FormData không có csrf_token",
        buoc="1. Gửi POST /register không kèm csrf_token",
        mong_doi="HTTP 400, thông báo Phiên làm việc đã hết hạn",
        method="POST", path="/register", form=reg_form(csrf_token=None), csrf="",
        status=400, text="Phiên làm việc đã hết hạn",
        ghi_chu="Nhánh check_csrf(): expected hoặc supplied rỗng",
    ),
    case(
        "TC-REG-17", "Đăng ký", "Mật khẩu và nhập lại đều rỗng",
        loai="Negative", ky_thuat="Condition coverage",
        dau_vao="password=''; confirm=''",
        buoc="1. Mở /register\n2. Để trống cả 2 ô mật khẩu\n3. Bấm Đăng ký",
        mong_doi="Chỉ báo lỗi độ dài mật khẩu, không báo lỗi không khớp",
        method="POST", path="/register",
        form=reg_form(password="", confirm_password=""), csrf="/register",
        text="Mật khẩu phải có ít nhất 8 ký tự.",
        not_text="chưa khớp",
        ghi_chu="Hai giá trị bằng nhau nên nhánh lệch mật khẩu không chạy",
    ),
    case(
        "TC-REG-18", "Đăng ký", "Họ tên chỉ gồm khoảng trắng",
        loai="Boundary", ky_thuat="Condition / trim",
        dau_vao="full_name='   '",
        buoc="1. Mở /register\n2. Nhập họ tên toàn khoảng trắng\n3. Bấm Đăng ký",
        mong_doi="Chuỗi được trim về rỗng nên báo lỗi họ tên",
        method="POST", path="/register", form=reg_form(full_name="   "), csrf="/register",
        text="Họ tên phải có ít nhất 2 ký tự.",
        ghi_chu="Kiểm tra full_name.strip() trước khi đo độ dài",
    ),
    # ==================================================================
    # MODULE: ĐĂNG NHẬP  (authenticate_user + route /login)
    # ==================================================================
    case(
        "TC-LOG-01", "Đăng nhập", "Đăng nhập đúng tài khoản người dùng",
        tien_dk="Tài khoản demo@cineexcel.local tồn tại, đang hoạt động",
        dau_vao="email=demo@cineexcel.local; password=Demo@123",
        buoc="1. Mở /login\n2. Nhập đúng email + mật khẩu\n3. Bấm Đăng nhập",
        mong_doi="Đăng nhập thành công, hiện Xin chào, nav có Đăng xuất",
        method="POST", path="/login", form=login_form(), csrf="/login",
        text="Xin chào",
        ghi_chu="Nhánh đăng nhập thành công, cập nhật last_login_at",
    ),
    case(
        "TC-LOG-02", "Đăng nhập", "Email để trống",
        loai="Negative", ky_thuat="Branch",
        dau_vao="email=''; password='Demo@123'",
        buoc="1. Mở /login\n2. Bỏ trống email\n3. Bấm Đăng nhập",
        mong_doi="Báo lỗi: Vui lòng nhập đầy đủ email và mật khẩu.",
        method="POST", path="/login",
        form=login_form(email=""), csrf="/login",
        text="Vui lòng nhập đầy đủ email và mật khẩu.",
        ghi_chu="Nhánh if not clean_email or not password",
    ),
    case(
        "TC-LOG-03", "Đăng nhập", "Mật khẩu để trống",
        loai="Negative", ky_thuat="Branch",
        dau_vao="email=demo@cineexcel.local; password=''",
        buoc="1. Mở /login\n2. Bỏ trống mật khẩu\n3. Bấm Đăng nhập",
        mong_doi="Báo lỗi: Vui lòng nhập đầy đủ email và mật khẩu.",
        method="POST", path="/login",
        form=login_form(password=""), csrf="/login",
        text="Vui lòng nhập đầy đủ email và mật khẩu.",
        ghi_chu="Cùng nhánh với TC-LOG-02 nhưng điều kiện thứ hai của or",
    ),
    case(
        "TC-LOG-04", "Đăng nhập", "Email và mật khẩu đều để trống",
        loai="Negative", ky_thuat="Condition coverage",
        dau_vao="email=''; password=''",
        buoc="1. Mở /login\n2. Để trống cả hai\n3. Bấm Đăng nhập",
        mong_doi="Báo lỗi: Vui lòng nhập đầy đủ email và mật khẩu.",
        method="POST", path="/login",
        form=login_form(email="", password=""), csrf="/login",
        text="Vui lòng nhập đầy đủ email và mật khẩu.",
        ghi_chu="Cả hai vế của điều kiện or đều đúng",
    ),
    case(
        "TC-LOG-05", "Đăng nhập", "Sai mật khẩu",
        loai="Negative", ky_thuat="Branch",
        dau_vao="email=demo@cineexcel.local; password=SaiMatKhau",
        buoc="1. Mở /login\n2. Nhập đúng email, sai mật khẩu\n3. Bấm Đăng nhập",
        mong_doi="Báo lỗi: Email hoặc mật khẩu không đúng.",
        method="POST", path="/login",
        form=login_form(password="SaiMatKhau"), csrf="/login",
        text="Email hoặc mật khẩu không đúng.",
        ghi_chu="Nhánh verify_password() trả False",
    ),
    case(
        "TC-LOG-06", "Đăng nhập", "Email không tồn tại trong hệ thống",
        loai="Negative", ky_thuat="Branch",
        dau_vao="email=khongton tai@cineexcel.local; password=Demo@123",
        buoc="1. Mở /login\n2. Nhập email chưa đăng ký\n3. Bấm Đăng nhập",
        mong_doi="Báo cùng một thông báo chung, không tiết lộ email có tồn tại hay không",
        method="POST", path="/login",
        form=login_form(email="khongtontai@cineexcel.local"), csrf="/login",
        text="Email hoặc mật khẩu không đúng.",
        ghi_chu="Nhánh user is None dùng chung thông báo với sai mật khẩu",
    ),
    case(
        "TC-LOG-07", "Đăng nhập", "Email viết hoa kèm khoảng trắng, mật khẩu đúng",
        loai="Positive", ky_thuat="Condition / normalize",
        dau_vao="email='  DEMO@CINEEXCEL.LOCAL  '; password=Demo@123",
        buoc="1. Mở /login\n2. Nhập email viết hoa + khoảng trắng\n3. Bấm Đăng nhập",
        mong_doi="Đăng nhập thành công nhờ chuẩn hóa email",
        method="POST", path="/login",
        form=login_form(email="  DEMO@CINEEXCEL.LOCAL  "), csrf="/login",
        text="Xin chào",
        ghi_chu="Kiểm tra nhánh normalize_email() trong authenticate_user()",
    ),
    case(
        "TC-LOG-08", "Đăng nhập", "Tài khoản đang bị khóa (is_active = 0)",
        loai="Negative", ky_thuat="Branch",
        tien_dk="Tài khoản locked@cineexcel.local có is_active = 0",
        dau_vao="email=locked@cineexcel.local; password=Locked@123",
        buoc="1. Mở /login\n2. Nhập đúng thông tin tài khoản bị khóa\n3. Bấm Đăng nhập",
        mong_doi="Báo lỗi: Tài khoản của bạn đang bị khóa...",
        method="POST", path="/login",
        form=login_form(email="locked@cineexcel.local", password="Locked@123"),
        csrf="/login",
        text="Tài khoản của bạn đang bị khóa",
        ghi_chu="Nhánh int(is_active) != 1 sau khi mật khẩu đã đúng",
    ),
    case(
        "TC-LOG-09", "Đăng nhập", "Đăng nhập tài khoản quản trị",
        tien_dk="Tài khoản admin@cineexcel.local tồn tại",
        dau_vao="email=admin@cineexcel.local; password=Admin@123",
        buoc="1. Mở /login\n2. Nhập tài khoản admin\n3. Bấm Đăng nhập",
        mong_doi="Đăng nhập thành công, menu hiện mục Quản trị",
        method="POST", path="/login",
        form=login_form(email="admin@cineexcel.local", password="Admin@123"),
        csrf="/login",
        text="Quản trị",
        ghi_chu="Nhánh role == admin được template hiển thị menu",
    ),
    case(
        "TC-LOG-10", "Đăng nhập", "Người dùng thường truy cập /admin",
        loai="Security", ky_thuat="Authorization", uu_tien="Cao",
        tien_dk="Đã đăng nhập bằng tài khoản demo (role=user)",
        dau_vao="Truy cập GET /admin",
        buoc="1. Đăng nhập user thường\n2. Mở /admin",
        mong_doi="HTTP 403 - Không có quyền truy cập",
        session="user", method="GET", path="/admin", status=403,
        ghi_chu="Nhánh is_admin() trả False trong admin_required",
    ),
    case(
        "TC-LOG-11", "Đăng nhập", "Chưa đăng nhập truy cập /profile",
        loai="Security", ky_thuat="Authorization",
        dau_vao="Chưa có session, mở /profile",
        buoc="1. Không đăng nhập\n2. Mở /profile",
        mong_doi="Chuyển về /login kèm thông báo Hãy đăng nhập để tiếp tục.",
        method="GET", path="/profile",
        text="Hãy đăng nhập để tiếp tục.",
        ghi_chu="Nhánh current_user is None trong login_required",
    ),
    case(
        "TC-LOG-12", "Đăng nhập", "Quản trị viên mở trang quản trị",
        tien_dk="Đã đăng nhập bằng tài khoản admin",
        dau_vao="Truy cập GET /admin",
        buoc="1. Đăng nhập admin\n2. Mở /admin",
        mong_doi="HTTP 200, hiện bảng thống kê và danh sách phim",
        session="admin", method="GET", path="/admin", status=200,
        text="Quản trị",
        ghi_chu="Nhánh is_admin() trả True",
    ),
    case(
        "TC-LOG-13", "Đăng nhập", "Email chứa chuỗi tấn công SQL Injection",
        loai="Security", ky_thuat="Security / injection",
        dau_vao="email=\"' OR 1=1 --\"; password=batky",
        buoc="1. Mở /login\n2. Nhập chuỗi injection vào email\n3. Bấm Đăng nhập",
        mong_doi="Không đăng nhập được, báo Email hoặc mật khẩu không đúng.",
        method="POST", path="/login",
        form=login_form(email="' OR 1=1 --", password="batky"), csrf="/login",
        text="Email hoặc mật khẩu không đúng.",
        ghi_chu="Dữ liệu chỉ là chuỗi trong Excel, không nối SQL",
    ),
    case(
        "TC-LOG-14", "Đăng nhập", "Mật khẩu đúng nhưng có khoảng trắng ở cuối",
        loai="Negative", ky_thuat="Boundary / trim",
        dau_vao="email=demo@cineexcel.local; password='Demo@123 '",
        buoc="1. Mở /login\n2. Nhập mật khẩu kèm dấu cách cuối\n3. Bấm Đăng nhập",
        mong_doi="Báo Email hoặc mật khẩu không đúng (mật khẩu không được trim)",
        method="POST", path="/login",
        form=login_form(password="Demo@123 "), csrf="/login",
        text="Email hoặc mật khẩu không đúng.",
        ghi_chu="Đối chiếu: email được trim nhưng password thì không",
    ),
    # ==================================================================
    # MODULE: TÌM KIẾM PHIM  (filter_movies + paginate)
    # ==================================================================
    case(
        "TC-SRC-01", "Tìm kiếm phim", "Tìm theo tên phim có kết quả",
        ky_thuat="Branch",
        dau_vao="q='sao hỏa'",
        buoc="1. Mở /movies\n2. Nhập từ khóa sao hỏa\n3. Bấm Lọc phim",
        mong_doi="Danh sách có phim Tín Hiệu Từ Sao Hỏa",
        method="GET", path="/movies?q=sao hỏa",
        text="Tín Hiệu Từ Sao Hỏa",
        ghi_chu="Nhánh clean_query khác rỗng, so khớp không phân biệt hoa thường",
    ),
    case(
        "TC-SRC-02", "Tìm kiếm phim", "Tìm theo tên đạo diễn",
        ky_thuat="Branch",
        dau_vao="q='Phạm Anh Tuấn'",
        buoc="1. Mở /movies\n2. Nhập tên đạo diễn\n3. Bấm Lọc phim",
        mong_doi="Tìm được phim của đạo diễn đó",
        method="GET", path="/movies?q=Phạm Anh Tuấn",
        text="Tín Hiệu Từ Sao Hỏa",
        ghi_chu="_searchable_text() gộp cả director và cast",
    ),
    case(
        "TC-SRC-03", "Tìm kiếm phim", "Từ khóa không có kết quả",
        loai="Negative", ky_thuat="Branch",
        dau_vao="q='zzzzz'",
        buoc="1. Mở /movies\n2. Nhập từ khóa không tồn tại\n3. Bấm Lọc phim",
        mong_doi="Hiện trạng thái Không tìm thấy phim phù hợp",
        method="GET", path="/movies?q=zzzzz",
        text="Không tìm thấy phim phù hợp",
        ghi_chu="Danh sách sau khi lọc rỗng",
    ),
    case(
        "TC-SRC-04", "Tìm kiếm phim", "Lọc theo thể loại Hài",
        ky_thuat="Branch",
        dau_vao="genre='Hài'",
        buoc="1. Mở /movies\n2. Chọn thể loại Hài\n3. Bấm Lọc phim",
        mong_doi="Chỉ hiện phim thể loại Hài, không rỗng",
        method="GET", path="/movies?genre=Hài",
        not_text="Không tìm thấy phim phù hợp",
        ghi_chu="Nhánh clean_genre khác rỗng",
    ),
    case(
        "TC-SRC-05", "Tìm kiếm phim", "Sắp xếp theo điểm đánh giá",
        ky_thuat="Branch",
        dau_vao="sort='rating'",
        buoc="1. Mở /movies\n2. Chọn sắp xếp Đánh giá cao nhất",
        mong_doi="Trang trả 200 và danh sách được sắp xếp",
        method="GET", path="/movies?sort=rating",
        ghi_chu="Nhánh sort == 'rating'",
    ),
    case(
        "TC-SRC-06", "Tìm kiếm phim", "Số trang bằng 0 (biên dưới)",
        loai="Boundary", ky_thuat="Boundary value",
        dau_vao="page=0",
        buoc="1. Mở /movies?page=0",
        mong_doi="Trang bị kẹp về 1, không lỗi",
        method="GET", path="/movies?page=0",
        ghi_chu="paginate(): current_page = min(max(1, page), total_pages)",
    ),
    case(
        "TC-SRC-07", "Tìm kiếm phim", "Số trang không phải số",
        loai="Negative", ky_thuat="Error handling",
        dau_vao="page=abc",
        buoc="1. Mở /movies?page=abc",
        mong_doi="Route bắt ValueError và quay về trang 1",
        method="GET", path="/movies?page=abc",
        ghi_chu="Khối try/except ValueError trong routes.movie_list()",
    ),
    case(
        "TC-SRC-08", "Tìm kiếm phim", "Số trang vượt quá tổng số trang",
        loai="Boundary", ky_thuat="Boundary value",
        dau_vao="page=999",
        buoc="1. Mở /movies?page=999",
        mong_doi="Trang bị kẹp về trang cuối, không lỗi",
        method="GET", path="/movies?page=999",
        ghi_chu="Nhánh page > total_pages trong paginate()",
    ),
    case(
        "TC-SRC-09", "Tìm kiếm phim", "Tham số sắp xếp không hợp lệ",
        loai="Negative", ky_thuat="Error handling",
        dau_vao="sort='khong_hop_le'",
        buoc="1. Mở /movies?sort=khong_hop_le",
        mong_doi="Route thay bằng popular, trang vẫn 200",
        method="GET", path="/movies?sort=khong_hop_le",
        ghi_chu="if sort not in SORT_OPTIONS: sort = 'popular'",
    ),
    # ==================================================================
    # MODULE: ĐÁNH GIÁ PHIM  (validate_review + add_or_update_review)
    # ==================================================================
    case(
        "TC-REV-01", "Đánh giá phim", "Gửi đánh giá mới 5 sao",
        ky_thuat="Branch",
        tien_dk="Đã đăng nhập demo; phim id=5 chưa được demo đánh giá",
        dau_vao="rating=5; comment='Phim rất đáng xem'",
        buoc="1. Đăng nhập\n2. Mở /movies/5\n3. Chọn 5 sao, nhập bình luận, Gửi",
        mong_doi="Tạo đánh giá mới (hoặc cập nhật nếu đã có), hiện thông báo thành công",
        session="user", method="POST", path="/movies/5/reviews", csrf="/movies/5",
        form={"csrf_token": "{{csrf}}", "rating": "5", "comment": "Phim rất đáng xem"},
        text_any="Cảm ơn bạn đã đánh giá phim!||Đã cập nhật đánh giá của bạn.",
        ghi_chu="Nhánh tạo mới; chạy lại sẽ đi nhánh cập nhật nên chấp nhận cả hai",
    ),
    case(
        "TC-REV-02", "Đánh giá phim", "Cập nhật đánh giá đã tồn tại",
        ky_thuat="Branch",
        tien_dk="demo đã có đánh giá cho phim id=3 (dữ liệu seed)",
        dau_vao="rating=4",
        buoc="1. Đăng nhập\n2. Mở /movies/3\n3. Gửi đánh giá 4 sao",
        mong_doi="Không tạo dòng mới, cập nhật dòng cũ, báo Đã cập nhật đánh giá",
        session="user", method="POST", path="/movies/3/reviews", csrf="/movies/3",
        form={"csrf_token": "{{csrf}}", "rating": "4", "comment": "Đánh giá cập nhật"},
        text="Đã cập nhật đánh giá của bạn.",
        ghi_chu="Nhánh tìm thấy review cùng user_id + movie_id",
    ),
    case(
        "TC-REV-03", "Đánh giá phim", "Điểm đánh giá bằng 0 (biên dưới - 1)",
        loai="Boundary", ky_thuat="Boundary value",
        dau_vao="rating=0",
        buoc="1. Đăng nhập\n2. Gửi đánh giá 0 sao",
        mong_doi="Báo lỗi: Hãy chọn điểm đánh giá từ 1 đến 5 sao.",
        session="user", method="POST", path="/movies/5/reviews", csrf="/movies/5",
        form={"csrf_token": "{{csrf}}", "rating": "0", "comment": ""},
        text="Hãy chọn điểm đánh giá từ 1 đến 5 sao.",
        ghi_chu="Nhánh clean_rating < 1",
    ),
    case(
        "TC-REV-04", "Đánh giá phim", "Điểm đánh giá bằng 6 (biên trên + 1)",
        loai="Boundary", ky_thuat="Boundary value",
        dau_vao="rating=6",
        buoc="1. Đăng nhập\n2. Gửi đánh giá 6 sao",
        mong_doi="Báo lỗi: Hãy chọn điểm đánh giá từ 1 đến 5 sao.",
        session="user", method="POST", path="/movies/5/reviews", csrf="/movies/5",
        form={"csrf_token": "{{csrf}}", "rating": "6", "comment": ""},
        text="Hãy chọn điểm đánh giá từ 1 đến 5 sao.",
        ghi_chu="Nhánh clean_rating > 5",
    ),
    case(
        "TC-REV-05", "Đánh giá phim", "Điểm đánh giá không phải số",
        loai="Negative", ky_thuat="Error handling",
        dau_vao="rating='abc'",
        buoc="1. Đăng nhập\n2. Gửi đánh giá với giá trị không phải số",
        mong_doi="Báo lỗi: Hãy chọn điểm đánh giá từ 1 đến 5 sao.",
        session="user", method="POST", path="/movies/5/reviews", csrf="/movies/5",
        form={"csrf_token": "{{csrf}}", "rating": "abc", "comment": ""},
        text="Hãy chọn điểm đánh giá từ 1 đến 5 sao.",
        ghi_chu="Khối try/except ValueError đặt clean_rating = 0",
    ),
    case(
        "TC-REV-06", "Đánh giá phim", "Bình luận 501 ký tự (vượt giới hạn)",
        loai="Boundary", ky_thuat="Boundary value",
        dau_vao="comment gồm 501 ký tự",
        buoc="1. Đăng nhập\n2. Gửi bình luận 501 ký tự",
        mong_doi="Báo lỗi: Bình luận không được dài quá 500 ký tự.",
        session="user", method="POST", path="/movies/5/reviews", csrf="/movies/5",
        form={"csrf_token": "{{csrf}}", "rating": "5", "comment": "{{comment501}}"},
        text="Bình luận không được dài quá 500 ký tự.",
        ghi_chu="Nhánh len(clean_comment) > MAX_COMMENT_LENGTH",
    ),
    case(
        "TC-REV-07", "Đánh giá phim", "Bình luận đúng 500 ký tự (biên trên)",
        loai="Boundary", ky_thuat="Boundary value",
        dau_vao="comment gồm 500 ký tự",
        buoc="1. Đăng nhập\n2. Gửi bình luận 500 ký tự",
        mong_doi="Chấp nhận, lưu đánh giá thành công",
        session="user", method="POST", path="/movies/5/reviews", csrf="/movies/5",
        form={"csrf_token": "{{csrf}}", "rating": "5", "comment": "{{comment500}}"},
        text_any="Cảm ơn bạn đã đánh giá phim!||Đã cập nhật đánh giá của bạn.",
        ghi_chu="Giá trị biên trên hợp lệ",
    ),
    # ==================================================================
    # MODULE: XEM SAU  (toggle_watchlist)
    # ==================================================================
    case(
        "TC-WL-01", "Xem sau", "Bật/tắt lưu phim vào danh sách xem sau",
        ky_thuat="Branch",
        tien_dk="Đã đăng nhập demo",
        dau_vao="POST /movies/7/watchlist",
        buoc="1. Đăng nhập\n2. Mở /movies/7\n3. Bấm Lưu xem sau",
        mong_doi="Lần đầu thêm vào danh sách, lần sau xóa khỏi danh sách",
        session="user", method="POST", path="/movies/7/watchlist", csrf="/movies/7",
        form={"csrf_token": "{{csrf}}"},
        text_any="Đã thêm phim vào danh sách xem sau.||Đã xóa phim khỏi danh sách xem sau.",
        ghi_chu="Hàm toggle: chạy lặp lại sẽ đảo trạng thái nên chấp nhận cả hai",
    ),
    case(
        "TC-WL-02", "Xem sau", "Lưu phim không tồn tại",
        loai="Negative", ky_thuat="Error handling",
        tien_dk="Đã đăng nhập demo",
        dau_vao="POST /movies/9999/watchlist",
        buoc="1. Đăng nhập\n2. Gửi POST tới phim id=9999",
        mong_doi="HTTP 404 - không tìm thấy phim",
        session="user", method="POST", path="/movies/9999/watchlist", csrf="/",
        form={"csrf_token": "{{csrf}}"}, status=404,
        ghi_chu="Nhánh get_by_id(...) is None trước khi gọi service",
    ),
    case(
        "TC-WL-03", "Xem sau", "Chưa đăng nhập đã bấm lưu phim",
        loai="Security", ky_thuat="Authorization",
        dau_vao="POST /movies/7/watchlist không có session",
        buoc="1. Không đăng nhập\n2. Gửi POST lưu phim",
        mong_doi="Chuyển về trang đăng nhập kèm thông báo",
        method="POST", path="/movies/7/watchlist",
        text="Hãy đăng nhập để tiếp tục.",
        ghi_chu="login_required chạy trước check_csrf",
    ),
    # ==================================================================
    # MODULE: BẢO MẬT
    # ==================================================================
    case(
        "TC-SEC-01", "Bảo mật", "Đăng nhập thiếu CSRF token",
        loai="Security", ky_thuat="Security / CSRF",
        dau_vao="POST /login không kèm csrf_token",
        buoc="1. Gửi POST /login thiếu token",
        mong_doi="HTTP 400, thông báo Phiên làm việc đã hết hạn",
        method="POST", path="/login", form=login_form(csrf_token=None), csrf="",
        status=400, text="Phiên làm việc đã hết hạn",
        ghi_chu="check_csrf() từ chối khi session chưa có token",
    ),
    case(
        "TC-SEC-02", "Bảo mật", "Chặn open redirect qua tham số next",
        loai="Security", ky_thuat="Security / open redirect",
        dau_vao="next=https://evil.example",
        buoc="1. Mở /login?next=https://evil.example\n2. Đăng nhập đúng",
        mong_doi="Chỉ chuyển về trang chủ nội bộ, không sang domain ngoài",
        method="POST", path="/login?next=https://evil.example",
        form=login_form(), csrf="/login",
        url="{{base}}/",
        ghi_chu="Nhánh _safe_next_url() loại bỏ URL ngoài",
    ),
    case(
        "TC-SEC-03", "Bảo mật", "Chưa đăng nhập mở trang xem phim",
        loai="Security", ky_thuat="Authorization",
        dau_vao="GET /watch/3 không có session",
        buoc="1. Không đăng nhập\n2. Mở /watch/3",
        mong_doi="Chuyển về trang đăng nhập",
        method="GET", path="/watch/3",
        text="Hãy đăng nhập để tiếp tục.",
        ghi_chu="login_required trên route /watch/<id>",
    ),
    case(
        "TC-SEC-04", "Bảo mật", "Người dùng thường gọi API xóa phim của admin",
        loai="Security", ky_thuat="Authorization", uu_tien="Cao",
        tien_dk="Đã đăng nhập demo (role=user)",
        dau_vao="POST /admin/movies/1/delete",
        buoc="1. Đăng nhập user thường\n2. Gửi POST xóa phim",
        mong_doi="HTTP 403, phim không bị xóa",
        session="user", method="POST", path="/admin/movies/1/delete",
        form={"csrf_token": "{{csrf}}"}, csrf="/", status=403,
        ghi_chu="admin_required chặn trước khi vào thân route",
    ),
    # ==================================================================
    # MODULE: ĐỔI MẬT KHẨU  (auth_service.validate_password_change)
    # ==================================================================
    case(
        "TC-PWD-01", "Đổi mật khẩu", "Trang profile có form đổi mật khẩu",
        ky_thuat="UI / Branch",
        tien_dk="Đã đăng nhập tài khoản changepw@cineexcel.local",
        dau_vao="GET /profile",
        buoc="1. Đăng nhập\n2. Mở /profile",
        mong_doi="Hiện khối Đổi mật khẩu với 3 ô nhập",
        session="changepw", method="GET", path="/profile",
        text="Đổi mật khẩu",
        ghi_chu="Form POST /profile/password nằm trong profile.html",
    ),
    case(
        "TC-PWD-02", "Đổi mật khẩu", "Bỏ trống mật khẩu hiện tại",
        loai="Negative", ky_thuat="Branch",
        tien_dk="Đã đăng nhập changepw",
        dau_vao="current_password=''",
        buoc="1. Mở /profile\n2. Bỏ trống mật khẩu hiện tại\n3. Bấm Đổi mật khẩu",
        mong_doi="Báo: Vui lòng nhập đầy đủ mật khẩu hiện tại, mật khẩu mới và xác nhận.",
        session="changepw", method="POST", path="/profile/password", csrf="/profile",
        form={"csrf_token": "{{csrf}}", "current_password": "",
              "new_password": "MatKhauMoi@1", "confirm_password": "MatKhauMoi@1"},
        text="Vui lòng nhập đầy đủ mật khẩu hiện tại, mật khẩu mới và xác nhận.",
        ghi_chu="Nhánh if not current or not new or not confirm (return sớm)",
    ),
    case(
        "TC-PWD-03", "Đổi mật khẩu", "Sai mật khẩu hiện tại",
        loai="Negative", ky_thuat="Branch",
        tien_dk="Đã đăng nhập changepw",
        dau_vao="current_password='SaiMatKhau'",
        buoc="1. Mở /profile\n2. Nhập sai mật khẩu hiện tại\n3. Bấm Đổi mật khẩu",
        mong_doi="Báo: Mật khẩu hiện tại không đúng.",
        session="changepw", method="POST", path="/profile/password", csrf="/profile",
        form={"csrf_token": "{{csrf}}", "current_password": "SaiMatKhau",
              "new_password": "MatKhauMoi@1", "confirm_password": "MatKhauMoi@1"},
        text="Mật khẩu hiện tại không đúng.",
        ghi_chu="Nhánh verify_password() trả False",
    ),
    case(
        "TC-PWD-04", "Đổi mật khẩu", "Mật khẩu mới 7 ký tự (biên dưới - 1)",
        loai="Boundary", ky_thuat="Boundary value",
        tien_dk="Đã đăng nhập changepw",
        dau_vao="new_password='1234567'",
        buoc="1. Mở /profile\n2. Nhập mật khẩu mới 7 ký tự\n3. Bấm Đổi mật khẩu",
        mong_doi="Báo: Mật khẩu mới phải có ít nhất 8 ký tự.",
        session="changepw", method="POST", path="/profile/password", csrf="/profile",
        form={"csrf_token": "{{csrf}}", "current_password": "Change@123",
              "new_password": "1234567", "confirm_password": "1234567"},
        text="Mật khẩu mới phải có ít nhất 8 ký tự.",
        ghi_chu="validate_new_password(): len(new) < MIN_PASSWORD_LENGTH",
    ),
    case(
        "TC-PWD-05", "Đổi mật khẩu", "Nhập lại mật khẩu không khớp",
        loai="Negative", ky_thuat="Branch",
        tien_dk="Đã đăng nhập changepw",
        dau_vao="new='MatKhauMoi@1'; confirm='KhacMatKhau@1'",
        buoc="1. Mở /profile\n2. Nhập 2 mật khẩu khác nhau\n3. Bấm Đổi mật khẩu",
        mong_doi="Báo: Mật khẩu nhập lại chưa khớp với mật khẩu mới.",
        session="changepw", method="POST", path="/profile/password", csrf="/profile",
        form={"csrf_token": "{{csrf}}", "current_password": "Change@123",
              "new_password": "MatKhauMoi@1", "confirm_password": "KhacMatKhau@1"},
        text="Mật khẩu nhập lại chưa khớp với mật khẩu mới.",
        ghi_chu="Nhánh new != confirm",
    ),
    case(
        "TC-PWD-06", "Đổi mật khẩu", "Mật khẩu mới trùng mật khẩu hiện tại",
        loai="Negative", ky_thuat="Condition",
        tien_dk="Đã đăng nhập changepw",
        dau_vao="new=mật khẩu hiện tại",
        buoc="1. Mở /profile\n2. Nhập mật khẩu mới giống mật khẩu cũ\n3. Bấm Đổi mật khẩu",
        mong_doi="Báo: Mật khẩu mới phải khác mật khẩu hiện tại.",
        session="changepw", method="POST", path="/profile/password", csrf="/profile",
        form={"csrf_token": "{{csrf}}", "current_password": "Change@123",
              "new_password": "Change@123", "confirm_password": "Change@123"},
        text="Mật khẩu mới phải khác mật khẩu hiện tại.",
        ghi_chu="Nhánh new_password == current_password",
    ),
    case(
        "TC-PWD-07", "Đổi mật khẩu", "Đổi mật khẩu thành công",
        ky_thuat="Happy path",
        tien_dk="Đã đăng nhập changepw; mật khẩu đang là Change@123",
        dau_vao="current='Change@123'; new='MatKhauMoi@1'",
        buoc="1. Mở /profile\n2. Nhập đúng 3 ô\n3. Bấm Đổi mật khẩu",
        mong_doi="Đổi thành công, hiện Đã đổi mật khẩu thành công.",
        session="changepw", method="POST", path="/profile/password", csrf="/profile",
        form={"csrf_token": "{{csrf}}", "current_password": "Change@123",
              "new_password": "MatKhauMoi@1", "confirm_password": "MatKhauMoi@1"},
        text="Đã đổi mật khẩu thành công.",
        ghi_chu="Đổi trạng thái: chạy TC-PWD-08 ngay sau để trả mật khẩu về cũ",
    ),
    case(
        "TC-PWD-08", "Đổi mật khẩu", "Đổi lại về mật khẩu ban đầu",
        ky_thuat="Happy path / khôi phục trạng thái",
        tien_dk="Mật khẩu changepw hiện là MatKhauMoi@1 (sau TC-PWD-07)",
        dau_vao="current='MatKhauMoi@1'; new='Change@123'",
        buoc="1. Đăng nhập bằng MatKhauMoi@1\n2. Đổi về Change@123",
        mong_doi="Đổi thành công, đưa tài khoản về trạng thái ban đầu",
        session="changepw_new", method="POST", path="/profile/password", csrf="/profile",
        form={"csrf_token": "{{csrf}}", "current_password": "MatKhauMoi@1",
              "new_password": "Change@123", "confirm_password": "Change@123"},
        text="Đã đổi mật khẩu thành công.",
        ghi_chu="Cặp 07→08 giúp chạy lại bộ test nhiều lần mà không lệch trạng thái",
    ),
    case(
        "TC-PWD-09", "Đổi mật khẩu", "Chưa đăng nhập gọi API đổi mật khẩu",
        loai="Security", ky_thuat="Authorization",
        dau_vao="POST /profile/password không có session",
        buoc="1. Không đăng nhập\n2. Gửi POST đổi mật khẩu",
        mong_doi="Chuyển về trang đăng nhập",
        method="POST", path="/profile/password",
        form={"csrf_token": "{{csrf}}", "current_password": "a",
              "new_password": "b", "confirm_password": "b"},
        csrf="/login", text="Hãy đăng nhập để tiếp tục.",
        ghi_chu="login_required chạy trước check_csrf",
    ),
    # ==================================================================
    # MODULE: QUÊN MẬT KHẨU  (request_password_reset / reset_password)
    # ==================================================================
    case(
        "TC-FPW-01", "Quên mật khẩu", "Mở trang quên mật khẩu",
        ky_thuat="UI",
        dau_vao="GET /forgot-password",
        buoc="1. Mở /forgot-password",
        mong_doi="Trang có ô email và nút gửi liên kết",
        method="GET", path="/forgot-password",
        text="Quên mật khẩu"),
    case(
        "TC-FPW-02", "Quên mật khẩu", "Email để trống",
        loai="Negative", ky_thuat="Branch",
        dau_vao="email=''",
        buoc="1. Mở /forgot-password\n2. Bỏ trống email\n3. Gửi",
        mong_doi="Báo: Vui lòng nhập email.",
        method="POST", path="/forgot-password", csrf="/forgot-password",
        form={"csrf_token": "{{csrf}}", "email": ""},
        text="Vui lòng nhập email."),
    case(
        "TC-FPW-03", "Quên mật khẩu", "Email sai định dạng",
        loai="Negative", ky_thuat="Branch",
        dau_vao="email='abc'",
        buoc="1. Mở /forgot-password\n2. Nhập email sai định dạng\n3. Gửi",
        mong_doi="Báo: Email chưa đúng định dạng...",
        method="POST", path="/forgot-password", csrf="/forgot-password",
        form={"csrf_token": "{{csrf}}", "email": "abc"},
        text="Email chưa đúng định dạng"),
    case(
        "TC-FPW-04", "Quên mật khẩu", "Email không tồn tại (không lộ email)",
        loai="Security", ky_thuat="Security / enumeration",
        dau_vao="email='khongtontai@cineexcel.local'",
        buoc="1. Nhập email chưa đăng ký\n2. Gửi",
        mong_doi="Vẫn hiện thông báo chung, KHÔNG tạo liên kết",
        method="POST", path="/forgot-password", csrf="/forgot-password",
        form={"csrf_token": "{{csrf}}", "email": "khongtontai@cineexcel.local"},
        text="Nếu email này đã đăng ký",
        not_text="/reset-password/",
        ghi_chu="Nhánh user is None trả (None, None, [])"),
    case(
        "TC-FPW-05", "Quên mật khẩu", "Email tồn tại nhận liên kết đặt lại",
        ky_thuat="Happy path",
        tien_dk="demo@cineexcel.local tồn tại",
        dau_vao="email='demo@cineexcel.local'",
        buoc="1. Nhập email đã đăng ký\n2. Gửi",
        mong_doi="Hiện thông báo chung kèm liên kết /reset-password/<token> (chế độ demo)",
        method="POST", path="/forgot-password", csrf="/forgot-password",
        form={"csrf_token": "{{csrf}}", "email": "demo@cineexcel.local"},
        text="Nếu email này đã đăng ký||/reset-password/",
        ghi_chu="Token được tạo mới mỗi lần gọi, hết hạn sau 30 phút"),
    case(
        "TC-FPW-06", "Quên mật khẩu", "Mở liên kết đặt lại không hợp lệ",
        loai="Negative", ky_thuat="Error handling",
        dau_vao="GET /reset-password/token-khong-hop-le",
        buoc="1. Mở liên kết sai",
        mong_doi="Báo: Liên kết đặt lại mật khẩu không hợp lệ hoặc đã hết hạn.",
        method="GET", path="/reset-password/token-khong-hop-le",
        text="không hợp lệ hoặc đã hết hạn"),
    case(
        "TC-FPW-07", "Quên mật khẩu", "Gửi mật khẩu mới với token không hợp lệ",
        loai="Negative", ky_thuat="Error handling",
        dau_vao="POST mật khẩu mới với token sai",
        buoc="1. Mở liên kết sai\n2. Gửi mật khẩu mới",
        mong_doi="Báo: Liên kết đặt lại mật khẩu không hợp lệ hoặc đã hết hạn.",
        method="POST", path="/reset-password/token-khong-hop-le", csrf="/forgot-password",
        form={"csrf_token": "{{csrf}}", "password": "MatKhauMoi@1",
              "confirm_password": "MatKhauMoi@1"},
        text="không hợp lệ hoặc đã hết hạn",
        ghi_chu="Giống TC-FPW-06 nhưng đi qua nhánh POST của reset_password()"),
    case(
        "TC-FPW-08", "Quên mật khẩu", "Gửi form quên mật khẩu thiếu CSRF",
        loai="Security", ky_thuat="Security / CSRF",
        dau_vao="POST /forgot-password không kèm csrf_token",
        buoc="1. Gửi POST thiếu token",
        mong_doi="HTTP 400, Phiên làm việc đã hết hạn",
        method="POST", path="/forgot-password", csrf="",
        form={"email": "demo@cineexcel.local"}, status=400,
        text="Phiên làm việc đã hết hạn"),
]


# ----------------------------------------------------------------------
# Ghi Excel
# ----------------------------------------------------------------------
HEADER_FILL = PatternFill("solid", fgColor="1F2937")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
BAND_FILL = PatternFill("solid", fgColor="F3F4F6")
THIN = Side(style="thin", color="D1D5DB")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_header(ws, columns: list[tuple[str, int]]) -> None:
    for index, (title, width) in enumerate(columns, start=1):
        cell = ws.cell(row=1, column=index, value=title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(index)].width = width
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"


def build() -> None:
    wb = Workbook()

    # ---------------- Sheet Doc ----------------
    doc = wb.active
    doc.title = "Doc"
    doc.column_dimensions["A"].width = 26
    doc.column_dimensions["B"].width = 110
    doc["A1"] = "CineExcel - Bộ test case"
    doc["A1"].font = Font(size=16, bold=True, color="B91C1C")
    rows = [
        ("Mục đích", "Bộ test case cho bài kiểm thử hộp trắng app CineExcel (Flask + Excel). "
                     "Mỗi test case bám một nhánh code cụ thể trong cineexcel/services/*.py."),
        ("Số lượng", f"{len(CASES)} test case, chia theo module ở cột Module."),
        ("Cách dùng nhanh", "Mở test_case_demo.py (hoặc run_demo.bat) để chạy demo trực quan: "
                            "chọn test case ở cột trái, bấm Chạy."),
        ("Cách chạy dòng lệnh", "python test_case_runner.py --all"),
        ("Cột Auto", "1 = tool chạy tự động được; 0 = phải làm tay."),
        ("Cột Session", "none = không cần đăng nhập; user = đăng nhập demo@cineexcel.local; "
                        "admin = đăng nhập admin@cineexcel.local."),
        ("Cột Method/Path", "Request mà tool gửi đi, ví dụ POST /register."),
        ("Cột FormData", "JSON dữ liệu form gửi kèm. {{csrf}} sẽ được tool thay bằng token thật."),
        ("Cột ExpectStatus", "Mã HTTP mong đợi của phản hồi cuối cùng (sau redirect)."),
        ("Cột ExpectText", "Chuỗi phải xuất hiện trong HTML. Nhiều chuỗi thì ngăn bằng ||."),
        ("Cột ExpectTextAny", "Chỉ cần MỘT trong các chuỗi (ngăn bằng ||) xuất hiện."),
        ("Cột ExpectNotText", "Chuỗi không được xuất hiện trong HTML."),
        ("Cột ExpectUrl", "URL cuối cùng mong đợi. {{base}} là địa chỉ app đang chạy."),
        ("Placeholder", "{{email}} email mới mỗi lần chạy, {{name}} tên mới, {{name80}}/{{name81}} "
                        "tên 80/81 ký tự, {{comment500}}/{{comment501}} bình luận 500/501 ký tự."),
        ("Tài khoản demo", "admin@cineexcel.local / Admin@123; demo@cineexcel.local / Demo@123; "
                           "locked@cineexcel.local / Locked@123 (bị khóa)."),
        ("Lưu ý", "Test case đăng ký thành công sẽ tạo tài khoản mới trong Excel. "
                  "Nên chạy tool với database tạm (nút Khởi động app trong tool) để không làm bẩn dữ liệu thật."),
    ]
    for index, (label, value) in enumerate(rows, start=3):
        doc.cell(row=index, column=1, value=label).font = Font(bold=True)
        cell = doc.cell(row=index, column=2, value=value)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        doc.row_dimensions[index].height = 34 if len(value) < 110 else 46

    # ---------------- Sheet TestCases ----------------
    ws = wb.create_sheet("TestCases")
    headers = [name for name, _ in COLUMNS]
    style_header(ws, COLUMNS)

    for row_index, item in enumerate(CASES, start=2):
        for col_index, header in enumerate(headers, start=1):
            cell = ws.cell(row=row_index, column=col_index, value=item[header])
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = BORDER
            if row_index % 2 == 0:
                cell.fill = BAND_FILL
        ws.row_dimensions[row_index].height = 46

    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(CASES) + 1}"

    # ---------------- Sheet ThongKe ----------------
    stats = wb.create_sheet("ThongKe")
    stats.column_dimensions["A"].width = 24
    stats.column_dimensions["B"].width = 14
    for col in ("C", "D", "E", "F"):
        stats.column_dimensions[col].width = 14
    stats["A1"] = "Thống kê test case"
    stats["A1"].font = Font(size=14, bold=True)
    header_row = ["Module", "Tổng", "Positive", "Negative", "Boundary", "Security"]
    for index, title in enumerate(header_row, start=1):
        cell = stats.cell(row=3, column=index, value=title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
        cell.border = BORDER

    modules = list(dict.fromkeys(item["Module"] for item in CASES))
    for offset, module in enumerate(modules):
        row = 4 + offset
        group = [item for item in CASES if item["Module"] == module]
        counts = [len(group)] + [
            sum(1 for item in group if item["Loai"] == kind)
            for kind in ("Positive", "Negative", "Boundary", "Security")
        ]
        for col_index, value in enumerate(counts, start=2):
            cell = stats.cell(row=row, column=col_index, value=value)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center")
        stats.cell(row=row, column=1, value=module).border = BORDER

    total_row = 4 + len(modules)
    stats.cell(row=total_row, column=1, value="Tổng cộng").font = Font(bold=True)
    for col_index in range(2, 7):
        letter = get_column_letter(col_index)
        total = sum(
            stats.cell(row=row, column=col_index).value or 0
            for row in range(4, total_row)
        )
        cell = stats.cell(row=total_row, column=col_index, value=total)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    # ---------------- Sheet CauHinh ----------------
    cfg = wb.create_sheet("CauHinh")
    cfg.column_dimensions["A"].width = 26
    cfg.column_dimensions["B"].width = 52
    cfg["A1"] = "Cấu hình chạy test"
    cfg["A1"].font = Font(size=14, bold=True)
    for index, title in enumerate(["Khóa", "Giá trị"], start=1):
        cell = cfg.cell(row=3, column=index, value=title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = BORDER

    config_rows = [
        ("base_url", "http://127.0.0.1:5055"),
        ("demo_port", "5055"),
        ("database_path", DEFAULT_DB),
        ("admin_email", "admin@cineexcel.local"),
        ("admin_password", "Admin@123"),
        ("user_email", "demo@cineexcel.local"),
        ("user_password", "Demo@123"),
        ("locked_email", "locked@cineexcel.local"),
        ("locked_password", "Locked@123"),
        ("changepw_email", "changepw@cineexcel.local"),
        ("changepw_password", "Change@123"),
        ("changepw_new_email", "changepw@cineexcel.local"),
        ("changepw_new_password", "MatKhauMoi@1"),
    ]
    for offset, (key, value) in enumerate(config_rows):
        row = 4 + offset
        cfg.cell(row=row, column=1, value=key).border = BORDER
        cfg.cell(row=row, column=2, value=value).border = BORDER

    wb.save(OUTPUT)
    print(f"Đã tạo {OUTPUT} với {len(CASES)} test case.")
    for module in modules:
        count = sum(1 for item in CASES if item["Module"] == module)
        print(f"  - {module}: {count}")


if __name__ == "__main__":
    build()

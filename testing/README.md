# Bộ test case + tool demo (CineExcel)

Thư mục này chứa **file Excel test case** và **tool Python** để chạy demo trước lớp.

## Chạy nhanh

Nháy đúp `run_demo.bat` (hoặc `python test_case_demo.py`).

Tool sẽ tự khởi động app ở `http://127.0.0.1:5055` với **bản sao database trong thư mục tạm**, nên chạy test đăng ký bao nhiêu lần cũng không làm bẩn `data/database.xlsx` thật.

## Các file

| File | Vai trò |
|---|---|
| `test-cases-cineexcel.xlsx` | 72 test case, chia 8 module, có sheet `Doc`, `TestCases`, `ThongKe`, `CauHinh` |
| `test_case_demo.py` | Giao diện Tkinter: cây test case theo module, chọn → Chạy → PASS/FAIL |
| `test_case_runner.py` | Engine đọc Excel và gọi HTTP; chạy được cả dòng lệnh |
| `code_index.py` | Quét source app bằng `ast`, ánh xạ module test → hàm, tính V(G) ước tính |
| `whitebox_lab.py` | Bản thu gọn tầng nghiệp vụ + **66 test case** để chạy bằng CPH, không cần server |
| `make_cph_problem.py` | Ghi 66 test vào store `.cph/*.prob` để CPH tự nạp, không cần Import |
| `cph_testcases.json` | File 66 test dạng `{input, output}` (dự phòng cho bản CPH có nút Import) |
| `build_test_cases.py` | Sinh lại file Excel từ code (khi cần sửa hàng loạt) |
| `run_demo.bat` | Mở tool demo |

### Kiểm thử hộp đen — thư mục `blackbox/`

| File | Vai trò |
|---|---|
| `blackbox/test-cases-blackbox.xlsx` | 22 test case giao diện: cột `input` (JSON thao tác), `output` (JSON mong đợi), `trạng thái` |
| `blackbox/blackbox_tool.py` | Tool Qt nhúng Chromium: tự gõ/bấm trên web app, chấm PASS/FAIL, ghi vào Excel |
| `blackbox/blackbox_engine.py` | Đọc Excel + chấm điều kiện mong đợi + ghi trạng thái |
| `blackbox/build_blackbox_cases.py` | Sinh lại file Excel hộp đen |
| `blackbox/run_blackbox.bat` | Mở tool hộp đen (tự chạy app ở cổng 5056 với DB tạm) |

Chi tiết định dạng JSON, cách thêm case và danh sách 22 test: xem `blackbox/README.md`.

## Dùng với extension CPH (VS Code)

Đây là cách kiểm thử **mức đơn vị**: không cần chạy app, không cần Excel, chỉ hàm và test case.

### Bước 1 — nạp test vào CPH (chạy 1 lần)

```powershell
python testing/make_cph_problem.py
```

Script ghi file `.cph/.whitebox_lab.py_<md5>.prob` — đúng định dạng CPH dùng để lưu test của một file. Tên file phụ thuộc đường dẫn tuyệt đối của project, nên chuyển máy thì chạy lại lệnh này.

### Bước 2 — mở file và chạy

1. Mở `whitebox_lab.py` trong VS Code.
2. Bấm nút **Run All** của CPH (hoặc nút play trên thanh trạng thái).
3. Panel hiện **66 test**, bấm từng test để chạy: **AC** = đúng, **WA** = sai.

> Nếu panel vẫn trống: `Ctrl+Shift+P` → **Developer: Reload Window** rồi thử lại.
> Một số bản CPH có nút **Import Testcases** thì có thể import `cph_testcases.json` thay cho bước 1.

Muốn xem trước input/output của một test (để dán tay vào CPH):

```powershell
..\cineexcel-movie-app\.venv\Scripts\python.exe whitebox_lab.py --case TC-REG-06
```

Các lệnh khác:

```powershell
python whitebox_lab.py --list          # danh sách 66 test
python whitebox_lab.py --all           # chạy hết, in PASS/FAIL
python whitebox_lab.py --export-json   # sinh lại cph_testcases.json sau khi sửa test
```

Input của mỗi test là JSON:

```json
{"fn": "validate_registration",
 "args": {"full_name": "A", "email": "a@b.vn",
          "password": "12345678", "confirm_password": "12345678"}}
```

### Demo "test bắt được lỗi" bằng CPH

Mở `whitebox_lab.py`, đổi trong `validate_registration`:

```python
elif len(clean_name) > MAX_FULL_NAME_LENGTH:    # đúng
elif len(clean_name) >= MAX_FULL_NAME_LENGTH:   # cố tình làm sai
```

Bấm **Run All** → `TC-REG-05` (họ tên đúng 80 ký tự) chuyển **WA**. Đổi lại là AC.
Đây là bằng chứng test có giá trị thật, không phải viết cho đủ số lượng.

> Lưu ý: `whitebox_lab.py` là **bản sao logic** của `cineexcel/services/*.py` (bỏ Flask/Excel để chạy độc lập). Sửa nghiệp vụ trong app thì sửa lại file này cho khớp.
>
> Bẫy đã gặp khi làm bộ test: chuỗi 80 ký tự sinh bằng `("... " * 8)[:80]` có dấu cách ở cuối, bị `strip()` cắt còn 79 → test "biên trên" thực chất không chạm biên. File này dùng `_exact_length()` để đảm bảo đúng độ dài sau khi strip.

## Tool demo có gì

- Cây test case nhóm theo module ở cột trái; chọn để xem chi tiết (điều kiện, dữ liệu vào, các bước, kết quả mong đợi, ghi chú hộp trắng).
- Tab **Code liên quan**: chọn module/test case là hiện đúng hàm đang được kiểm thử, kèm số dòng, độ phức tạp `V(G) ≈` và số điều kiện con; có combobox đổi giữa các hàm cùng module và nút **Mở file** (mở thẳng VS Code đúng dòng).
- Nút **Chạy test case** / **Chạy cả module** / **Chạy tất cả**; double-click một test case cũng chạy.
- Kết quả PASS/FAIL hiện ngay trên cây, kèm HTTP status, URL, thời gian chạy và **thông báo app thực tế trả về**.
- **Xuất kết quả Excel** để nộp kèm báo cáo.
- Nút **Khởi động app (DB tạm)** và **Mở trong trình duyệt** để thầy xem app song song.

### Ánh xạ module → hàm

Định nghĩa trong `code_index.py`, sửa được dễ dàng:

| Module | Hàm chính hiện ra đầu tiên |
|---|---|
| Đăng ký | `validate_registration()` |
| Đăng nhập | `authenticate_user()` |
| Tìm kiếm phim | `filter_movies()` |
| Đánh giá phim | `validate_review()` |
| Xem sau | `toggle_watchlist()` |
| Bảo mật | `check_csrf()` |

Một vài test case trỏ thẳng vào hàm riêng (ví dụ `TC-SEC-01` → `check_csrf()`, `TC-LOG-11` → `login_required()`).

## Chạy dòng lệnh (không cần giao diện)

```powershell
# chạy tất cả
..\cineexcel-movie-app\.venv\Scripts\python.exe test_case_runner.py --all

# một test case
..\cineexcel-movie-app\.venv\Scripts\python.exe test_case_runner.py --id TC-LOG-05

# cả một module
..\cineexcel-movie-app\.venv\Scripts\python.exe test_case_runner.py --module "Đăng nhập"

# xuất kết quả
..\cineexcel-movie-app\.venv\Scripts\python.exe test_case_runner.py --all --export ket-qua.xlsx
```

Mặc định engine trỏ tới `http://127.0.0.1:5000`; đổi bằng `--base-url http://127.0.0.1:5055`.

## Cấu trúc file Excel

Sheet `TestCases` có 22 cột. Nhóm quan trọng:

- **Mô tả cho người đọc:** `TC_ID`, `Module`, `TenTestcase`, `Loai`, `KyThuat`, `DoUuTien`, `TienDieuKien`, `DuLieuDauVao`, `BuocThucHien`, `KetQuaMongDoi`, `GhiChu`
- **Máy đọc để chạy:** `Auto`, `Session`, `Method`, `Path`, `FormData`, `CsrfPath`
- **Điều kiện đúng/sai:** `ExpectStatus`, `ExpectText`, `ExpectTextAny`, `ExpectNotText`, `ExpectUrl`

Quy ước:

- `FormData` là JSON, ví dụ `{"csrf_token":"{{csrf}}","email":"{{email}}"}`.
- `{{csrf}}` được thay bằng token thật (tool tự GET `CsrfPath` để lấy).
- `{{email}}`, `{{name}}`, `{{name80}}`, `{{name81}}`, `{{comment500}}`, `{{comment501}}`, `{{base}}` là placeholder.
- `ExpectText` nhiều chuỗi thì ngăn bằng `||` (phải có **tất cả**). `ExpectTextAny` chỉ cần **một**.
- `Session`: `none` / `user` / `admin` — tool tự đăng nhập trước khi chạy.

Thêm test case mới: thêm một dòng trong sheet `TestCases`, giữ đúng tên cột, lưu file, mở lại tool.

## Kịch bản demo 6 phút trước lớp

1. **(1 phút)** Mở tool → chỉ cây test case 6 module, nói: *"72 test case này được thiết kế bám từng nhánh trong `auth_service.py`, `movie_service.py`, `library_service.py`, không phải bấm ngẫu nhiên."*
2. **(1 phút)** Chọn `TC-REG-06` (họ tên 81 ký tự) → mở tab **Code liên quan**, chỉ hàm `validate_registration()` dòng 38–71, `V(G) ≈ 8`: *"hàm này có 8 điểm quyết định nên cần tối thiểu 8 đường cơ sở; test này phủ nhánh `elif len(clean_name) > 80`."*
3. **(1 phút)** Bấm **Chạy** → PASS, khung phải hiện HTTP 200 và câu báo lỗi app thật trả về.
4. **(1 phút)** Chọn `TC-LOG-08` (tài khoản bị khóa) → chạy → PASS. Nhấn mạnh: test này chứng minh nhánh `is_active != 1` có được xử lý.
5. **(1 phút)** Bấm **Chạy cả module Đăng nhập** → 14/14 PASS, thanh thống kê đổi màu.
6. **(1 phút)** Bấm **Xuất kết quả Excel** → mở file vừa xuất, chỉ bảng PASS/FAIL để nộp.

Nếu thầy hỏi "sao biết test đúng": mở `test_case_runner.py`, chỉ hàm `run_case()` — mọi so sánh đều dựa trên `ExpectStatus`/`ExpectText` trong Excel, không hard-code trong code.

## Ghi chú

- App có thêm tài khoản `locked@cineexcel.local` / `Locked@123` với `is_active = 0` để test nhánh tài khoản bị khóa (đã thêm vào `seed_data.py`).
- Test đăng ký thành công tạo tài khoản mới. Dùng DB tạm thì không ảnh hưởng file thật; nếu chạy trên DB thật ở cổng 5000, muốn dọn dữ liệu thì chạy `python scripts/seed_database.py --force` (xóa cả tài khoản bạn tự đăng ký).

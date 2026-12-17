# KIEM THU PHAN MEM — CineExcel

Bài tập môn Kiểm thử phần mềm: web app xem phim (Flask + Excel), kiểm thử hộp trắng và kiểm thử hộp đen trên chính app đó.

## Cài trên máy mới

```bash
git clone https://github.com/thangdwdwhiu/kiemthu_01.git
cd kiemthu_01
python setup.py
```

`setup.py` chạy được ở **mọi shell** (PowerShell, cmd, Git Bash, macOS, Linux) vì nó không phụ thuộc shell. Nó làm 4 việc: tạo `.venv` + cài dependency, nạp test vào store CPH, chạy thử bộ test, kiểm tra app trả 200.

Nếu muốn dùng wrapper theo shell:

| Shell đang dùng | Lệnh |
|---|---|
| PowerShell | `powershell -ExecutionPolicy Bypass -File .\setup.ps1` |
| Git Bash / macOS / Linux | `./setup.sh` |
| cmd | `py setup.py` |

> ⚠️ **Đừng chạy `./setup.ps1` trong Git Bash.** Bash sẽ hiểu file `.ps1` là shell script và báo lỗi kiểu `Set-Location: command not found`, `:=: command not found`. Gặp lỗi đó nghĩa là bạn đang ở sai shell — dùng `./setup.sh` hoặc `python setup.py`.

Sau đó:

- **Chạy app:** `cineexcel-movie-app\run.bat` (Windows) hoặc `./cineexcel-movie-app/run.sh` (macOS/Linux) → mở http://127.0.0.1:5000
- **Tool demo (hộp trắng):** `testing\run_demo.bat`
- **Tool hộp đen (black-box):** `testing\blackbox\run_blackbox.bat`
- **CPH:** mở `testing\whitebox_lab.py` → bấm **Run All** → panel hiện 66 test

> Nếu panel CPH hiện "TC 1" rỗng thay vì 66 test: `Ctrl+Shift+P` → **Developer: Reload Window**.
> Nếu vẫn vậy: bấm nút **Import** (icon cloud-upload) ở footer panel CPH → chọn `testing\cph_testcases.json`.

## Cấu trúc

```
cineexcel-movie-app/     # Source app, tải từ Muse
testing/                 # Test case (Excel) + tool demo Tkinter + CPH lab
testing/blackbox/        # Kiểm thử hộp đen: Excel test case + tool trình duyệt nhúng Qt
docs/                    # Brief gửi Muse, prompt, tài liệu
setup.py                 # Cài đặt một lần trên máy mới (mọi shell)
```

## Tool demo kiểm thử

Nháy đúp `testing\run_demo.bat` → chọn test case ở cột trái → bấm **Chạy test case**.

Tool tự khởi động app ở cổng 5055 với bản sao database tạm, nên không làm bẩn `data/database.xlsx`.

- File test case: `testing/test-cases-cineexcel.xlsx` (8 module, 72 case)
- Engine dòng lệnh: `python testing/test_case_runner.py --all`
- CPH (test mức hàm, không cần server): `testing/whitebox_lab.py` + `testing/cph_testcases.json`
- Chi tiết: `testing/README.md`

## Kiểm thử hộp đen (black-box)

Nháy đúp `testing\blackbox\run_blackbox.bat`.

Tool nhúng Chromium (Qt WebEngine) vào cửa sổ của mình để hiển thị web app; đọc file `testing/blackbox/test-cases-blackbox.xlsx` rồi **tự gõ dữ liệu, chọn option, bấm nút trên giao diện** (người dùng nhìn thấy từng thao tác), so khớp với cột `output` và ghi `PASS`/`FAIL` vào cột `trạng thái`.

- File Excel: cột `Mã | Module | Mô tả | input | output | trạng thái`; `input`/`output` là JSON mô tả thao tác và điều kiện mong đợi; `trạng thái` ban đầu để trống. Ba cột `Mã`, `Module`, `Mô tả` được **ẩn sẵn trong Excel** (tool vẫn đọc bình thường).
- **Mỗi lần chạy tool xoá kết quả cũ và ghi đè PASS/FAIL mới** vào cột `trạng thái`; có thể để Excel mở để xem cập nhật trực tiếp (tool ghi qua Excel COM khi file bị khoá).
- 22 test case: Đăng ký (6), Đăng nhập (5), Quên mật khẩu (4), Tìm kiếm phim (4), Đổi mật khẩu (3).
- Mỗi test case chạy trên bản sao database tạm (cổng 5056), được đặt lại trước mỗi case — không làm bẩn `data/database.xlsx`.
- Chi tiết định dạng JSON và cách thêm case: `testing/blackbox/README.md`

## Chạy app

Cách nhanh nhất trên Windows: nháy đúp `cineexcel-movie-app\run.bat`.

Hoặc bằng dòng lệnh:

```powershell
cd cineexcel-movie-app
powershell -ExecutionPolicy Bypass -File .\run.ps1
```

Mở http://127.0.0.1:5000

Tài khoản demo:

| Vai trò | Email | Mật khẩu |
|---|---|---|
| Admin | admin@cineexcel.local | Admin@123 |
| User | demo@cineexcel.local | Demo@123 |
| Bị khóa | locked@cineexcel.local | Locked@123 |

## Ghi chú môi trường

- Python 3.11+ (đã chạy trên 3.14.7). Venv nằm ở `cineexcel-movie-app/.venv`, **không commit**.
- Database là file Excel: `cineexcel-movie-app/data/database.xlsx` (đã commit kèm dữ liệu mẫu).
- Reset dữ liệu demo: `python scripts/seed_database.py --force` (xoá cả tài khoản đã đăng ký).
- Unit test của app: `python -m unittest discover -s tests`
- Smoke test: `python scripts/smoke_test.py`
- Thư mục `testing/.cph/` là store của extension CPH, phụ thuộc đường dẫn tuyệt đối nên **không commit**; `setup.ps1` (hoặc `testing/make_cph_problem.py`) sinh lại.

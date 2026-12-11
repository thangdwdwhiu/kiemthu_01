# KIEM THU PHAN MEM — CineExcel

Bài tập môn Kiểm thử phần mềm: web app xem phim (Flask + Excel) và phần kiểm thử hộp trắng trên chính app đó.

## Cài trên máy mới

```bash
git clone https://github.com/thangdwdwhiu/kiemthu_01.git
cd kiemthu_01
python setup.py
```

`setup.py` chạy được ở **mọi shell** (PowerShell, cmd, Git Bash, macOS, Linux) vì nó không phụ thuộc shell. Nó làm 4 việc: tạo `.venv` + cài dependency, nạp 55 test vào store CPH, chạy thử bộ test, kiểm tra app trả 200.

Nếu muốn dùng wrapper theo shell:

| Shell đang dùng | Lệnh |
|---|---|
| PowerShell | `powershell -ExecutionPolicy Bypass -File .\setup.ps1` |
| Git Bash / macOS / Linux | `./setup.sh` |
| cmd | `py setup.py` |

> ⚠️ **Đừng chạy `./setup.ps1` trong Git Bash.** Bash sẽ hiểu file `.ps1` là shell script và báo lỗi kiểu `Set-Location: command not found`, `:=: command not found`. Gặp lỗi đó nghĩa là bạn đang ở sai shell — dùng `./setup.sh` hoặc `python setup.py`.

Sau đó:

- **Chạy app:** `cineexcel-movie-app\run.bat` (Windows) hoặc `./cineexcel-movie-app/run.sh` (macOS/Linux) → mở http://127.0.0.1:5000
- **Tool demo:** `testing\run_demo.bat`
- **CPH:** mở `testing\whitebox_lab.py` → bấm **Run All** → panel hiện 55 test

> Nếu panel CPH hiện "TC 1" rỗng thay vì 55 test: `Ctrl+Shift+P` → **Developer: Reload Window**.
> Nếu vẫn vậy: bấm nút **Import** (icon cloud-upload) ở footer panel CPH → chọn `testing\cph_testcases.json`.

## Cấu trúc

```
cineexcel-movie-app/     # Source app, tải từ Muse
testing/                 # Test case (Excel) + tool demo Tkinter + CPH lab
docs/                    # Brief gửi Muse, prompt, tài liệu
setup.ps1                # Cài đặt một lần trên máy mới
```

## Tool demo kiểm thử

Nháy đúp `testing\run_demo.bat` → chọn test case ở cột trái → bấm **Chạy test case**.

Tool tự khởi động app ở cổng 5055 với bản sao database tạm, nên không làm bẩn `data/database.xlsx`.

- File test case: `testing/test-cases-cineexcel.xlsx` (6 module, 55 case)
- Engine dòng lệnh: `python testing/test_case_runner.py --all`
- CPH (test mức hàm, không cần server): `testing/whitebox_lab.py` + `testing/cph_testcases.json`
- Chi tiết: `testing/README.md`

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

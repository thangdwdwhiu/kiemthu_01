# KIEM THU PHAN MEM — CineExcel

Bài tập môn Kiểm thử phần mềm: web app xem phim (Flask + Excel) và phần kiểm thử hộp trắng trên chính app đó.

## Cấu trúc

```
cineexcel-movie-app/     # Source app, tải từ Muse (đã cấu hình chạy được trên Windows)
testing/                 # 55 test case (Excel) + tool demo Tkinter
docs/                    # Brief gửi Muse, prompt, tài liệu làm bài
```

## Tool demo kiểm thử

Nháy đúp `testing\run_demo.bat` → chọn test case ở cột trái → bấm **Chạy test case**.

Tool tự khởi động app ở cổng 5055 với bản sao database tạm, nên không làm bẩn `data/database.xlsx`.

- File test case: `testing/test-cases-cineexcel.xlsx` (6 module, 55 case)
- Engine dòng lệnh: `python testing/test_case_runner.py --all`
- Dùng CPH trong VS Code: chạy `python testing/make_cph_problem.py` một lần, rồi mở `testing/whitebox_lab.py` và bấm Run All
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

## Ghi chú môi trường

- Python 3.14.7 + venv tại `cineexcel-movie-app/.venv` (đã cài đủ dependency trong `requirements.txt`).
- Database là file Excel: `cineexcel-movie-app/data/database.xlsx`.
- Reset dữ liệu demo: `python scripts/seed_database.py --force` (xoá cả tài khoản đã đăng ký).
- Unit test: `python -m unittest discover -s tests`
- Smoke test: `python scripts/smoke_test.py`

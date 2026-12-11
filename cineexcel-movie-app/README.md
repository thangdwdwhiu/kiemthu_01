# CineExcel — Web app xem phim dùng Excel làm database

CineExcel là một web app xem phim thật, chạy được trên máy cá nhân, được xây dựng để phục vụ bài tập môn **Kiểm thử phần mềm** (đặc biệt là kiểm thử hộp trắng trên chính source code: đọc code, vẽ đồ thị luồng điều khiển, đo coverage).

Điểm đặc biệt: **toàn bộ dữ liệu được lưu trong một file Excel duy nhất** — `data/database.xlsx`. Không dùng MySQL/PostgreSQL/MongoDB, không dùng API trả phí, không cần API key, không cần Internet khi chạy (poster và clip demo đều là file local).

- Giao diện tiếng Việt, tối màu kiểu streaming, responsive trên điện thoại.
- Đăng ký / đăng nhập / đăng xuất thật, tài khoản lưu bền vững trong file Excel.
- Mật khẩu được **băm có muối** (Werkzeug), không bao giờ lưu dạng thô.
- Có vai trò **admin** để thêm / sửa / xóa phim.
- Logic nghiệp vụ được tách thành các hàm riêng trong `cineexcel/services/` để dễ đọc và dễ viết test case.

![Trang chủ](docs/screenshots/01-home.png)

---

## 1. App làm được gì?

### Màn hình và chức năng

| Đường dẫn | Màn hình | Chức năng chính |
|---|---|---|
| `/` | Trang chủ | Phim nổi bật (hero), phim thịnh hành, khám phá theo thể loại, phim mới nhất, đánh giá cao nhất |
| `/movies` | Danh sách phim | Tìm kiếm theo tên/đạo diễn/diễn viên/thể loại, lọc theo thể loại, sắp xếp (phổ biến / đánh giá / mới nhất / tên A–Z), phân trang 9 phim/trang |
| `/movies/<id>` | Chi tiết phim | Poster, mô tả, đạo diễn, diễn viên, điểm trung bình, phim liên quan, đánh giá của khán giả, viết/cập nhật đánh giá 1–5 sao, lưu "xem sau" |
| `/watch/<id>` | Trang xem phim | Trình phát video HTML5 (clip demo local 8 giây), ghi lịch sử xem + tăng lượt xem. Cần đăng nhập |
| `/register` | Đăng ký | Validate họ tên, email, mật khẩu ≥ 8 ký tự, nhập lại mật khẩu, email trùng. Đăng ký xong tự đăng nhập |
| `/login` | Đăng nhập | Kiểm tra email + mật khẩu băm, cập nhật `last_login_at`. Sai mật khẩu hoặc email không tồn tại đều báo chung một câu: "Email hoặc mật khẩu không đúng." |
| `/forgot-password` | Quên mật khẩu | Nhập email, sinh token đặt lại (hạn 30 phút). Chế độ demo hiện liên kết ngay trên trang vì chưa có mail server |
| `/reset-password/<token>` | Đặt lại mật khẩu | Token dùng một lần; kiểm tra độ dài và nhập lại mật khẩu |
| `/profile` | Thư viện của tôi | Phim đã lưu xem sau, lịch sử đã xem gần đây, các đánh giá của bạn, form đổi mật khẩu |
| `/profile/password` | Đổi mật khẩu (POST) | Kiểm tra mật khẩu hiện tại, độ dài, nhập lại, và phải khác mật khẩu cũ |
| `/admin` | Quản trị (chỉ admin) | Thống kê, bảng phim (thêm/sửa/xóa), bảng tài khoản (không hiển thị mật khẩu băm) |
| `/admin/movies/new` | Thêm phim | Form validate đầy đủ, ghi vào sheet `Movies` |
| `/admin/movies/<id>/edit` | Sửa phim | Cập nhật thông tin phim trong Excel |
| `/health` | Health check | Trả JSON `{"status": "ok", "database": "database.xlsx"}` |

### Hiệu ứng giao diện

- Chuyển trang mờ dần + trượt lên, danh sách phim hiện ra so le khi cuộn tới (IntersectionObserver).
- Hover thẻ phim: poster phóng to, vệt sáng quét qua, nút play hiện ra, thẻ nâng lên.
- Hero trang chủ: ảnh nền zoom chậm, poster nghiêng và thẳng lại khi hover.
- Trang đăng nhập/đăng ký: poster xếp lớp nghiêng, hover nhấc lên; nút bấm có vệt sáng; hiện/ẩn mật khẩu.
- Nền có các quầng sáng chuyển động chậm; tôn trọng `prefers-reduced-motion` của hệ điều hành.
- Responsive: lưới phim 4 cột → 3 cột → 2 cột, menu hamburger trên điện thoại, bảng admin cuộn ngang.

### Dữ liệu mẫu

12 bộ phim **hư cấu** (tên phim, đạo diễn, diễn viên, poster đều tự tạo cho bài tập, không dùng nội dung có bản quyền), 8 thể loại, kèm một số đánh giá và danh sách xem sau mẫu.

---

## 2. Công nghệ và phiên bản

| Thành phần | Phiên bản | Ghi chú |
|---|---|---|
| Python | 3.11 trở lên (đã kiểm thử trên **3.12.3**) | Ngôn ngữ chính |
| Flask | **3.1.0** | Web framework, routing, session, template Jinja2 |
| Werkzeug | **3.1.9** | Băm/kiểm tra mật khẩu, đi kèm Flask |
| Jinja2 | **3.1.6** | Template engine |
| openpyxl | **3.1.5** | Đọc/ghi file Excel `.xlsx` |
| HTML/CSS/JavaScript | Vanilla, không framework, không CDN | Chạy offline hoàn toàn |

Toàn bộ dependency (kể cả dependency gián tiếp) đã được **ghim phiên bản** trong `requirements.txt`.

---

## 3. Cách cài và chạy từ đầu

Yêu cầu duy nhất: đã cài **Python 3.11+**. Kiểm tra bằng `python --version` (Windows) hoặc `python3 --version` (Linux/macOS).

> Tất cả lệnh dưới đây chạy trong thư mục gốc của project (thư mục chứa `app.py` và `requirements.txt`), sau khi giải nén file zip.

### Windows (PowerShell hoặc Command Prompt)

```bat
cd cineexcel-movie-app
py -m venv .venv
.venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
python app.py
```

Nếu máy không có lệnh `py`, thay bằng `python -m venv .venv`.

### Linux / macOS

```bash
cd cineexcel-movie-app
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
pip install -r requirements.txt
python app.py
```

### Mở app

Sau khi chạy, terminal sẽ hiện địa chỉ. Mở trình duyệt tại:

```
http://127.0.0.1:5000
```

Cổng mặc định là **5000**. Muốn đổi cổng, đặt biến môi trường `PORT` trước khi chạy, ví dụ Linux: `PORT=8000 python app.py`; Windows PowerShell: `$env:PORT=8000; python app.py`.

Dừng app bằng `Ctrl + C` trong terminal.

### Lần chạy đầu tiên

File `data/database.xlsx` đã được đóng gói sẵn kèm dữ liệu demo. Nếu bạn xóa file này, lần chạy tiếp theo app sẽ **tự tạo lại** file Excel và seed lại tài khoản demo + 12 phim mẫu. Nếu file đã có tài khoản, app không bao giờ ghi đè dữ liệu của bạn khi khởi động lại.

### Tạo lại dữ liệu demo từ đầu (tùy chọn)

Lệnh này **xóa toàn bộ dữ liệu hiện tại** (kể cả tài khoản đã đăng ký) và tạo lại dữ liệu demo:

```bash
python scripts/seed_database.py --force
```

Không có `--force`, script chỉ seed khi sheet `Users` đang trống.

---

## 4. Tài khoản demo

| Vai trò | Email | Mật khẩu |
|---|---|---|
| Quản trị viên (admin) | `admin@cineexcel.local` | `Admin@123` |
| Người dùng thường | `demo@cineexcel.local` | `Demo@123` |
| Tài khoản bị khóa (test) | `locked@cineexcel.local` | `Locked@123` |
| Tài khoản test đổi mật khẩu | `changepw@cineexcel.local` | `Change@123` |

Bạn cũng có thể tự đăng ký tài khoản mới tại `/register`. Tài khoản mới luôn có vai trò người dùng thường; chỉ tài khoản admin ở trên mới vào được `/admin`.

---

## 5. Cấu trúc thư mục

```
cineexcel-movie-app/
├── app.py                        # Điểm khởi động: python app.py
├── requirements.txt              # Dependency đã ghim phiên bản
├── README.md                     # File này
├── data/
│   └── database.xlsx             # DATABASE: toàn bộ dữ liệu nằm ở đây
├── cineexcel/
│   ├── __init__.py               # App factory create_app(), nạp user hiện tại, CSRF token, trang lỗi 403/404
│   ├── config.py                 # Cấu hình: đường dẫn database, secret key, session cookie
│   ├── database.py               # Lớp truy cập Excel: schema các sheet, đọc/ghi/cập nhật/xóa dòng
│   ├── seed_data.py              # Dữ liệu mẫu: 12 phim, tài khoản demo, đánh giá mẫu
│   ├── routes.py                 # Các route HTTP (mỏng: nhận request → gọi service → render/redirect)
│   ├── services/                 # ★ LOGIC NGHIỆP VỤ CHÍNH — nên đọc kỹ khi kiểm thử hộp trắng
│   │   ├── auth_service.py       #   validate đăng ký, băm mật khẩu, đăng ký, xác thực đăng nhập
│   │   ├── movie_service.py      #   tìm kiếm/lọc/sắp xếp/phân trang, phim liên quan, validate phim, CRUD phim
│   │   └── library_service.py    #   đánh giá, danh sách xem sau, ghi lịch sử xem
│   ├── templates/                # Giao diện Jinja2 (base, index, movies, movie_detail, login, ...)
│   └── static/
│       ├── css/style.css         # Toàn bộ giao diện + animation + responsive
│       ├── js/app.js             # Menu mobile, hiệu ứng hiện khi cuộn, fallback poster, hiện/ẩn mật khẩu
│       ├── posters/*.svg         # 12 poster local + default.svg (fallback khi thiếu ảnh)
│       └── video/sample-trailer.mp4  # Clip demo 8 giây cho trang xem phim
├── scripts/
│   ├── seed_database.py          # Tạo/reset database.xlsx từ dòng lệnh
│   ├── generate_posters.py       # Sinh lại poster SVG (chỉ dùng thư viện chuẩn)
│   └── smoke_test.py             # Kiểm thử nhanh end-to-end trên database tạm
├── tests/
│   └── test_services.py          # Unit test cho services + Excel repository (unittest)
└── docs/screenshots/             # Ảnh chụp các trang chính
```

### Gợi ý đọc code cho kiểm thử hộp trắng

- **Bắt đầu từ `cineexcel/services/`**: mỗi hàm nghiệp vụ là một hàm thuần túy, nhận dữ liệu vào và trả kết quả/lỗi ra, rất hợp để vẽ đồ thị luồng và thiết kế test case theo nhánh. Ví dụ: `validate_registration()`, `authenticate_user()`, `filter_movies()`, `paginate()`, `validate_movie_input()`, `toggle_watchlist()`.
- `cineexcel/routes.py` chỉ làm nhiệm vụ HTTP (đọc form, flash message, redirect) nên đồ thị luồng ở đây ngắn.
- `cineexcel/database.py` là nơi duy nhất chạm vào file Excel; các service không biết gì về openpyxl.
- `tests/test_services.py` có sẵn 17 unit test mẫu để bạn tham khảo cách viết test và đo coverage, ví dụ bằng `coverage run -m unittest discover -s tests` (cần cài thêm gói `coverage`, không nằm trong `requirements.txt` vì app không cần nó để chạy).

---

## 6. File Excel database

**Vị trí:** `data/database.xlsx` (đường dẫn có thể đổi bằng biến môi trường `CINEEXCEL_DATABASE`).

Mỗi sheet là một bảng, dòng đầu tiên là tiêu đề cột. Bạn có thể mở file bằng Excel/LibreOffice để xem dữ liệu thật sau khi đăng ký tài khoản hoặc thêm phim. Lưu ý: đừng mở file bằng Excel trong lúc app đang ghi dữ liệu, vì Excel có thể khóa file.

Cách ghi dữ liệu: app khóa bằng lock trong tiến trình, ghi ra file tạm rồi thay thế nguyên tử (`os.replace`), nên tắt app giữa chừng không làm hỏng database.

Quy ước chung: cột cờ (`is_active`, `is_featured`) lưu `1`/`0`; ngày giờ lưu dạng chuỗi ISO, ví dụ `2026-12-10T16:30:00`.

### Sheet `Users` — tài khoản

| Cột | Kiểu | Ý nghĩa |
|---|---|---|
| `id` | số nguyên | Khóa chính, tự tăng |
| `full_name` | chữ | Họ tên hiển thị |
| `email` | chữ | Email đăng nhập, lưu dạng chữ thường, không trùng nhau |
| `password_hash` | chữ | Mật khẩu đã băm có muối bằng Werkzeug, **không phải mật khẩu thô** |
| `role` | chữ | `user` (người dùng) hoặc `admin` (quản trị viên) |
| `is_active` | 1/0 | `1` = đang hoạt động, `0` = bị khóa (không đăng nhập được) |
| `created_at` | ISO datetime | Thời điểm đăng ký |
| `last_login_at` | ISO datetime | Lần đăng nhập thành công gần nhất, trống nếu chưa đăng nhập |
| `reset_token` | chữ | Token đặt lại mật khẩu, trống khi không dùng. Dùng một lần rồi bị xoá |
| `reset_expires_at` | ISO datetime | Hạn của token (30 phút kể từ lúc tạo) |

### Sheet `Movies` — phim

| Cột | Kiểu | Ý nghĩa |
|---|---|---|
| `id` | số nguyên | Khóa chính, tự tăng, dùng trong URL `/movies/<id>` |
| `title` | chữ | Tên phim |
| `slug` | chữ | Tên phim dạng URL-friendly, tự sinh từ `title` (bỏ dấu tiếng Việt) |
| `year` | số nguyên | Năm phát hành (1900–2100) |
| `duration_minutes` | số nguyên | Thời lượng, phút (1–600) |
| `genre` | chữ | Thể loại, một trong 8 thể loại cố định trong `movie_service.GENRES` |
| `director` | chữ | Đạo diễn |
| `cast` | chữ | Diễn viên, cách nhau bằng dấu phẩy |
| `description` | chữ | Mô tả nội dung phim |
| `poster_path` | chữ | Đường dẫn poster tương đối trong `cineexcel/static/`, ví dụ `posters/movie-01.svg`. Thiếu file sẽ tự fallback sang `posters/default.svg` |
| `rating` | số thập phân | Điểm catalogue 0–10 |
| `views` | số nguyên | Lượt xem, tăng mỗi lần người dùng bấm xem phim |
| `is_featured` | 1/0 | `1` = phim nổi bật, ưu tiên hiện ở hero trang chủ |
| `created_at` | ISO datetime | Thời điểm thêm phim |

### Sheet `Reviews` — đánh giá

| Cột | Kiểu | Ý nghĩa |
|---|---|---|
| `id` | số nguyên | Khóa chính |
| `movie_id` | số nguyên | Phim được đánh giá, tham chiếu `Movies.id` |
| `user_id` | số nguyên | Người đánh giá, tham chiếu `Users.id` |
| `rating` | số nguyên | Điểm 1–5 sao. Mỗi người chỉ có 1 đánh giá/phim, gửi lại sẽ cập nhật |
| `comment` | chữ | Bình luận, tối đa 500 ký tự |
| `created_at` | ISO datetime | Thời điểm đánh giá/cập nhật gần nhất |

Điểm hiển thị ở trang chi tiết quy về thang 10: trung bình sao × 2; nếu chưa có đánh giá nào thì dùng `Movies.rating`.

### Sheet `Watchlist` — danh sách xem sau

| Cột | Kiểu | Ý nghĩa |
|---|---|---|
| `id` | số nguyên | Khóa chính |
| `user_id` | số nguyên | Chủ danh sách, tham chiếu `Users.id` |
| `movie_id` | số nguyên | Phim đã lưu, tham chiếu `Movies.id` |
| `added_at` | ISO datetime | Thời điểm lưu phim |

### Sheet `WatchHistory` — lịch sử xem

| Cột | Kiểu | Ý nghĩa |
|---|---|---|
| `id` | số nguyên | Khóa chính |
| `user_id` | số nguyên | Người xem, tham chiếu `Users.id` |
| `movie_id` | số nguyên | Phim đã xem, tham chiếu `Movies.id` |
| `watched_at` | ISO datetime | Thời điểm bấm xem |
| `progress_seconds` | số nguyên | Tiến độ xem (giây), hiện luôn ghi `0` khi bắt đầu xem |

Khi admin xóa một phim, các dòng liên quan trong `Reviews`, `Watchlist`, `WatchHistory` cũng bị xóa theo (cascade trong `movie_service.delete_movie()`).

---

## 7. Kiểm thử đã thực hiện trước khi bàn giao

Các bước sau đã được chạy thật trên máy ảo Linux (Python 3.12.3):

1. Cài dependency từ `requirements.txt` vào môi trường ảo sạch — thành công.
2. Khởi động app, mở các trang `/`, `/movies`, `/movies/3`, `/login`, `/register`, `/health` — đều trả HTTP 200.
3. Đăng ký một tài khoản mới qua HTTP thật — thành công, tự đăng nhập.
4. Đăng xuất, đăng nhập sai mật khẩu — hiện đúng thông báo "Email hoặc mật khẩu không đúng."
5. Đăng nhập lại đúng mật khẩu — thành công.
6. **Tắt hẳn app, bật lại trên cùng file Excel, đăng nhập lại tài khoản vừa đăng ký — vẫn thành công** (dữ liệu bền vững trong Excel).
7. Đăng nhập admin và mở `/admin` — thành công.
8. Chạy unit test: `python -m unittest discover -s tests` — **17 test, tất cả PASS**.
9. Chạy smoke test: `python scripts/smoke_test.py` — **tất cả PASS** (script này dùng database tạm, không đụng vào `data/database.xlsx`).
10. Chụp màn hình 7 trang (gồm bản mobile 390px) và kiểm tra không bị tràn ngang.

Bạn có thể tự chạy lại mục 8 và 9 bất cứ lúc nào sau khi cài đặt.

---

## 8. Ảnh chụp màn hình

| Trang | Ảnh |
|---|---|
| Trang chủ | `docs/screenshots/01-home.png` |
| Danh sách phim | `docs/screenshots/02-movies.png` |
| Chi tiết phim | `docs/screenshots/03-movie-detail.png` |
| Đăng nhập | `docs/screenshots/04-login.png` |
| Đăng ký | `docs/screenshots/05-register.png` |
| Quản trị | `docs/screenshots/06-admin.png` |
| Trang chủ trên điện thoại | `docs/screenshots/07-mobile-home.png` |

---

## 9. Đã xong, còn thiếu, và điều cần lưu ý

### Đã xong

- Trang chủ, danh sách phim (tìm kiếm/lọc/sắp xếp/phân trang), chi tiết phim, trang xem phim.
- Đăng ký/đăng nhập/đăng xuất thật, lưu bền vững trong Excel, mật khẩu băm có muối.
- Đổi mật khẩu khi đã đăng nhập; quên mật khẩu với token dùng một lần, hết hạn 30 phút.
- Vai trò admin: thống kê, thêm/sửa/xóa phim (xóa kèm dữ liệu liên quan), xem danh sách tài khoản.
- Đánh giá 1–5 sao (gửi lại là cập nhật), danh sách xem sau, lịch sử xem, tăng lượt xem.
- Giao diện tối màu, animation, responsive, tiếng Việt, poster local có fallback, chạy offline.
- Bảo vệ CSRF cho mọi form POST, cookie session `HttpOnly` + `SameSite=Lax`, chặn open-redirect sau đăng nhập.
- Unit test + smoke test đi kèm, README và ảnh chụp màn hình đầy đủ.

### Còn thiếu / giới hạn có chủ đích

- **Video là clip demo 8 giây** đóng gói sẵn, không phải phim thật. Muốn phát file video riêng cho từng phim, bạn cần thêm cột đường dẫn video vào sheet `Movies` và sửa `templates/watch.html`.
- **Chưa có** xác thực email, đăng nhập mạng xã hội, thanh toán/gói thuê bao. Quên mật khẩu chạy ở chế độ demo: liên kết hiện trên trang thay vì gửi email thật.
- **Excel không hợp cho nhiều người dùng đồng thời ở quy mô lớn**: app khóa ghi trong một tiến trình, đủ cho bài tập và demo lớp học, nhưng không thay thế được database server thật. Đừng chạy nhiều tiến trình app cùng ghi vào một file Excel.
- Admin chưa có chức năng khóa/xóa tài khoản người dùng từ giao diện (cột `is_active` đã có sẵn trong Excel, sửa tay thành `0` là khóa được).
- `progress_seconds` trong `WatchHistory` hiện luôn là `0`, chưa ghi lại vị trí đang xem dở.

### Điều chưa chắc / cần bạn tự kiểm chứng

- App đã được kiểm thử kỹ trên Linux + Python 3.12.3. Trên Windows, code chỉ dùng thư viện đa nền tảng (Flask, openpyxl, đường dẫn `pathlib`) nên kỳ vọng chạy giống hệt, nhưng bạn nên chạy thử các lệnh ở mục 3 trên máy của mình một lần và báo lại nếu có khác biệt.
- Secret key mặc định trong `cineexcel/config.py` chỉ dành cho chạy local làm bài tập. Nếu đưa lên mạng thật, hãy đặt biến môi trường `CINEEXCEL_SECRET_KEY` thành một chuỗi bí mật riêng và đổi mật khẩu tài khoản demo.

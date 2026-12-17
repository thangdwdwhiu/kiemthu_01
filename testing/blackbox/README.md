# Kiểm thử hộp đen (black-box) — CineExcel

Tool Python nhúng trình duyệt (Qt WebEngine / Chromium) vào cửa sổ của mình, đọc test case từ file Excel, **tự thao tác trực tiếp trên giao diện web app** (gõ từng ký tự vào ô, chọn option, bấm nút) để người dùng nhìn thấy, rồi tự chấm PASS/FAIL và ghi vào cột `trạng thái`.

## Chạy nhanh

Nháy đúp `run_blackbox.bat` (hoặc `python blackbox_tool.py`).

Tool tự khởi động app CineExcel ở `http://127.0.0.1:5056` với **bản sao database tạm** — không đụng tới `data/database.xlsx` thật.

## Giao diện

```
+--------------------------------------------------------------+
| CineExcel · Kiểm thử hộp đen                 ● App demo (5056)|
| [Chọn file Excel…] [▶ Chạy test case] [▶▶ Chạy tất cả] [⏹ Dừng]|
+-----------------------+--------------------------------------+
| Bảng test case        |                                      |
| Mã | Module | Mô tả |  |   Trình duyệt nhúng (Chromium)       |
| ...  | Trạng thái    |  |   hiển thị web app, thấy từng thao    |
|                       |  |   tác gõ phím / bấm nút đang diễn ra |
| [xem trước các bước]  |  |                                      |
+-----------------------+--------------------------------------+
| Nhật ký chạy (PASS/FAIL + lý do)                              |
+--------------------------------------------------------------+
```

- Chọn 1 dòng → bấm **Chạy test case**; hoặc **Chạy tất cả**.
- Cột `Trạng thái` trong bảng và trong file Excel được tô xanh (PASS) / đỏ (FAIL).
- Nút **Dừng** dừng sau bước đang chạy.

## File Excel: `test-cases-blackbox.xlsx`

Sheet `TestCases` (dòng 1 là tiêu đề):

| Cột | Ý nghĩa |
|---|---|
| `Mã` | Ví dụ `BB-REG-01` |
| `Module` | Đăng ký / Đăng nhập / Quên mật khẩu / Tìm kiếm phim / Đổi mật khẩu |
| `Mô tả` | Tên test case cho người đọc |
| `input` | **JSON kịch bản thao tác** — tool đọc trực tiếp ô này để test |
| `output` | **JSON điều kiện mong đợi** — tool so khớp để chấm PASS/FAIL |
| `trạng thái` | Ban đầu để trống; tool ghi `PASS` hoặc `FAIL` |

> **Ba cột `Mã`, `Module`, `Mô tả` được ẩn sẵn trong Excel** để sheet gọn, chỉ hiện `input | output | trạng thái`. Tool vẫn đọc bình thường các cột ẩn. Muốn xem: bôi đen cột D → chuột phải → **Unhide** (hoặc định dạng cột A–C về Visible).
>
> **Mỗi lần chạy, tool xoá kết quả cũ rồi ghi đè kết quả mới**: bấm "Chạy tất cả" sẽ xoá sạch cột `trạng thái` của cả 22 dòng rồi ghi lại; bấm "Chạy test case" thì xoá và ghi đè đúng dòng đang chọn.

### Định dạng `input`

```json
{
  "page": "/login",
  "steps": [
    {"action": "fill",   "selector": "input[name=email]", "value": "demo@cineexcel.local"},
    {"action": "fill",   "selector": "input[name=password]", "value": "Demo@123"},
    {"action": "click",  "selector": "form.form-stack button[type=submit]"}
  ]
}
```

| action | Mô tả |
|---|---|
| `fill` | Bấm vào ô (`selector`), gõ từng ký tự (`value`) có viền cam cho thấy đang thao tác |
| `select` | Chọn option trong `<select>` và phát sự kiện `change` (app tự submit) |
| `click` | Bấm phần tử (nút, link) |
| `goto` | Chuyển sang trang khác, ví dụ `/profile` |
| `sleep` | Chờ `value` mili giây |

### Định dạng `output`

```json
{
  "url_contains": "/login",
  "url_not_contains": "/register",
  "text": ["Email hoặc mật khẩu không đúng."],
  "text_any": ["..."],
  "not_text": ["..."]
}
```

- `url_contains` / `url_not_contains`: chuỗi (hoặc mảng) phải có / không được có trong URL cuối.
- `text`: mọi chuỗi phải xuất hiện trong nội dung trang (bỏ qua khác biệt khoảng trắng).
- `text_any`: chỉ cần một chuỗi xuất hiện.
- `not_text`: không chuỗi nào được xuất hiện.

## 22 test case hiện có

| Module | Số case | Nội dung chính |
|---|---|---|
| Đăng ký | 6 | thành công, mật khẩu không khớp, mật khẩu 7 ký tự, email sai định dạng, email trùng, họ tên 1 ký tự |
| Đăng nhập | 5 | thành công, sai mật khẩu, email không tồn tại, bỏ trống, tài khoản bị khóa |
| Quên mật khẩu | 4 | email tồn tại → có liên kết, email không tồn tại → không lộ, bỏ trống, sai định dạng |
| Tìm kiếm phim | 4 | từ khóa có kết quả, không có kết quả, lọc thể loại Hài, sắp xếp theo đánh giá |
| Đổi mật khẩu | 3 | sai mật khẩu hiện tại, đổi thành công, nhập lại không khớp |

## Cơ chế hoạt động

- **Cô lập từng test case:** trước mỗi case, tool chép lại `database.xlsx` gốc vào database tạm và xoá toàn bộ cookie của trình duyệt nhúng → mỗi case bắt đầu từ trạng thái sạch, chạy lại bao nhiêu lần kết quả vẫn như nhau.
- **Quan sát được:** tool bôi viền cam lên phần tử đang thao tác, gõ từng ký tự (khoảng 26 ms/ký tự), chờ trang tải xong rồi mới chấm.
- **Chấm điểm:** sau bước cuối, tool lấy `location.href` + `document.body.innerText` từ trình duyệt và so với `output`.
- **Ghi kết quả:** cập nhật ô `trạng thái` trong file Excel (tô màu) ngay sau mỗi case.

## Thêm test case mới

1. Mở `test-cases-blackbox.xlsx`, thêm dòng trong sheet `TestCases`.
2. Viết `input`/`output` JSON theo mẫu trên (hoặc sửa `build_blackbox_cases.py` rồi chạy lại để sinh file).
3. Mở lại tool (hoặc bấm **Chọn file Excel…**) → chạy.

## Thư viện

`requirements.txt`: `PySide6==6.12.1`, `openpyxl==3.1.5` (đã được `setup.py` ở thư mục gốc cài tự động).

## Lưu ý

- **Có thể để file Excel mở để xem trạng thái cập nhật trực tiếp.** Khi file đang bị Excel khoá ghi, tool tự ghi thẳng vào workbook đang mở qua Excel COM (`GetActiveObject("Excel.Application")`) rồi lưu lại. Nếu không điều khiển được Excel (hoặc file bị chương trình khác khoá), tool ghi cảnh báo vàng trong nhật ký — khi đó hãy đóng file rồi chạy lại.
- Cửa sổ tool nên **maximize** để xem web app rõ nhất.
- Nếu mở app demo bằng tay trước đó ở cổng 5000 thì không ảnh hưởng — tool tự chọn cổng trống trong dải 5056–5067.
- Khi đóng tool, app nội bộ và thư mục database tạm được dọn sạch (kể cả tiến trình con của Python).

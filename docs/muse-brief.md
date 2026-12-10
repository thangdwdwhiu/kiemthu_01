# Brief gửi Muse web

Chào Muse,

Mình đang làm bài tập môn Kiểm thử phần mềm và cần một web app thật để làm "vật liệu" cho bài. Nhờ bạn làm giúp mình một app xem phim.

## Mình muốn gì

- Một web app về phim ảnh: trang chủ, danh sách phim, xem chi tiết phim.
- Có đăng ký và đăng nhập thật (tài khoản lưu lại được), có đăng xuất, và nếu được thì phân biệt người dùng thường với admin.
- Giao diện đẹp, hiện đại, hiệu ứng sống động: chuyển cảnh mượt, hover, animation khi danh sách phim hiện ra, hiệu ứng ở trang đăng nhập/đăng ký. Mình thích kiểu tối màu, sang, giống các trang streaming phim.
- Responsive, dùng được trên điện thoại.
- Giao diện tiếng Việt.

## Về dữ liệu

Đừng dùng MySQL/Postgres/Mongo gì cả, mình muốn đơn giản: dùng file Excel (.xlsx) làm database luôn. Tài khoản, phim và dữ liệu liên quan cứ lưu vào các sheet trong file Excel, đọc/ghi trực tiếp. Máy mình có Node 22 và Python 3.14, bạn chọn gì cũng được miễn chạy được trên Windows.

## Bạn cứ tự quyết

Stack, thư viện, cấu trúc thư mục, cách đặt tên... mình không ép. Bạn thấy cách nào ra sản phẩm tốt và dễ bảo trì thì làm, chỉ cần đừng làm dở dang kiểu demo nửa vời.

Một chút ngữ cảnh để bạn cân: sau này mình sẽ phải kiểm thử hộp trắng (đọc code, vẽ đồ thị luồng, đo coverage) trên chính app này, nên nếu tự nhiên bạn thấy chỗ nào nên tách phần xử lý nghiệp vụ ra cho gọn gàng, dễ đọc thì làm giúp mình. Không thì tùy bạn, mình không bắt buộc.

## Khi xong, bàn giao cho mình những thứ này

1. Toàn bộ source code (cho mình tải về dạng zip hoặc link repo).
2. Một file README / tài liệu bàn giao ghi rõ:
   - App làm được gì, có những màn hình và chức năng nào.
   - Dùng công nghệ gì, phiên bản gì.
   - Cách cài và chạy từ đầu: đúng từng lệnh, chạy ở thư mục nào.
   - Chạy xong thì mở địa chỉ nào (cổng bao nhiêu).
   - Cấu trúc thư mục, file nào làm gì, nhất là chỗ xử lý logic chính.
   - File Excel database nằm ở đâu, có những sheet nào, mỗi sheet có cột gì, ý nghĩa từng cột.
   - Tài khoản demo (email/mật khẩu) nếu có, kể cả tài khoản admin.
   - Những gì đã làm xong, những gì còn thiếu hoặc bạn chưa chắc.
3. Vài ảnh chụp màn hình các trang chính.

## Để mình kiểm tra là app thật sự chạy được

- Tải về, làm đúng hướng dẫn của bạn là app lên, không phải sửa gì thêm.
- Đăng ký một tài khoản mới, đăng nhập được, tắt app bật lại thì tài khoản vẫn còn (tức là đã ghi vào Excel thật).
- Đăng nhập sai mật khẩu thì báo lỗi tử tế.

Không cần hỏi lại mình nhiều đâu, bạn thấy hợp lý thì cứ quyết rồi làm. Có gì vướng thật thì hỏi.

Cảm ơn Muse.

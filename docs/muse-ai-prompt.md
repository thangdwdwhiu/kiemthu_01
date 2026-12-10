# Prompt gửi https://muse.ai

Chào Muse, mình cần bạn giúp mình dựng một web app hoàn chỉnh, chạy được thật, rồi đóng gói cho mình tải về.

**Bối cảnh:** mình đang làm bài tập môn Kiểm thử phần mềm. Mình cần một web app thật để sau này kiểm thử hộp trắng trên chính code của nó (đọc code, vẽ đồ thị luồng, đo coverage). Nên app phải là code thật, chạy thật, không phải mockup hay ảnh giao diện.

**App mình muốn:** một web app xem phim.
- Trang chủ + danh sách phim + trang chi tiết phim.
- Đăng ký và đăng nhập thật, tài khoản lưu lại được, có đăng xuất. Nếu hợp lý thì thêm vai trò admin.
- Giao diện đẹp, hiện đại, hiệu ứng sống động: chuyển trang mượt, hover, animation khi danh sách phim hiện ra, hiệu ứng ở trang đăng nhập/đăng ký. Mình thích kiểu tối màu, sang, giống các trang streaming phim.
- Responsive, dùng được trên điện thoại. Giao diện tiếng Việt.
- Không phụ thuộc API trả phí hay key bí mật nào. Nếu cần ảnh poster thì dùng ảnh local hoặc có fallback khi không tải được, đừng để app vỡ giao diện khi offline.

**Về dữ liệu:** đừng dùng MySQL/Postgres/Mongo. Mình muốn đơn giản: dùng file Excel (.xlsx) làm database luôn. Tài khoản, phim và dữ liệu liên quan lưu vào các sheet trong file Excel, đọc ghi trực tiếp. Mật khẩu thì đừng lưu dạng thô.

**Bạn cứ tự quyết:** stack, thư viện, kiến trúc, cách đặt tên, mình không ép. Bạn thấy cách nào ra sản phẩm tốt và dễ bảo trì thì làm. Chỉ cần chạy được trong VM của bạn và trên máy Windows của mình sau khi tải về.

Một chút ngữ cảnh để bạn cân, không bắt buộc: sau này mình sẽ phải kiểm thử hộp trắng trên app này, nên nếu tự nhiên bạn thấy chỗ nào nên tách phần xử lý nghiệp vụ ra thành hàm riêng cho gọn và dễ đọc thì làm giúp mình.

**Trước khi bàn giao, bạn tự chạy thử giúp mình:** cài dependencies, khởi động app, mở các trang chính, đăng ký một tài khoản mới rồi đăng nhập lại, tắt app bật lại xem tài khoản còn không, và thử đăng nhập sai mật khẩu xem có báo lỗi tử tế không. Có lỗi thì sửa rồi mới giao.

**Bàn giao cho mình:**
1. Một file zip toàn bộ source code để mình tải về, kèm link tải. Đừng đóng gói node_modules, .venv, __pycache__ hay file rác.
2. File README.md trong đó ghi rõ:
   - App làm được gì, có những màn hình và chức năng nào.
   - Dùng công nghệ gì, phiên bản gì (kèm package.json hoặc requirements.txt có ghim phiên bản).
   - Cách cài và chạy từ đầu: đúng từng lệnh, chạy ở thư mục nào, cho cả Linux và Windows nếu khác nhau.
   - Chạy xong mở địa chỉ nào, cổng bao nhiêu.
   - Cấu trúc thư mục, file nào làm gì, nhất là chỗ chứa logic nghiệp vụ chính.
   - File Excel database nằm ở đâu, có những sheet nào, mỗi sheet có cột gì và ý nghĩa từng cột.
   - Tài khoản demo nếu có, kể cả admin, ghi rõ email và mật khẩu.
   - Những gì đã xong, những gì còn thiếu, chỗ nào bạn chưa chắc.
3. Vài ảnh chụp màn hình các trang chính.

Không cần hỏi lại mình nhiều, bạn thấy hợp lý thì cứ quyết rồi làm. Vướng thật thì hỏi. Cảm ơn bạn.

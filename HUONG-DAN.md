# Hướng dẫn cài đặt và sử dụng "Sổ giao hàng"

## 1. Tạo Google Sheet và triển khai Apps Script

1. Tạo một Google Sheet mới (chỉ chia sẻ cho người quản lý, **không** chia sẻ công khai).
2. Vào **Tiện ích mở rộng > Apps Script**, xóa code mặc định và dán toàn bộ nội dung file `Code.gs`, sau đó lưu lại.
3. Vào **Cài đặt dự án** (biểu tượng bánh răng) > **Thuộc tính tập lệnh > Thêm thuộc tính tập lệnh**:
   - Thuộc tính: `GEMINI_KEY` — Giá trị: API key lấy từ [Google AI Studio](https://aistudio.google.com/).
   - *(Tùy chọn)* `GEMINI_MODEL` — Mặc định là `gemini-3.5-flash-lite`.
4. Quay lại trình soạn thảo, chọn hàm `setup` ở thanh công cụ trên cùng, bấm **Chạy** và cấp quyền truy cập Sheet + dịch vụ ngoài.
   - Hàm này tạo 3 trang tính tách biệt gọn gàng:
     - `DonHang` (7 cột: `Mã vận đơn`, `Tiền phải thu`, `Hình thức thu`, `Shipper`, `Giờ giao`, `SĐT nhận`, `Bản đồ GPS`) — phục vụ **Module 1 (Tạo QR)** và **Module 3 (Báo cáo)**.
     - `KhachHang` (10 cột: `SĐT`, `Tên khách`, `Địa chỉ`, `Ghi chú vị trí`, `Vĩ độ`, `Kinh độ`, `Sai số (m)`, `Bản đồ`, `Cập nhật lúc`, `Người cập nhật`) — mỗi SĐT đúng 1 dòng, phục vụ **Module 2 (Tìm kiếm theo SĐT)**, **Module 4 (Thêm mới khách)** và cảnh báo lệch GPS.
     - `Shipper` (3 cột: `Tên`, `PIN`, `Quản lý (x)`).
   - *(Nếu Sheet đã có trang `DonHang` theo mẫu cũ 12–15 cột, hàm `setup()` sẽ **tự sao lưu sang `DonHang_Backup`** và chuyển đổi tự động toàn bộ đơn + tọa độ khách sang 2 bảng mới mà không mất dữ liệu).*
5. Mở trang tính `Shipper`, điền danh sách tài khoản từ dòng 2 (`Tên`, `PIN` 6 số, đánh `x` ở cột C cho người quản lý).
6. Vào **Triển khai > Triển khai mới > Ứng dụng web**:
   - Thực thi với tư cách: **Tôi**
   - Ai có quyền truy cập: **Bất kỳ ai**
   - Bấm **Triển khai** và sao chép URL dạng `https://script.google.com/macros/s/.../exec`.

> Khi cập nhật `Code.gs` bản mới (`v4.0`): dán đè `Code.gs` → chạy `setup()` 1 lần (tự sao lưu `DonHang_Backup` & tách dữ liệu sang `DonHang` + `KhachHang`) → **Triển khai > Quản lý bản triển khai > Sửa > Phiên bản mới > Triển khai**.

## 2. Đưa lên GitHub Pages

1. Đảm bảo dòng `const API` trong `index.html` khớp URL Web App ở bước 1.6.
2. Đẩy 4 tệp sạch (`index.html`, `Code.gs`, `HUONG-DAN.md`, `.gitignore`) lên nhánh `main` của repo GitHub.
   - **Tuyệt đối không** đưa `GEMINI_KEY`, PIN, ảnh đơn hàng hay SĐT khách vào repo.
3. Bật **Settings > Pages** → **Deploy from a branch** → `main` / `/ (root)` → **Save**.

## 3. Cách sử dụng 4 module trên màn hình chính

Sau khi đăng nhập và bật **GPS chính xác**, màn hình chính gồm 4 module:

1. **Tạo QR:**
   - Tải 1 hoặc nhiều ảnh đơn hàng → app đọc mã vận đơn (hiện **mã QR** ngay bên dưới), SĐT người nhận, tiền phải thu.
   - Tự kiểm tra SĐT trên sổ: báo **SĐT mới** hay **SĐT đã có**; nếu vị trí GPS mới lệch quá **100m** so với vị trí đã lưu sẽ bật **cảnh báo đỏ**, hiển thị cả 2 chấm trên bản đồ phía dưới và cho chọn có cập nhật vị trí mới hay giữ vị trí cũ.
   - Có ô **Ghi chú vị trí** (VD: *Nhà 2 tầng màu vàng*) và **bản đồ trực quan** phía dưới để kiểm tra vị trí trước khi bấm chọn hình thức thanh toán (`Tiền mặt` / `QR` / `Chuyển khoản`) — bấm chọn là tự lưu thành công luôn.
2. **Tìm kiếm:**
   - Tải 1 hoặc nhiều ảnh đơn hàng (hoặc nhập tay SĐT) → app đọc SĐT người nhận và ghim toàn bộ vị trí tìm thấy lên **bản đồ** (kèm ghi chú vị trí và nút **Chỉ đường Google Maps**).
   - SĐT nào chưa có tọa độ trong sổ sẽ hiện **cảnh báo nổi bật** kèm nút chuyển nhanh sang **Thêm mới khách**.
3. **Báo cáo:**
   - Xem tổng số đơn thành công, tổng tiền, tách theo hình thức thanh toán và shipper theo khoảng ngày (`Hôm nay`, `Hôm qua`, `Tháng này`, hoặc chọn `Từ ngày` – `Đến ngày`).
   - **Quản lý** chọn lọc được tất cả hoặc từng shipper; **shipper thường** chỉ thấy dữ liệu của chính mình.
4. **Thêm mới khách:**
   - Tự nhập tay SĐT, tên, địa chỉ, ghi chú vị trí; **tọa độ GPS bắt trực tiếp theo máy** kèm bản đồ kiểm tra (có cảnh báo nếu SĐT đã tồn tại và lệch vị trí cũ).

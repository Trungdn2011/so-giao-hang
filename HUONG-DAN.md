# Hướng dẫn cài đặt và sử dụng "Sổ giao hàng"

## 1. Tạo Google Sheet và triển khai Apps Script

1. Tạo một Google Sheet mới (chỉ chia sẻ cho người quản lý, **không** chia sẻ công khai).
2. Vào **Tiện ích mở rộng > Apps Script**, xóa code mặc định và dán toàn bộ nội dung file `Code.gs`, sau đó lưu lại.
3. Vào **Cài đặt dự án** (biểu tượng bánh răng) > **Thuộc tính tập lệnh > Thêm thuộc tính tập lệnh**:
   - Thuộc tính: `GEMINI_KEY` — Giá trị: API key lấy từ [Google AI Studio](https://aistudio.google.com/).
   - *(Tùy chọn)* `GEMINI_MODEL` — Mặc định là `gemini-3.5-flash-lite` (model ổn định, tốc độ nhanh, chi phí thấp theo tài liệu Gemini API).
4. Quay lại trình soạn thảo, chọn hàm `setup` ở thanh công cụ trên cùng, bấm **Chạy** và cấp quyền truy cập Sheet + dịch vụ ngoài.
   - Hàm này tạo 2 trang tính: `DonHang` (12 cột) và `Shipper` (3 cột), tự định dạng Text cho mã vận đơn, SĐT, PIN và giờ.
5. Mở trang tính `Shipper`, điền danh sách tài khoản từ dòng 2:
   - Cột A (`Tên`): tên shipper hoặc quản lý.
   - Cột B (`PIN`): mã PIN (nên dùng 6 chữ số).
   - Cột C (`Quản lý (x)`): đánh chữ `x` cho người quản lý (xem được cả nhóm); shipper thường để trống.
6. Vào **Triển khai > Triển khai mới > Ứng dụng web**:
   - Thực thi với tư cách: **Tôi**
   - Ai có quyền truy cập: **Bất kỳ ai**
   - Bấm **Triển khai** và sao chép URL dạng `https://script.google.com/macros/s/.../exec`.
   - *(Kiểm tra nhanh)* Mở URL này trên trình duyệt, thấy `{"ok":true,"service":"SoGiaoHang",...}` là đã chạy đúng.

> Khi sửa `Code.gs` về sau: chọn **Triển khai > Quản lý bản triển khai > Sửa > Phiên bản mới** để URL không bị đổi.

## 2. Đưa `index.html` lên GitHub Pages

1. Mở `index.html`, thay dòng:
   ```js
   const API='DÁN_URL_APPS_SCRIPT_VÀO_ĐÂY';
   ```
   bằng URL Web App vừa sao chép ở bước 1.6.
2. Tạo kho GitHub (repository) và đẩy `index.html` (cùng `Code.gs`, `HUONG-DAN.md`, `.gitignore`) lên nhánh `main`.
   - **Tuyệt đối không** đưa `GEMINI_KEY`, PIN, ảnh đơn hàng hay SĐT khách vào repo.
3. Trong repo GitHub, vào **Settings > Pages**:
   - Source: **Deploy from a branch**
   - Branch: `main` / `/ (root)` > bấm **Save**.
4. Sau 1–2 phút, mở link `https://<ten-github>.github.io/<ten-repo>/` trên điện thoại (HTTPS bắt buộc để lấy GPS).
5. Trên điện thoại, chọn **Thêm vào màn hình chính** để dùng như app.

## 3. Cách sử dụng hằng ngày

- **Đăng nhập**: nhập Tên và PIN. Sai quá 5 lần sẽ tạm khóa 10 phút.
- **Tải ảnh đơn giao thành công (tự lưu)**: chọn sẵn **Hình thức thu mặc định** (**Tiền mặt**, **QR**, **Chuyển khoản** — chỉ ghi lại, không tạo QR thanh toán), rồi bấm **+ Chọn ảnh đơn giao thành công**. App lấy GPS (bắt buộc có GPS mới cho lưu), đọc 1 hoặc nhiều ảnh và **tự động lưu thẳng** vào Google Sheet ở trạng thái **Thành công** (chặn trùng mã).
- **Xem QR, đổi hình thức thu & sửa thông tin**: mã **QR của mã vận đơn** hiện trực tiếp ngay dưới mã vận đơn. Trên mỗi thẻ đơn đều có 3 nút **QR / Tiền mặt / Chuyển khoản** (bấm 1 chạm để đổi và tự cập nhật lên Sheet) và cho phép sửa mã/SĐT/tiền nếu ảnh đọc thiếu hoặc nhầm.
- **Đối soát cuối ngày**: chọn **Ngày đối soát** để xem tổng số đơn thành công, tổng tiền, tách theo hình thức thu và tách theo từng shipper. Quản lý xem được cả nhóm, shipper chỉ xem đơn của mình.

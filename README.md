# App ngày hiến máu

App cho cộng tác viên (CTV) quản lý người hiến máu tại điểm hiến: check-in, check-out, xem tổng quan.

| Phần | Ở đâu |
| --- | --- |
| Giao diện | `index.html`, chạy trên GitHub Pages |
| Địa chỉ máy chủ | `cau-hinh.js` |
| Máy chủ | `may-chu/Code.gs`, dán vào Google Apps Script |
| Bản dùng thử, dữ liệu giả | `dung-thu.js`, chỉ chạy khi `cau-hinh.js` để trống |

## Cài đặt (làm một lần, trên máy tính)

1. Mở [script.new](https://script.new) bằng tài khoản Google đọc được sheet đăng ký.
2. Xóa code có sẵn, dán toàn bộ `may-chu/Code.gs`. Thay `DAN_ID_SHEET_DANG_KY_VAO_DAY` bằng ID sheet đăng ký.
3. Chọn hàm `caiDat`, bấm **Chạy** và cấp quyền. Nhật ký thực thi hiện link sheet dữ liệu và mã PIN.
4. Bấm **Triển khai > Tùy chọn triển khai mới > Ứng dụng web**. Chọn thực thi bằng **Tôi**, người có quyền truy cập là **Bất kỳ ai**.
5. Chép URL kết thúc bằng `/exec` vào `cau-hinh.js`.

Sửa `Code.gs` sau này thì phải vào **Quản lý các bản triển khai > Chỉnh sửa > Phiên bản mới** để URL giữ nguyên.

## Trước ngày hiến máu

Tập dượt xong, mở dự án Apps Script, chọn hàm `xoaDuLieuThu` rồi bấm **Chạy**. Dữ liệu thử được cất sang tab "Lưu…" và số phiếu cấp lại từ 001. Không chạy hàm này trong ngày hiến máu.

## Trong ngày hiến máu

- **Check-in:** tìm tên, so giấy tờ, nhập CCCD, bấm cấp số, ghi số lên phiếu.
- **Chưa đăng ký:** cho quét mã QR form BTC rồi bấm "Làm mới", hoặc bấm "Đăng ký giúp".
- **Check-out:** gõ số phiếu, ghi kết quả, đánh dấu quà và giấy hiến máu.
- **Bấm nhầm:** mở lại người đó để hủy số (chưa check-out) hoặc sửa kết quả (đã check-out).

## Bảo mật

- Không đưa ID sheet, mã PIN hoặc dữ liệu người đăng ký lên repo này.
- Sheet dữ liệu có số CCCD: chỉ chia sẻ cho người trong BTC thật sự cần.
- Đổi PIN trong tab "Cài đặt" thì mọi điện thoại phải đăng nhập lại.

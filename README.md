# DKKCB – bản cấu hình theo Google Sheet hiện tại

## Cấu hình đã điền
- Spreadsheet ID: `1R_jp5KFj-v8T8A8aFtZJgHqJisbDSKHsLb5QhsjNvQI`
- Sheet nhân viên: `DSCNV`
- Cột CCCD: C (`SoCanCuoc`)
- Theo ảnh DSCNV: B = Họ tên, C = Số căn cước, D = Mã NV, F = Phòng ban, H = Chức vụ.
- CCCD được đọc bằng `getDisplayValues()` để giữ số 0 ở đầu.

## Chức năng
- Tra cứu bằng CCCD đúng 12 chữ số.
- Nút mắt để ẩn/hiện CCCD khi nhập.
- Admin có nút xuất danh sách đăng ký ra Excel.
- Apps Script mở Google Sheet bằng `SpreadsheetApp.openById()`.

## Triển khai
1. Giải nén ZIP.
2. Trong Apps Script hiện tại, thay nội dung `Code.gs` bằng file trong ZIP.
3. Kiểm tra `SPREADSHEET_ID` và `DSCNV_CCCD_COLUMN` ở đầu Code.gs (đã cấu hình).
4. Lưu và triển khai lại Web App (Deploy > Manage deployments > Edit > New version).
5. Đưa `index.html` và `admin.html` lên GitHub Pages như cấu trúc repo hiện tại.

Lưu ý: Không gửi công khai quyền chỉnh sửa Google Sheet. Tài khoản triển khai Apps Script phải có quyền truy cập Sheet.

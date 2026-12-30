# BIDV Run Challenge Tracker (GitHub Pages)

Website thể thao theo dõi thử thách chạy bộ nhóm 20 người, tích hợp **logo BIDV Run**, **bảng vàng Top 3**, **mã VietQR BIDV**, **quy trình gửi & duyệt kết quả hợp lệ (Admin PIN)** và **đồng bộ JSON/GitHub**.

## 1. Triển khai lên GitHub Pages (miễn phí, ~3 phút)
1. Tạo 1 Repository mới trên GitHub (Public), ví dụ: `bidv-run-tracker`.
2. Chọn **Add file → Upload files**, tải lên 3 file: `index.html`, `logo-bidv-run.png`, `data.json` rồi bấm **Commit changes**.
3. Vào **Settings → Pages → Source**: chọn **Deploy from a branch** → branch `main` → folder `/ (root)` → **Save**.

## 2. Quy trình Gửi & Duyệt kết quả hợp lệ
- **Thành viên:** Bấm **Gửi kết quả** → nhập ngày chạy, km, pace (`mm:ss`), link Strava/ảnh Zalo → hệ thống tự kiểm tra điều lệ (`>= 1km`, `pace 4:00 - 15:00`, ngoài trời có map). Kết quả nằm ở mục **Chờ duyệt**, chưa cộng vào bảng chính thức.
- **Admin:** Bấm **Duyệt bài** → nhập PIN Admin → **Duyệt & +KM** hoặc **Từ chối**.
- **Nộp phạt:** Thành viên quét VietQR → **Gửi xác nhận đã nộp tiền** → Thủ quỹ mở **Duyệt bài → Duyệt nộp tiền**, nhập PIN Thủ quỹ và xác nhận.
- Dữ liệu dùng chung nằm ở Google Sheet: `ThanhVien` (KM, tiền đã nộp), `HoatDong`, `XacNhanNopTien`, `QuyNhom`, `CauHinh`, `ThuThach`.

## 3. Cập nhật Code.gs trên Google Sheet
1. Mở Sheet → **Extensions → Apps Script**, dán toàn bộ `Code.gs` vào.
2. Điền `ADMIN_PIN` và `TREASURER_PIN` ở đầu file. **Chỉ điền trong Apps Script, không đưa PIN thật lên GitHub** (repo công khai).
3. **Deploy → Manage deployments → Edit → Version: New version → Deploy** (giữ nguyên đường link cũ). Chỉ bấm Lưu thì web vẫn chạy bản cũ.

## 4. Cập nhật web
Tải lên từng file (`index.html`...), không tải file `.zip`: GitHub không tự giải nén nên web sẽ không thay đổi.

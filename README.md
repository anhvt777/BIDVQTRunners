# BIDV Run Challenge Tracker (GitHub Pages)

Website thể thao theo dõi thử thách chạy bộ nhóm 20 người, tích hợp **logo BIDV Run**, **bảng vàng Top 3**, **mã VietQR BIDV**, **quy trình gửi & duyệt kết quả hợp lệ (Admin PIN)** và **đồng bộ JSON/GitHub**.

## 1. Triển khai lên GitHub Pages (miễn phí, ~3 phút)
1. Tạo 1 Repository mới trên GitHub (Public), ví dụ: `bidv-run-tracker`.
2. Chọn **Add file → Upload files**, tải lên 3 file: `index.html`, `logo-bidv-run.png`, `data.json` rồi bấm **Commit changes**.
3. Vào **Settings → Pages → Source**: chọn **Deploy from a branch** → branch `main` → folder `/ (root)` → **Save**.

## 2. Quy trình Gửi & Duyệt kết quả hợp lệ
- **Thành viên:** Bấm **Gửi kết quả** → nhập ngày chạy, km, pace (`mm:ss`), link Strava/ảnh Zalo → hệ thống tự kiểm tra điều lệ (`>= 1km`, `pace 4:00 - 15:00`, ngoài trời có map). Kết quả nằm ở mục **Chờ duyệt**, chưa cộng vào bảng chính thức.
- **Admin:** Bấm **Duyệt bài** → nhập mã PIN (mặc định: `2027`, đổi được trong nút **Quy định**) → bấm **Duyệt & +KM** hoặc **Từ chối**.
- **Lưu ý quan trọng về GitHub Pages:** Do GitHub Pages là web tĩnh (không có cơ sở dữ liệu dùng chung), mỗi thay đổi trên trình duyệt chỉ lưu cục bộ. Để **cả 20 máy cùng thấy kết quả mới**, sau khi duyệt hãy bấm **JSON → Tải data.json** và cập nhật đè vào file `data.json` trên GitHub.
  - Nếu sau này muốn cả 20 người gửi bài trên điện thoại và Admin duyệt trực tiếp thời gian thực mà không cần tải file JSON, nhóm có thể gắn thêm **Google Forms + Google Sheets** hoặc **Firebase/Supabase** (miễn phí).

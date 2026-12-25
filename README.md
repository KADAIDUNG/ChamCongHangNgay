# Phần mềm Chấm Công Hằng Ngày & Quản Lý Nhân Sự Kho

Ứng dụng Web + Mobile (PWA) giúp thao tác chấm công hằng ngày, phân công người hỗ trợ, báo cáo quân số nhanh (Zalo/Teams) và quản lý nhân sự, đồng bộ **2 chiều trực tiếp** với Google Sheets (`NhanSu`, `ChamCong`, `TongHop`) thông qua Google Apps Script API.

## Truy cập trực tuyến (GitHub Pages)

- **Link Web & Mobile App:** `https://kadaidung.github.io/ChamCongHangNgay/`

> **Bảo mật dữ liệu:** Repo công khai này **không lưu bất kỳ thông tin nhân sự thật nào**. Toàn bộ dữ liệu thật nằm riêng trong Google Sheet của bạn và được đồng bộ trực tiếp khi bạn kết nối link Web App Apps Script.

## Cấu trúc dự án

- `index.html` — Giao diện Web + Mobile PWA (tự động thích ứng máy tính và điện thoại, có nút **⚙️ Kết nối Sheet** để gắn link Google Apps Script Web App).
- `manifest.json` — Cấu hình PWA hỗ trợ **Thêm vào màn hình chính** trên iPhone & Android.
- `Code.gs` — Backend Google Apps Script (hỗ trợ cả JSON API `doGet`/`doPost` cho GitHub Pages lẫn chạy trực tiếp trong Google Sheets).

## Hướng dẫn kết nối GitHub Pages với Google Sheet (2 bước)

1. **Triển khai `Code.gs` trên Google Apps Script:**
   - Mở Google Sheet → **Tiện ích mở rộng (Extensions)** → **Apps Script**.
   - Dán mã trong `Code.gs` vào `Code.gs` và lưu (`Ctrl + S`).
   - Bấm **Triển khai (Deploy)** → **Tạo bản triển khai mới (New deployment)** → chọn **Ứng dụng web (Web app)**:
     - *Thực thi với tư cách (Execute as):* **Tôi (Me)**.
     - *Ai có quyền truy cập (Who has access):* **Bất kỳ ai (Anyone)** *(cần thiết để trang GitHub Pages gọi được API không lỗi CORS)*.
   - Bấm **Triển khai** và copy đường link **Web app URL** (`https://script.google.com/macros/s/.../exec`).
2. **Kết nối trên GitHub Pages:**
   - Mở `https://kadaidung.github.io/ChamCongHangNgay/` trên máy tính hoặc điện thoại.
   - Bấm **⚙️ Kết nối Sheet**, dán **Web app URL** vừa copy và bấm **Lưu & Kết nối**.
   - Bạn có thể bấm **Copy link chia sẻ** ngay trong hộp thoại để gửi cho điện thoại hoặc đồng nghiệp mở ra là tự kết nối sẵn!

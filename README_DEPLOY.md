# Hướng dẫn triển khai hệ thống PCGD-XMC trên Cloud miễn phí (FastAPI + PostgreSQL/SQLite)

## 1. Kiến trúc phù hợp cho ~40.000 dân (nhiều người truy cập trình duyệt)
- **Backend & Giao diện Web:** Python `FastAPI` + `Jinja2` + `pandas` + `openpyxl`.
- **Cơ sở dữ liệu:**
  - Dùng **PostgreSQL miễn phí** (ví dụ Neon hoặc Supabase) qua biến môi trường `DATABASE_URL` để nhiều người cùng ghi/đọc dữ liệu an toàn hơn SQLite khi chạy trên Cloud.
  - Nếu chạy thử nghiệm nhanh trên máy cá nhân, mặc định hệ thống tự dùng file `pcgd_phuong.db` (SQLite).

## 2. Các bước đưa lên Cloud miễn phí (ví dụ Render + PostgreSQL)
1. Tạo thư mục dự án gồm: `main.py`, `requirements.txt`, `templates/index.html`.
2. Đẩy mã nguồn lên một kho lưu trữ Git (GitHub/GitLab).
3. Tạo tài khoản trên nền tảng Cloud hỗ trợ Web Service miễn phí (ví dụ Render) và tạo một database PostgreSQL miễn phí.
4. Tạo **Web Service** mới trỏ vào repo:
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `uvicorn main:app --host 0.0.0.0 --port $PORT`
5. Thiết lập **Environment Variables**:
   - `DATABASE_URL`: chuỗi kết nối PostgreSQL của bạn.
   - `SECRET_KEY`: một chuỗi ngẫu nhiên bảo mật.
   - `ADMIN_EMAIL` & `ADMIN_PASSWORD`: tài khoản quản trị ban đầu.
   - `SMTP_HOST`, `SMTP_PORT`, `SMTP_USER`, `SMTP_PASS` (tùy chọn): nếu có, hệ thống sẽ gửi mã OTP qua email thật; nếu chưa cấu hình, giao diện sẽ hiển thị mã OTP thử nghiệm để kiểm thử quy trình.

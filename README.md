# Ex_be — Backend FastAPI cho BáoGiá AI

Backend **Python + FastAPI** hỗ trợ:
- **Gemini API** (bóc tách tin nhắn số lượng, đọc sơ đồ nguyên lý và OCR ảnh chụp giấy tờ ngoài).
- **Excel nhiều sheet** (`openpyxl`): kiểm tra sheet, import kho bảng kê giá từ nhiều sheet, xuất báo giá nhiều sheet có sheet `TongHop` công thức xuyên sheet, và đổ dữ liệu vào file `.xlsx` nhiều sheet có sẵn của khách.
- **Đăng nhập JWT & Kiểm soát Admin tổng**: tạo sẵn tài khoản `admin` / `Admin@123` (toàn quyền sửa báo giá, phê duyệt khóa sổ, quản lý tài khoản và xem Nhật ký kiểm soát Audit Log) và `nhanvien` / `Staff@123`.

## Cài đặt & chạy cục bộ

```bash
python3 -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
cp .env.example .env        # Điền GEMINI_API_KEY vào file .env (KHÔNG commit file .env lên Git)
uvicorn app.main:app --reload --port 8000
```

- Swagger API Docs: `http://localhost:8000/docs`
- Health Check: `http://localhost:8000/api/health`
- Frontend repository: https://github.com/duongtien291102/Ex_fe

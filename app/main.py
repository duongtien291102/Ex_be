from contextlib import asynccontextmanager
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse
from sqlalchemy import inspect, text

from app.config import settings
from app.database import Base, SessionLocal, engine
from app.routers import attachments, auth, catalog, pricing_config, quotes
from app.services.auth_service import seed_default_users


def _ensure_schema_columns() -> None:
    """Đảm bảo nâng cấp cột mới an toàn cho DB SQLite/Postgres đang chạy thực tế."""
    insp = inspect(engine)
    if "quote_items" in insp.get_table_names():
        cols = {c["name"] for c in insp.get_columns("quote_items")}
        if "vat_rate" not in cols:
            with engine.begin() as conn:
                conn.execute(text("ALTER TABLE quote_items ADD COLUMN vat_rate FLOAT DEFAULT 10.0"))


@asynccontextmanager
async def lifespan(_app: FastAPI):
    Base.metadata.create_all(bind=engine)
    _ensure_schema_columns()
    db = SessionLocal()
    try:
        seed_default_users(db)
    finally:
        db.close()
    yield


app = FastAPI(
    title=settings.app_name,
    version="1.0.0",
    description="API lập báo giá thông minh dùng Gemini API + Công thức Bao_gia_v6.0 + Form Cơ điện Tuấn Anh.",
    lifespan=lifespan,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=settings.cors_origin_list,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(auth.router)
app.include_router(catalog.router)
app.include_router(pricing_config.router)
app.include_router(quotes.router)
app.include_router(attachments.router)


@app.get("/api/health", tags=["System"])
def health_check():
    provider = settings.active_ai_provider
    model_name = (
        settings.gemini_model
        if provider == "gemini"
        else settings.openai_model
        if provider == "openai"
        else "local-fallback"
    )
    return {
        "status": "ok",
        "version": "1.0.0",
        "ai_configured": provider is not None,
        "ai_provider": provider or "none",
        "ai_model": model_name,
        "r2_configured": settings.r2_configured,
    }


PRIVACY_HTML = """<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Chính sách Quyền riêng tư & Hỗ trợ — BáoGiá AI</title>
  <style>
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: #F2F2F7; color: #1C1C1E; margin: 0; padding: 32px 16px; line-height: 1.6; }
    .card { max-width: 720px; margin: 0 auto; background: #FFFFFF; border-radius: 16px; padding: 28px; box-shadow: 0 2px 12px rgba(0,0,0,0.05); }
    h1 { font-size: 24px; margin-top: 0; }
    h2 { font-size: 17px; margin-top: 22px; }
    p, li { font-size: 14.5px; color: #3A3A3C; }
  </style>
</head>
<body>
  <div class="card">
    <h1>Chính sách Quyền riêng tư (Privacy Policy) — BáoGiá AI</h1>
    <p>Cập nhật lần cuối: 01/01/2027</p>
    <h2>1. Dữ liệu thu thập & Mục đích sử dụng</h2>
    <ul>
      <li><strong>Tài khoản đăng nhập</strong>: Tên đăng nhập và họ tên nội bộ dùng để xác thực quyền lập và kiểm duyệt bảng báo giá.</li>
      <li><strong>Camera & Thư viện ảnh</strong>: Chỉ sử dụng khi người dùng chủ động chụp ảnh giấy tờ, phiếu vật tư hoặc sơ đồ nguyên lý để trích xuất bảng báo giá Excel. Ứng dụng không truy cập camera hoặc ảnh chạy ngầm.</li>
      <li><strong>Tệp đính kèm</strong>: Các tệp sơ đồ, ảnh báo giá hoặc Excel mẫu do người dùng tải lên được lưu trữ bảo mật trên hạ tầng đám mây nội bộ của doanh nghiệp.</li>
    </ul>
    <h2>2. Chia sẻ dữ liệu bên thứ ba</h2>
    <p>Nội dung văn bản hoặc hình ảnh bảng vật tư được gửi qua kết nối mã hóa HTTPS tới dịch vụ Google Gemini API chỉ nhằm mục đích nhận diện ký tự (OCR) và bóc tách danh mục báo giá. Chúng tôi không bán hoặc chia sẻ dữ liệu cho bất kỳ bên quảng cáo nào.</p>
    <h2>3. Quyền kiểm soát & Xóa tài khoản</h2>
    <p>Người dùng có thể tự đổi mật khẩu hoặc yêu cầu xóa hoàn toàn tài khoản cá nhân trực tiếp ngay trong mục <strong>Tài khoản / Cài đặt</strong> của ứng dụng di động BáoGiá AI bất kỳ lúc nào.</p>
    <h2>4. Liên hệ Hỗ trợ (Support)</h2>
    <p>Mọi yêu cầu hỗ trợ kỹ thuật vui lòng liên hệ Quản trị viên hệ thống hoặc email: <strong>Ctytuananh68@gmail.com</strong>.</p>
  </div>
</body>
</html>"""


@app.get("/privacy", response_class=HTMLResponse, include_in_schema=False)
@app.get("/support", response_class=HTMLResponse, include_in_schema=False)
def privacy_and_support_page():
    return PRIVACY_HTML

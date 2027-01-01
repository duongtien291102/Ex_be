from contextlib import asynccontextmanager
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

from app.config import settings
from app.database import Base, SessionLocal, engine
from app.routers import attachments, auth, catalog, pricing_config, quotes
from app.services.auth_service import seed_default_users


@asynccontextmanager
async def lifespan(_app: FastAPI):
    Base.metadata.create_all(bind=engine)
    db = SessionLocal()
    try:
        seed_default_users(db)
    finally:
        db.close()
    yield


app = FastAPI(
    title=settings.app_name,
    version="0.3.0",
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
        "ai_configured": provider is not None,
        "ai_provider": provider or "none",
        "ai_model": model_name,
        "r2_configured": settings.r2_configured,
    }

from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    app_name: str = "BaoGia AI Backend"
    ai_provider: str = "gemini"
    gemini_api_key: str = ""
    openai_api_key: str = ""
    gemini_model: str = "gemini-3.5-flash"
    openai_model: str = "gpt-4o-mini"

    jwt_secret_key: str = "dev-secret-change-in-production-baogia-ai"
    jwt_expire_hours: int = 72

    default_admin_username: str = "admin"
    default_admin_password: str = "Admin@123"
    default_admin_name: str = "Quản trị viên tổng"

    database_url: str = "sqlite:///./data/baogia.db"
    cors_origins: str = "http://localhost:5173,http://127.0.0.1:5173"

    r2_account_id: str = ""
    r2_endpoint_url: str = ""
    r2_bucket_name: str = ""
    r2_access_key_id: str = ""
    r2_secret_access_key: str = ""

    model_config = SettingsConfigDict(
        env_file=".env",
        env_file_encoding="utf-8",
        extra="ignore",
    )

    @property
    def cors_origin_list(self) -> list[str]:
        return [origin.strip() for origin in self.cors_origins.split(",") if origin.strip()]

    @property
    def resolved_r2_endpoint(self) -> str:
        if self.r2_endpoint_url.strip():
            return self.r2_endpoint_url.strip().rstrip("/")
        if self.r2_account_id.strip():
            return f"https://{self.r2_account_id.strip()}.r2.cloudflarestorage.com"
        return ""

    @property
    def r2_configured(self) -> bool:
        return bool(
            self.resolved_r2_endpoint
            and self.r2_bucket_name.strip()
            and self.r2_access_key_id.strip()
            and self.r2_secret_access_key.strip()
        )

    @property
    def active_ai_provider(self) -> str | None:
        provider = (self.ai_provider or "gemini").lower().strip()
        if provider == "gemini" and self.gemini_api_key.strip():
            return "gemini"
        if provider == "openai" and self.openai_api_key.strip():
            return "openai"
        if self.gemini_api_key.strip():
            return "gemini"
        if self.openai_api_key.strip():
            return "openai"
        return None


settings = Settings()

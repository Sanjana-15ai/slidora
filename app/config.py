from pathlib import Path
from pydantic_settings import BaseSettings


class Settings(BaseSettings):
    APP_NAME: str = "Slidora"
    APP_SECRET_KEY: str = "slidora-dev-secret-key-change-in-prod"
    DATABASE_URL: str = "sqlite:///./slidora.db"

    ANTHROPIC_API_KEY: str = ""
    CLAUDE_MODEL: str = "claude-3-5-sonnet-20241022"

    GOOGLE_CSE_API_KEY: str = ""
    GOOGLE_CSE_CX: str = ""
    UNSPLASH_ACCESS_KEY: str = ""
    PEXELS_API_KEY: str = ""

    STORAGE_DIR: str = "./storage"
    LIBREOFFICE_BIN: str = "soffice"
    TRASH_RETENTION_DAYS: int = 30

    class Config:
        env_file = ".env"
        extra = "ignore"


settings = Settings()

STORAGE_PATH = Path(settings.STORAGE_DIR).resolve()
UPLOADS_DIR = STORAGE_PATH / "uploads"
TEMPLATES_STORAGE_DIR = STORAGE_PATH / "templates"
ASSETS_DIR = STORAGE_PATH / "assets"
OUTPUTS_DIR = STORAGE_PATH / "outputs"

for p in (STORAGE_PATH, UPLOADS_DIR, TEMPLATES_STORAGE_DIR, ASSETS_DIR, OUTPUTS_DIR):
    p.mkdir(parents=True, exist_ok=True)


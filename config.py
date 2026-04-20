import os
import secrets
from pathlib import Path

try:
    from dotenv import load_dotenv
except ModuleNotFoundError:
    def load_dotenv(*_args, **_kwargs):
        return False


BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")


def _bool_env(name, default=False):
    return os.environ.get(name, str(default)).strip().lower() in {"1", "true", "yes", "on"}


RUNNING_IN_DOCKER = _bool_env("RUNNING_IN_DOCKER", False)


class Config:
    ENV = os.environ.get("FLASK_ENV", "production")
    DEBUG = False
    TESTING = False
    RUNNING_IN_DOCKER = RUNNING_IN_DOCKER
    SECRET_KEY = os.environ.get("SECRET_KEY") or (secrets.token_urlsafe(32) if not RUNNING_IN_DOCKER else None)
    if RUNNING_IN_DOCKER and not SECRET_KEY:
        raise RuntimeError("SECRET_KEY wajib diisi melalui environment variable.")

    _database_url = os.environ.get("DATABASE_URL", "")
    if not RUNNING_IN_DOCKER and (not _database_url or "@db:" in _database_url):
        _database_url = f"sqlite:///{(BASE_DIR / 'instance' / 'database_personil.db').as_posix()}"
    if RUNNING_IN_DOCKER and not _database_url:
        raise RuntimeError("DATABASE_URL wajib diisi melalui environment variable.")
    SQLALCHEMY_DATABASE_URI = _database_url
    SQLALCHEMY_TRACK_MODIFICATIONS = False
    SQLALCHEMY_ENGINE_OPTIONS = {
        "pool_pre_ping": True,
        "pool_recycle": int(os.environ.get("SQLALCHEMY_POOL_RECYCLE", "1800")),
    }

    MAX_CONTENT_LENGTH = int(os.environ.get("MAX_CONTENT_LENGTH", 5 * 1024 * 1024))
    _upload_folder = os.environ.get("UPLOAD_FOLDER", str(BASE_DIR / "private_uploads"))
    if not RUNNING_IN_DOCKER and _upload_folder.startswith("/app/"):
        _upload_folder = str(BASE_DIR / "private_uploads")
    UPLOAD_FOLDER = _upload_folder
    LEGACY_PUBLIC_UPLOAD_FOLDER = str(BASE_DIR / "static" / "uploads")
    DEFAULT_PHOTO = "img/default-personil.svg"
    DEFAULT_PHOTO_PDF = "img/default-personil.png"
    ALLOWED_EXTENSIONS = {"jpg", "jpeg", "png", "webp"}
    ALLOWED_UPLOAD_MIME_TYPES = {
        "image/jpeg",
        "image/png",
        "image/webp",
        "application/pdf",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "application/msword",
    }

    SESSION_COOKIE_SECURE = _bool_env("SESSION_COOKIE_SECURE", RUNNING_IN_DOCKER)
    SESSION_COOKIE_HTTPONLY = True
    SESSION_COOKIE_SAMESITE = os.environ.get("SESSION_COOKIE_SAMESITE", "Lax")
    REMEMBER_COOKIE_SECURE = SESSION_COOKIE_SECURE
    REMEMBER_COOKIE_HTTPONLY = True
    PREFERRED_URL_SCHEME = os.environ.get("PREFERRED_URL_SCHEME", "https" if RUNNING_IN_DOCKER else "http")

    WTF_CSRF_TIME_LIMIT = int(os.environ.get("WTF_CSRF_TIME_LIMIT", "3600"))
    _ratelimit_storage = os.environ.get("RATELIMIT_STORAGE_URI", "memory://")
    if not RUNNING_IN_DOCKER and "redis://redis" in _ratelimit_storage:
        _ratelimit_storage = "memory://"
    RATELIMIT_STORAGE_URI = _ratelimit_storage
    RATELIMIT_DEFAULT = os.environ.get("RATELIMIT_DEFAULT", "200 per hour")
    LOG_LEVEL = os.environ.get("LOG_LEVEL", "INFO")
    _log_file = os.environ.get("LOG_FILE", str(BASE_DIR / "logs" / "app.log"))
    if not RUNNING_IN_DOCKER and _log_file.startswith("/app/"):
        _log_file = str(BASE_DIR / "logs" / "app.log")
    LOG_FILE = _log_file

    PERSONIL_PER_PAGE = int(os.environ.get("PERSONIL_PER_PAGE", 10))
    PUBLIC_PERSONIL_PAGES = _bool_env("PUBLIC_PERSONIL_PAGES", False)
    DETAIL_PDF_REQUIRES_LOGIN = True
    USER_CAN_EXPORT_OWN_PDF = _bool_env("USER_CAN_EXPORT_OWN_PDF", False)

    DEFAULT_SUPER_ADMIN_USERNAME = os.environ.get("DEFAULT_SUPER_ADMIN_USERNAME", "")
    DEFAULT_SUPER_ADMIN_PASSWORD = os.environ.get("DEFAULT_SUPER_ADMIN_PASSWORD", "")
    DEFAULT_ADMIN_USERNAME = DEFAULT_SUPER_ADMIN_USERNAME
    DEFAULT_ADMIN_PASSWORD = DEFAULT_SUPER_ADMIN_PASSWORD
    ENABLE_BOOTSTRAP_SUPER_ADMIN = _bool_env("ENABLE_BOOTSTRAP_SUPER_ADMIN", False)

    DETAIL_PDF_HEADER_LINE_1 = os.environ.get("DETAIL_PDF_HEADER_LINE_1", "MARKAS KOMANDO ARMADA III")
    DETAIL_PDF_HEADER_LINE_2 = os.environ.get("DETAIL_PDF_HEADER_LINE_2", "DINAS ADMINISTRASI PERSONEL")
    DETAIL_PDF_TITLE = os.environ.get("DETAIL_PDF_TITLE", "KUTIPAN RIWAYAT HIDUP")

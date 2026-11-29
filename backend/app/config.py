import os

from dotenv import load_dotenv

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PROJECT_ROOT = os.path.dirname(BASE_DIR)
# Support both the repository-root .env and backend/.env.
load_dotenv(os.path.join(PROJECT_ROOT, ".env"))
load_dotenv(os.path.join(BASE_DIR, ".env"))

SECRET_KEY = os.environ.get("GOST_CHECKER_SECRET_KEY", "dev-secret-key-change-me-in-production-please")
ALGORITHM = "HS256"
ACCESS_TOKEN_EXPIRE_MINUTES = 60 * 24 * 7  # 7 days

DATABASE_URL = os.environ.get("GOST_CHECKER_DATABASE_URL", f"sqlite:///{os.path.join(BASE_DIR, 'app.db')}")
# NOTE: on some sandboxed/FUSE-mounted filesystems, SQLite's file locking is not
# supported and raises "disk I/O error". If that happens, set
# GOST_CHECKER_DATABASE_URL to a path on a normal local filesystem, e.g.:
#   export GOST_CHECKER_DATABASE_URL="sqlite:////tmp/gost_checker_app.db"
# This is purely an environment quirk of certain sandboxes; on a normal
# Windows/Linux/Mac filesystem the default path above (backend/app.db) works fine.

STORAGE_DIR = os.path.join(BASE_DIR, "storage")
os.makedirs(STORAGE_DIR, exist_ok=True)

# Google Drive integration. Set these in the environment (or .env loaded by
# the host) to enable the "Google Диск" page.
GOOGLE_CLIENT_ID = os.environ.get("GOOGLE_CLIENT_ID", "")
GOOGLE_CLIENT_SECRET = os.environ.get("GOOGLE_CLIENT_SECRET", "")
GOOGLE_REDIRECT_URI = os.environ.get(
    "GOOGLE_REDIRECT_URI", "http://localhost:8000/api/google/oauth/callback"
)
GOOGLE_FRONTEND_REDIRECT = os.environ.get(
    "GOOGLE_FRONTEND_REDIRECT", "http://localhost:5173/google"
)
GOOGLE_DRIVE_SCOPE = "https://www.googleapis.com/auth/drive"
GOOGLE_SHEETS_SCOPE = "https://www.googleapis.com/auth/spreadsheets"

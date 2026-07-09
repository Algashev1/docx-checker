import os

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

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

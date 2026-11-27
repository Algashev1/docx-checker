from sqlalchemy import create_engine, text
from sqlalchemy.orm import sessionmaker, declarative_base

from .config import DATABASE_URL

connect_args = {"check_same_thread": False} if DATABASE_URL.startswith("sqlite") else {}
engine = create_engine(DATABASE_URL, connect_args=connect_args)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)

Base = declarative_base()


def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()


def run_light_migrations():
    """
    Base.metadata.create_all() only creates missing tables, it never alters
    existing ones -- so a column added to a model after the app has already
    been run once needs a manual ADD COLUMN here, since this project has no
    Alembic (or similar) migration tool set up.
    """
    with engine.connect() as conn:
        existing = {row[1] for row in conn.execute(text("PRAGMA table_info(documents)"))}
        if "pdf_path" not in existing:
            conn.execute(text("ALTER TABLE documents ADD COLUMN pdf_path VARCHAR"))
            conn.commit()

        issue_columns = {row[1] for row in conn.execute(text("PRAGMA table_info(issues)"))}
        if "ignored" not in issue_columns:
            conn.execute(text(
                "ALTER TABLE issues ADD COLUMN ignored BOOLEAN NOT NULL DEFAULT 0"
            ))
            conn.commit()
        if "ignored_at" not in issue_columns:
            conn.execute(text("ALTER TABLE issues ADD COLUMN ignored_at DATETIME"))
            conn.commit()

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

from . import models
from .database import engine, Base, SessionLocal, run_light_migrations
from .seed import seed_data
from .routers import auth, documents, rulesets, checks, admin, google

Base.metadata.create_all(bind=engine)
run_light_migrations()

with SessionLocal() as db:
    seed_data(db)

app = FastAPI(title="ГОСТ Р 7.32-2017 — проверка оформления отчётов")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:5173"],
    allow_origin_regex=".*",
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(auth.router)
app.include_router(documents.router)
app.include_router(rulesets.router)
app.include_router(checks.router)
app.include_router(google.router)
app.include_router(admin.router)


@app.get("/api/health")
def health():
    return {"status": "ok"}

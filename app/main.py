from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from app.database import init_db
from app.routes import upload, incidents, reports
import logging

logging.basicConfig(level=logging.INFO)

app = FastAPI(
    title="Incident Management API",
    version="1.0.0"
)

# ─────────────────────────────────────────────
# CORS CONFIG
# ─────────────────────────────────────────────
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],   # tighten this in production
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ─────────────────────────────────────────────
# ROUTERS
# ─────────────────────────────────────────────
app.include_router(upload.router, prefix="/api", tags=["Upload"])
app.include_router(incidents.router, prefix="/api", tags=["Incidents"])
app.include_router(reports.router, prefix="/api", tags=["Reports"])


# ─────────────────────────────────────────────
# STARTUP EVENT
# ─────────────────────────────────────────────
@app.on_event("startup")
async def startup():
    await init_db()


# ─────────────────────────────────────────────
# ROOT HEALTH CHECK
# ─────────────────────────────────────────────
@app.get("/", tags=["Health"])
def root():
    return {"status": "running"}
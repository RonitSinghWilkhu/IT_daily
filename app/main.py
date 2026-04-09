from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from app.database import init_db
from app.routes import upload, incidents, reports
import logging

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)

app = FastAPI(
    title="Incident Management Automation Portal",
    description="Backend API for handling incident reports with metadata-driven report generation",
    version="2.0.0"
)

# CORS middleware for React frontend
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # In production, specify your frontend URL
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Include routers
app.include_router(upload.router, prefix="/api", tags=["Upload"])
app.include_router(incidents.router, prefix="/api", tags=["Incidents"])
app.include_router(reports.router, prefix="/api", tags=["Reports"])


@app.on_event("startup")
async def startup_event():
    """Initialize database on startup"""
    await init_db()
    logging.info("✅ Database initialized successfully")
    logging.info("✅ Report metadata loaded")


@app.get("/")
async def root():
    return {
        "message": "Incident Management Portal API",
        "version": "2.0.0",
        "status": "running",
        "features": [
            "Excel/CSV file upload",
            "Metadata-driven report generation",
            "IT Daily Report",
            "Ageing Report"
        ]
    }


@app.get("/health")
async def health_check():
    return {"status": "healthy"}
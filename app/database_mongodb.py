from motor.motor_asyncio import AsyncIOMotorClient
from pymongo import ASCENDING
import os
from datetime import datetime
import logging

logger = logging.getLogger(__name__)

MONGODB_URL = os.getenv("MONGODB_URL", "mongodb://localhost:27017")
DATABASE_NAME = "incident_management"

client = AsyncIOMotorClient(MONGODB_URL)
database = client[DATABASE_NAME]

# Collections
incidents_collection = database.get_collection("incidents")
upload_history_collection = database.get_collection("upload_history")
edit_logs_collection = database.get_collection("edit_logs")


async def init_db():
    """Initialize database indexes"""
    try:
        # Create indexes for better query performance
        await incidents_collection.create_index([("incident_id", ASCENDING)], unique=True)
        await incidents_collection.create_index([("created_at", ASCENDING)])
        await incidents_collection.create_index([("upload_batch", ASCENDING)])
        await upload_history_collection.create_index([("uploaded_at", ASCENDING)])
        
        logger.info("Database indexes created successfully")
    except Exception as e:
        logger.error(f"Error initializing database: {str(e)}")
        raise


async def log_upload(filename: str, total_records: int, status: str, error: str = None):
    """Log file upload history"""
    upload_log = {
        "filename": filename,
        "total_records": total_records,
        "status": status,
        "error": error,
        "uploaded_at": datetime.utcnow()
    }
    await upload_history_collection.insert_one(upload_log)
    logger.info(f"Upload logged: {filename} - {status} - {total_records} records")


async def log_edit(incident_id: str, field: str, old_value, new_value):
    """Log individual field edits for audit trail"""
    edit_log = {
        "incident_id": incident_id,
        "field": field,
        "old_value": old_value,
        "new_value": new_value,
        "edited_at": datetime.utcnow()
    }
    await edit_logs_collection.insert_one(edit_log)
    logger.info(f"Edit logged: {incident_id} - {field} changed")


async def get_latest_upload_batch():
    """Get the most recent upload batch ID"""
    latest = await incidents_collection.find_one(
        sort=[("created_at", -1)]
    )
    return latest.get("upload_batch") if latest else None
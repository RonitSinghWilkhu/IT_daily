import logging
from datetime import datetime
from typing import List, Dict

logger = logging.getLogger(__name__)

incidents_storage: List[Dict] = []
upload_history_storage: List[Dict] = []
edit_logs_storage: List[Dict] = []


async def init_db():
    global incidents_storage, upload_history_storage, edit_logs_storage
    incidents_storage.clear()
    upload_history_storage.clear()
    edit_logs_storage.clear()
    logger.info("✅ In-memory DB initialized")


async def log_upload(filename: str, total_records: int, status: str, error: str = None):
    upload_history_storage.append({
        "filename": filename,
        "total_records": total_records,
        "status": status,
        "error": error,
        "uploaded_at": datetime.utcnow()
    })


async def log_edit(incident_id: str, field: str, old_value, new_value):
    edit_logs_storage.append({
        "incident_id": incident_id,
        "field": field,
        "old_value": old_value,
        "new_value": new_value,
        "edited_at": datetime.utcnow()
    })


async def get_latest_upload_batch():
    if incidents_storage:
        return incidents_storage[-1].get("upload_batch")
    return None
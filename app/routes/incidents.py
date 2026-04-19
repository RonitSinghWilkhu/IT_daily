from fastapi import APIRouter, HTTPException, Query
from app.database import incidents_storage
from app.models import IncidentResponse, EditRequest
from typing import List, Optional
from datetime import datetime
import logging

router = APIRouter()
logger = logging.getLogger(__name__)


def incident_helper(incident) -> dict:
    return {
        "_id": str(incident.get("_id", "")),
        "incident_id": incident["incident_id"],
        "data": incident["data"],
        "missing_fields": incident.get("missing_fields", []),
        "upload_batch": incident.get("upload_batch"),
        "has_missing_data": incident.get("has_missing_data", False),
        "created_at": incident.get("created_at"),
        "updated_at": incident.get("updated_at")
    }


@router.get("/incidents")
async def get_all_incidents(skip: int = 0, limit: int = 1000):
    incidents = incidents_storage[skip:skip+limit]
    return [incident_helper(inc) for inc in incidents]


@router.get("/incidents/stats")
async def get_incident_stats():
    return {"total_incidents": len(incidents_storage)}


@router.delete("/incidents/{incident_id}")
async def delete_incident(incident_id: str):
    for idx, inc in enumerate(incidents_storage):
        if inc.get('incident_id') == incident_id:
            del incidents_storage[idx]
            return {"status": "success", "message": "Deleted"}
    raise HTTPException(status_code=404, detail="Not found")
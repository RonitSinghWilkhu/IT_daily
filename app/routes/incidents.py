from fastapi import APIRouter, HTTPException
from app.database import incidents_storage

router = APIRouter()


@router.get("/incidents")
def get_incidents():
    return incidents_storage


@router.get("/incidents/stats")
def stats():
    return {"total": len(incidents_storage)}


@router.delete("/incidents/{incident_id}")
def delete_incident(incident_id: str):
    for i, inc in enumerate(incidents_storage):
        if inc["incident_id"] == incident_id:
            del incidents_storage[i]
            return {"status": "deleted"}
    raise HTTPException(404, "Not found")
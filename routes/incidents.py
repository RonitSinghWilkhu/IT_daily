from fastapi import APIRouter, HTTPException, Query
from app.database import incidents_collection, log_edit
from app.models import IncidentResponse, EditRequest
from typing import List, Optional
from datetime import datetime
import logging

router = APIRouter()
logger = logging.getLogger(__name__)


def incident_helper(incident) -> dict:
    """Convert MongoDB document to dict"""
    return {
        "_id": str(incident["_id"]),
        "incident_id": incident["incident_id"],
        "data": incident["data"],
        "missing_fields": incident.get("missing_fields", []),
        "upload_batch": incident.get("upload_batch"),
        "has_missing_data": incident.get("has_missing_data", False),
        "created_at": incident.get("created_at"),
        "updated_at": incident.get("updated_at")
    }


@router.get("/incidents", response_model=List[IncidentResponse])
async def get_all_incidents(
    skip: int = Query(0, ge=0),
    limit: int = Query(1000, ge=1, le=10000),
    search: Optional[str] = None,
    status: Optional[str] = None,
    team: Optional[str] = None,
    priority: Optional[str] = None
):
    """
    Get all incidents with optional filtering
    Supports search, status, team, and priority filters
    """
    try:
        query = {}
        
        # Build filter query
        if search:
            query["$or"] = [
                {"incident_id": {"$regex": search, "$options": "i"}},
                {"data.Title": {"$regex": search, "$options": "i"}},
                {"data.Description": {"$regex": search, "$options": "i"}}
            ]
        
        if status:
            query["data.Status"] = status
        
        if team:
            query["data.Team"] = team
        
        if priority:
            query["data.Priority"] = priority
        
        logger.info(f"🔍 Fetching incidents with query: {query}")
        
        incidents = await incidents_collection.find(query).skip(skip).limit(limit).to_list(length=limit)
        
        logger.info(f"✅ Found {len(incidents)} incidents")
        
        return [incident_helper(inc) for inc in incidents]
    
    except Exception as e:
        logger.error(f"❌ Error fetching incidents: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))


@router.get("/incidents/stats")
async def get_incident_stats():
    """Get summary statistics of incidents"""
    try:
        total = await incidents_collection.count_documents({})
        
        # Count by status
        pipeline = [
            {"$group": {"_id": "$data.Status", "count": {"$sum": 1}}}
        ]
        status_counts = await incidents_collection.aggregate(pipeline).to_list(length=None)
        
        # Count missing data
        with_missing = await incidents_collection.count_documents({"has_missing_data": True})
        
        return {
            "total_incidents": total,
            "with_missing_data": with_missing,
            "by_status": {item["_id"]: item["count"] for item in status_counts if item["_id"]}
        }
    
    except Exception as e:
        logger.error(f"❌ Error fetching stats: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))


@router.get("/incidents/{incident_id}", response_model=IncidentResponse)
async def get_incident(incident_id: str):
    """Get single incident by ID"""
    try:
        incident = await incidents_collection.find_one({"incident_id": incident_id})
        
        if not incident:
            raise HTTPException(status_code=404, detail="Incident not found")
        
        return incident_helper(incident)
    
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"❌ Error fetching incident: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))


@router.put("/incidents/{incident_id}/edit")
async def edit_incident_field(edit_request: EditRequest):
    """Edit a specific field in an incident"""
    try:
        incident = await incidents_collection.find_one({"incident_id": edit_request.incident_id})
        
        if not incident:
            raise HTTPException(status_code=404, detail="Incident not found")
        
        # Get old value for audit log
        old_value = incident['data'].get(edit_request.field)
        
        # Update the field
        update_data = {
            f"data.{edit_request.field}": edit_request.new_value,
            "updated_at": datetime.utcnow()
        }
        
        # Remove from missing_fields if it was there
        if edit_request.field in incident.get('missing_fields', []):
            await incidents_collection.update_one(
                {"incident_id": edit_request.incident_id},
                {"$pull": {"missing_fields": edit_request.field}}
            )
        
        await incidents_collection.update_one(
            {"incident_id": edit_request.incident_id},
            {"$set": update_data}
        )
        
        # Log the edit
        await log_edit(
            incident_id=edit_request.incident_id,
            field=edit_request.field,
            old_value=old_value,
            new_value=edit_request.new_value
        )
        
        logger.info(f"✏️ Edited {edit_request.incident_id} - {edit_request.field}")
        
        return {"status": "success", "message": "Field updated successfully"}
    
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"❌ Error editing incident: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))


@router.delete("/incidents/{incident_id}")
async def delete_incident(incident_id: str):
    """Delete an incident"""
    try:
        result = await incidents_collection.delete_one({"incident_id": incident_id})
        
        if result.deleted_count == 0:
            raise HTTPException(status_code=404, detail="Incident not found")
        
        logger.info(f"🗑️ Deleted incident: {incident_id}")
        
        return {"status": "success", "message": "Incident deleted successfully"}
    
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"❌ Error deleting incident: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))


@router.post("/incidents/confirm")
async def confirm_and_save():
    """Confirm all edits and lock data (placeholder for future versioning)"""
    try:
        # Count total incidents
        count = await incidents_collection.count_documents({})
        
        logger.info(f"✅ Confirmed {count} incidents")
        
        return {
            "status": "success",
            "message": f"Confirmed and saved {count} incidents",
            "total_incidents": count
        }
    
    except Exception as e:
        logger.error(f"❌ Error confirming data: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))
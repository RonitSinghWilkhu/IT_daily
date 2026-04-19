import logging
from datetime import datetime
from typing import List, Dict, Optional

logger = logging.getLogger(__name__)

# ============================================
# IN-MEMORY STORAGE (FOR LOCAL TESTING ONLY)
# ============================================
# This will be replaced with MongoDB when deploying with Docker

incidents_storage: List[Dict] = []
upload_history_storage: List[Dict] = []
edit_logs_storage: List[Dict] = []


async def init_db():
    """Initialize in-memory database"""
    global incidents_storage, upload_history_storage, edit_logs_storage
    incidents_storage = []
    upload_history_storage = []
    edit_logs_storage = []
    logger.info("✅ In-memory database initialized (LOCAL TESTING MODE)")


async def log_upload(filename: str, total_records: int, status: str, error: str = None):
    """Log file upload history"""
    upload_log = {
        "filename": filename,
        "total_records": total_records,
        "status": status,
        "error": error,
        "uploaded_at": datetime.utcnow()
    }
    upload_history_storage.append(upload_log)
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
    edit_logs_storage.append(edit_log)
    logger.info(f"Edit logged: {incident_id} - {field} changed")


async def get_latest_upload_batch():
    """Get the most recent upload batch ID"""
    if incidents_storage:
        return incidents_storage[-1].get("upload_batch")
    return None


# ============================================
# MOCK MONGODB COLLECTIONS
# ============================================
# These classes mimic MongoDB behavior using in-memory lists

class IncidentsCollection:
    async def insert_many(self, records: List[Dict]):
        """Insert multiple records"""
        for record in records:
            record["_id"] = str(len(incidents_storage))
            incidents_storage.append(record)
        logger.info(f"✅ Inserted {len(records)} records into memory")
    
    async def delete_many(self, query: Dict):
        """Delete all records"""
        global incidents_storage
        count = len(incidents_storage)
        incidents_storage = []
        logger.info(f"🗑️ Deleted {count} records from memory")
        return type('obj', (object,), {'deleted_count': count})
    
    async def find(self, query: Dict = None):
        """Find records"""
        if query is None or not query:
            return IncidentsCursor(incidents_storage.copy())
        
        filtered = []
        for incident in incidents_storage:
            match = True
            
            # Handle $or queries
            if "$or" in query:
                or_match = False
                for or_condition in query["$or"]:
                    for key, value in or_condition.items():
                        incident_value = str(incident.get(key, ""))
                        if isinstance(value, dict) and "$regex" in value:
                            if value["$regex"].lower() in incident_value.lower():
                                or_match = True
                                break
                        elif str(value).lower() in incident_value.lower():
                            or_match = True
                            break
                    if or_match:
                        break
                match = or_match
            
            # Handle direct field queries
            for key, value in query.items():
                if key == "$or":
                    continue
                
                if "." in key:
                    # Nested field like "data.Status"
                    parts = key.split(".")
                    current = incident
                    for part in parts:
                        if isinstance(current, dict):
                            current = current.get(part)
                        else:
                            current = None
                            break
                    if current != value:
                        match = False
                else:
                    if incident.get(key) != value:
                        match = False
            
            if match:
                filtered.append(incident)
        
        return IncidentsCursor(filtered)
    
    async def find_one(self, query: Dict):
        """Find single record"""
        for incident in incidents_storage:
            if "incident_id" in query and query["incident_id"] == incident.get("incident_id"):
                return incident
            if "_id" in query and query["_id"] == incident.get("_id"):
                return incident
        return None
    
    async def update_one(self, query: Dict, update: Dict):
        """Update single record"""
        for incident in incidents_storage:
            if query.get("incident_id") == incident.get("incident_id"):
                
                # Handle $set
                if "$set" in update:
                    for key, value in update["$set"].items():
                        if "." in key:
                            parts = key.split(".")
                            target = incident
                            for part in parts[:-1]:
                                if part not in target:
                                    target[part] = {}
                                target = target[part]
                            target[parts[-1]] = value
                        else:
                            incident[key] = value
                
                # Handle $pull
                if "$pull" in update:
                    for key, value in update["$pull"].items():
                        if key in incident and isinstance(incident[key], list):
                            if value in incident[key]:
                                incident[key].remove(value)
                
                logger.info(f"✏️ Updated incident: {query.get('incident_id')}")
                return type('obj', (object,), {'modified_count': 1})
        
        return type('obj', (object,), {'modified_count': 0})
    
    async def delete_one(self, query: Dict):
        """Delete single record"""
        global incidents_storage
        for i, incident in enumerate(incidents_storage):
            if query.get("incident_id") == incident.get("incident_id"):
                del incidents_storage[i]
                logger.info(f"🗑️ Deleted incident: {query.get('incident_id')}")
                return type('obj', (object,), {'deleted_count': 1})
        return type('obj', (object,), {'deleted_count': 0})
    
    async def count_documents(self, query: Dict):
        """Count documents"""
        cursor = await self.find(query)
        return len(cursor.items)
    
    async def aggregate(self, pipeline: List[Dict]):
        """Simple aggregation for stats"""
        results = []
        if pipeline and "$group" in pipeline[0]:
            group_by = pipeline[0]["$group"]["_id"]
            counts = {}
            
            for incident in incidents_storage:
                if group_by.startswith("$data."):
                    field = group_by.replace("$data.", "")
                    key = incident.get("data", {}).get(field)
                else:
                    field = group_by.replace("$", "")
                    key = incident.get(field)
                
                if key:
                    counts[key] = counts.get(key, 0) + 1
            
            for key, count in counts.items():
                results.append({"_id": key, "count": count})
        
        return AggregationCursor(results)


class IncidentsCursor:
    def __init__(self, items):
        self.items = items
    
    def skip(self, n: int):
        self.items = self.items[n:]
        return self
    
    def limit(self, n: int):
        self.items = self.items[:n]
        return self
    
    def sort(self, *args):
        return self
    
    async def to_list(self, length: int = None):
        if length:
            return self.items[:length]
        return self.items


class AggregationCursor:
    def __init__(self, items):
        self.items = items
    
    async def to_list(self, length: int = None):
        if length:
            return self.items[:length]
        return self.items


# Create collection instances
incidents_collection = IncidentsCollection()
upload_history_collection = type('obj', (object,), {})()
edit_logs_collection = type('obj', (object,), {})()

logger.info("📦 Using IN-MEMORY storage (for local testing)")
logger.info("🔄 To use MongoDB, switch to database_mongodb.py and use Docker")
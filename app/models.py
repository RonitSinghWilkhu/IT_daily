from pydantic import BaseModel, Field
from typing import Optional, Any, Dict, List
from datetime import datetime


class IncidentBase(BaseModel):
    incident_id: str
    data: Dict[str, Any]  # Flexible structure to store all columns
    missing_fields: Optional[List[str]] = []
    upload_batch: Optional[str] = None
    has_missing_data: Optional[bool] = False


class IncidentCreate(IncidentBase):
    pass


class IncidentUpdate(BaseModel):
    data: Dict[str, Any]


class IncidentResponse(IncidentBase):
    id: str = Field(alias="_id")
    created_at: Optional[datetime] = None
    updated_at: Optional[datetime] = None

    class Config:
        populate_by_name = True


class UploadResponse(BaseModel):
    status: str
    message: str
    total_records: int
    records_with_missing_data: int
    upload_batch_id: str


class EditRequest(BaseModel):
    incident_id: str
    field: str
    new_value: Any


class ReportMetadata(BaseModel):
    """Model for report column configuration"""
    report_column: str
    source_column: Optional[str] = None
    formula: Optional[str] = None


class ReportConfig(BaseModel):
    """Model for entire report configuration"""
    report_name: str
    columns: List[ReportMetadata]
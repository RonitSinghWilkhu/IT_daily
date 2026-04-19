from fastapi import APIRouter, UploadFile, File, HTTPException
from app.database import incidents_storage, log_upload
from app.services.excel_processor import ExcelProcessor
from app.models import UploadResponse
from datetime import datetime
import logging

router = APIRouter()
logger = logging.getLogger(__name__)


@router.post("/upload", response_model=UploadResponse)
async def upload_incidents_file(file: UploadFile = File(...)):
    try:
        content = await file.read()
        processor = ExcelProcessor()
        df = processor.read_excel_file(content, file.filename)
        
        if df.empty:
            raise HTTPException(status_code=400, detail="File is empty")
        
        cleaned_records, records_with_missing = processor.clean_and_validate(df)
        processor.highlight_missing_data(cleaned_records)
        
        # Direct storage access
        incidents_storage.clear()
        incidents_storage.extend(cleaned_records)
        
        await log_upload(file.filename, len(cleaned_records), "success")
        
        return UploadResponse(
            status="success",
            message=f"Successfully uploaded {len(cleaned_records)} records",
            total_records=len(cleaned_records),
            records_with_missing_data=records_with_missing,
            upload_batch_id=cleaned_records[0]['upload_batch'] if cleaned_records else ""
        )
    except Exception as e:
        logger.error(f"Upload error: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))
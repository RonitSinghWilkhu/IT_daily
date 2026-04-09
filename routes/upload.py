from fastapi import APIRouter, UploadFile, File, HTTPException
from app.database import incidents_collection, log_upload
from app.services.excel_processor import ExcelProcessor
from app.models import UploadResponse
import logging

router = APIRouter()
logger = logging.getLogger(__name__)


@router.post("/upload", response_model=UploadResponse)
async def upload_incidents_file(file: UploadFile = File(...)):
    """
    Upload Excel/CSV file with incident data
    Supports: .xlsx, .xls, .csv
    Replaces existing data with new upload
    """
    try:
        logger.info(f"📤 Receiving file upload: {file.filename}")
        
        # Validate file type
        if not file.filename.endswith(('.xlsx', '.xls', '.csv')):
            raise HTTPException(
                status_code=400, 
                detail="Only Excel (.xlsx, .xls) and CSV files are supported"
            )
        
        # Read file content
        content = await file.read()
        logger.info(f"📊 File size: {len(content)} bytes")
        
        # Process Excel file
        processor = ExcelProcessor()
        df = processor.read_excel_file(content, file.filename)
        
        if df.empty:
            raise HTTPException(status_code=400, detail="Uploaded file is empty")
        
        logger.info(f"📋 Detected {len(df)} rows and {len(df.columns)} columns")
        logger.info(f"📋 Columns: {df.columns.tolist()}")
        
        # Clean and validate data
        cleaned_records, records_with_missing = processor.clean_and_validate(df)
        
        # Highlight missing data
        processor.highlight_missing_data(cleaned_records)
        
        # Clear existing data (replace mode)
        delete_result = await incidents_collection.delete_many({})
        logger.info(f"🗑️ Deleted {delete_result.deleted_count} old records")
        
        # Insert new records
        if cleaned_records:
            await incidents_collection.insert_many(cleaned_records)
            logger.info(f"✅ Inserted {len(cleaned_records)} new records")
        
        # Log upload
        await log_upload(
            filename=file.filename,
            total_records=len(cleaned_records),
            status="success"
        )
        
        upload_batch_id = cleaned_records[0]['upload_batch'] if cleaned_records else ""
        
        return UploadResponse(
            status="success",
            message=f"Successfully uploaded {len(cleaned_records)} records",
            total_records=len(cleaned_records),
            records_with_missing_data=records_with_missing,
            upload_batch_id=upload_batch_id
        )
    
    except ValueError as ve:
        logger.error(f"❌ Validation error: {str(ve)}")
        await log_upload(file.filename, 0, "failed", str(ve))
        raise HTTPException(status_code=400, detail=str(ve))
    
    except Exception as e:
        logger.error(f"❌ Upload error: {str(e)}", exc_info=True)
        await log_upload(file.filename, 0, "failed", str(e))
        raise HTTPException(status_code=500, detail=f"Internal server error: {str(e)}")
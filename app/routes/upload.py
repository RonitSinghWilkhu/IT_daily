from fastapi import APIRouter, UploadFile, File, HTTPException
from app.database import incidents_storage, log_upload
from app.services.excel_processor import ExcelProcessor
from app.models import UploadResponse
import logging

router = APIRouter()
logger = logging.getLogger(__name__)

# HPSM memory
hpsm_storage = []


@router.post("/upload", response_model=UploadResponse)
async def upload_files(
    handled_file: UploadFile = File(...),
    hpsm_file: UploadFile = File(...)
):
    try:
        processor = ExcelProcessor()

        # HANDLED
        handled_df = processor.read_excel_file(
            await handled_file.read(),
            handled_file.filename
        )

        cleaned, missing = processor.clean_and_validate(handled_df)

        incidents_storage.clear()
        incidents_storage.extend(cleaned)

        # HPSM
        hpsm_df = processor.read_excel_file(
            await hpsm_file.read(),
            hpsm_file.filename
        )

        hpsm_storage.clear()
        for _, row in hpsm_df.iterrows():
            hpsm_storage.append(row.to_dict())

        await log_upload(handled_file.filename, len(cleaned), "success")

        return UploadResponse(
            status="success",
            message="Upload successful",
            total_records=len(cleaned),
            records_with_missing_data=missing,
            upload_batch_id=cleaned[0]["upload_batch"] if cleaned else ""
        )

    except Exception as e:
        logger.error(str(e))
        raise HTTPException(status_code=500, detail=str(e))
from fastapi import APIRouter, UploadFile, File, HTTPException
from app.database import incidents_storage, log_upload

# 🔹 ADD THIS (temporary in-memory storage for HPSM)
hpsm_storage = []

from app.services.excel_processor import ExcelProcessor
from app.models import UploadResponse
from datetime import datetime
import logging

router = APIRouter()
logger = logging.getLogger(__name__)


@router.post("/upload", response_model=UploadResponse)
async def upload_incidents_file(
    handled_file: UploadFile = File(...),
    hpsm_file: UploadFile = File(...)
):
    try:
        processor = ExcelProcessor()

        # =========================
        # 🔹 HANDLE HANDLED INCIDENTS
        # =========================
        handled_content = await handled_file.read()
        handled_df = processor.read_excel_file(handled_content, handled_file.filename)

        if handled_df.empty:
            raise HTTPException(status_code=400, detail="Handled incidents file is empty")

        cleaned_records, records_with_missing = processor.clean_and_validate(handled_df)
        processor.highlight_missing_data(cleaned_records)

        # Clear and store handled incidents
        incidents_storage.clear()
        incidents_storage.extend(cleaned_records)

        # =========================
        # 🔹 HANDLE HPSM FILE (CSV)
        # =========================
        hpsm_content = await hpsm_file.read()
        hpsm_df = processor.read_excel_file(hpsm_content, hpsm_file.filename)

        if hpsm_df.empty:
            raise HTTPException(status_code=400, detail="HPSM file is empty")

        # Clear and store HPSM separately
        hpsm_storage.clear()

        # Convert HPSM rows to simple dict format
        for _, row in hpsm_df.iterrows():
            hpsm_storage.append(row.to_dict())

        logger.info(f"HPSM records stored: {len(hpsm_storage)}")

        # =========================
        # 🔹 LOGGING
        # =========================
        await log_upload(handled_file.filename, len(cleaned_records), "success")

        return UploadResponse(
            status="success",
            message=f"Uploaded {len(cleaned_records)} handled + {len(hpsm_storage)} HPSM records",
            total_records=len(cleaned_records),
            records_with_missing_data=records_with_missing,
            upload_batch_id=cleaned_records[0]['upload_batch'] if cleaned_records else ""
        )

    except Exception as e:
        logger.error(f"Upload error: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))
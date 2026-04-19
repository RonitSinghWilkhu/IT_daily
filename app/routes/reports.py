from fastapi import APIRouter, HTTPException, Query
from fastapi.responses import StreamingResponse
from app.database import incidents_storage
from app.services.report_generator import ReportGenerator
from datetime import datetime
import logging

router = APIRouter()
logger = logging.getLogger(__name__)


@router.get("/reports/daily")
async def download_daily_report(date: str = Query(...)):
    try:
        selected_date = datetime.strptime(date, "%m/%d/%Y")
        incidents = incidents_storage.copy()
        
        if not incidents:
            raise HTTPException(status_code=404, detail="No data. Upload file first.")
        
        report_bytes = await ReportGenerator.generate_daily_report(incidents, selected_date)
        filename = f"IT_Daily_Report_{selected_date.strftime('%m_%d_%Y')}.xlsx"
        
        return StreamingResponse(
            report_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
    except ValueError:
        raise HTTPException(status_code=400, detail="Invalid date format. Use MM/DD/YYYY")
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@router.get("/reports/ageing")
async def download_ageing_report(date: str = Query(...)):
    try:
        selected_date = datetime.strptime(date, "%m/%d/%Y")
        incidents = incidents_storage.copy()
        
        if not incidents:
            raise HTTPException(status_code=404, detail="No data. Upload file first.")
        
        report_bytes = await ReportGenerator.generate_ageing_report(incidents, selected_date)
        filename = f"Ageing_Report_{selected_date.strftime('%m_%d_%Y')}.xlsx"
        
        return StreamingResponse(
            report_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
    except ValueError:
        raise HTTPException(status_code=400, detail="Invalid date format. Use MM/DD/YYYY")
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
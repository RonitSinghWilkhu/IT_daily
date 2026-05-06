from fastapi import APIRouter, HTTPException, Query
from fastapi.responses import StreamingResponse
from datetime import datetime

from app.database import incidents_storage
from app.services.report_generator import ReportGenerator

router = APIRouter(prefix="/reports", tags=["Reports"])


# ─────────────────────────────────────────────
# IT DAILY REPORT
# ─────────────────────────────────────────────
@router.get("/daily")
async def download_daily_report(
    date: str = Query(..., description="Format: YYYY-MM-DD")
):
    try:
        selected_date = datetime.strptime(date, "%Y-%m-%d")

        if not incidents_storage:
            raise HTTPException(status_code=404, detail="No incident data available")

        output = await ReportGenerator.generate_daily_report(
            incidents_storage,
            selected_date
        )

        return StreamingResponse(
            output,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": f"attachment; filename=it_daily_{date}.xlsx"
            }
        )

    except ValueError:
        raise HTTPException(status_code=400, detail="Invalid date format. Use YYYY-MM-DD")
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


# ─────────────────────────────────────────────
# AGEING REPORT
# ─────────────────────────────────────────────
@router.get("/ageing")
async def download_ageing_report(date: str = Query(...)):
    try:
        selected_date = datetime.strptime(date, "%Y-%m-%d")

        if not incidents_storage:
            raise HTTPException(status_code=404, detail="No incident data available")

        output = await ReportGenerator.generate_ageing_report(
            incidents_storage,
            selected_date
        )

        return StreamingResponse(
            output,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": f"attachment; filename=ageing_report_{date}.xlsx"
            }
        )

    except ValueError:
        raise HTTPException(status_code=400, detail="Invalid date format")

    except HTTPException as e:
        raise e

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
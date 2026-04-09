from fastapi import APIRouter, HTTPException
from fastapi.responses import StreamingResponse
from app.database import incidents_collection
from app.services.report_generator import ReportGenerator
from datetime import datetime
import logging

router = APIRouter()
logger = logging.getLogger(__name__)


@router.get("/reports/daily")
async def download_daily_report():
    """
    Generate and download IT Daily Report using metadata configuration
    """
    try:
        logger.info("📊 Generating IT Daily Report...")
        
        # Fetch all incidents from latest upload
        incidents = await incidents_collection.find({}).to_list(length=None)
        
        if not incidents:
            raise HTTPException(
                status_code=404, 
                detail="No incidents found. Please upload data first."
            )
        
        logger.info(f"📋 Processing {len(incidents)} incidents")
        
        # Generate report using metadata
        report_bytes = await ReportGenerator.generate_daily_report(incidents)
        
        filename = f"IT_Daily_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        
        logger.info(f"✅ IT Daily Report generated: {filename}")
        
        return StreamingResponse(
            report_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
    
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"❌ Error generating daily report: {str(e)}", exc_info=True)
        raise HTTPException(status_code=500, detail=str(e))


@router.get("/reports/ageing")
async def download_ageing_report():
    """
    Generate and download Ageing Report using metadata configuration
    """
    try:
        logger.info("📊 Generating Ageing Report...")
        
        # Fetch all incidents from latest upload
        incidents = await incidents_collection.find({}).to_list(length=None)
        
        if not incidents:
            raise HTTPException(
                status_code=404, 
                detail="No incidents found. Please upload data first."
            )
        
        logger.info(f"📋 Processing {len(incidents)} incidents")
        
        # Generate report using metadata
        report_bytes = await ReportGenerator.generate_ageing_report(incidents)
        
        filename = f"Ageing_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        
        logger.info(f"✅ Ageing Report generated: {filename}")
        
        return StreamingResponse(
            report_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
    
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"❌ Error generating ageing report: {str(e)}", exc_info=True)
        raise HTTPException(status_code=500, detail=str(e))


@router.get("/reports/metadata")
async def get_report_metadata():
    """Get current report metadata configuration"""
    try:
        metadata = ReportGenerator.REPORT_METADATA
        return {
            "status": "success",
            "metadata": metadata
        }
    except Exception as e:
        logger.error(f"❌ Error fetching metadata: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from io import BytesIO
from typing import List, Dict, Any
from datetime import datetime
import json
import os
import logging

logger = logging.getLogger(__name__)


class ReportGenerator:
    
    # Load metadata once when class loads
    METADATA_PATH = os.path.join(os.path.dirname(__file__), '../metadata/report_configs.json')
    
    try:
        with open(METADATA_PATH, 'r') as f:
            REPORT_METADATA = json.load(f)
        logger.info(f"✅ Loaded report metadata from {METADATA_PATH}")
    except Exception as e:
        logger.error(f"❌ Failed to load report metadata: {str(e)}")
        REPORT_METADATA = {}
    
    @staticmethod
    def apply_formula(formula: str, source_value: Any, record: Dict) -> Any:
        """
        Apply special formulas defined in metadata
        
        Available formulas:
        - age_calculation: Calculate days since a date
        - uppercase: Convert to uppercase
        - lowercase: Convert to lowercase
        """
        if not formula:
            return source_value
        
        try:
            if formula == "age_calculation":
                # Calculate days since creation
                if source_value:
                    created_date = datetime.strptime(str(source_value), "%d/%m/%Y")
                    age = (datetime.now() - created_date).days
                    return age
                return None
            
            elif formula == "uppercase":
                return str(source_value).upper() if source_value else None
            
            elif formula == "lowercase":
                return str(source_value).lower() if source_value else None
            
            elif formula == "sla_status":
                # Example: Check if SLA breached (>3 days)
                if source_value:
                    created_date = datetime.strptime(str(source_value), "%d/%m/%Y")
                    age = (datetime.now() - created_date).days
                    return "Breached" if age > 3 else "Within SLA"
                return None
            
            else:
                logger.warning(f"⚠️ Unknown formula: {formula}")
                return source_value
                
        except Exception as e:
            logger.error(f"❌ Error applying formula {formula}: {str(e)}")
            return source_value
    
    @staticmethod
    def map_data_to_report(incidents: List[Dict], report_type: str) -> pd.DataFrame:
        """
        Map Handled Incidents data to report format using metadata
        
        Args:
            incidents: List of incident records from database
            report_type: "it_daily_report" or "ageing_report"
        
        Returns:
            DataFrame with columns mapped according to metadata
        """
        if report_type not in ReportGenerator.REPORT_METADATA:
            raise ValueError(f"Unknown report type: {report_type}")
        
        config = ReportGenerator.REPORT_METADATA[report_type]
        mapped_records = []
        
        logger.info(f"🔄 Mapping {len(incidents)} incidents to {config['report_name']}")
        
        for incident in incidents:
            source_data = incident['data']  # Original Handled Incidents columns
            mapped_row = {}
            
            # Process each column defined in metadata
            for col_config in config['columns']:
                report_col = col_config['report_column']
                source_col = col_config['source_column']
                formula = col_config['formula']
                
                # Case 1: No source column (create empty)
                if source_col is None:
                    mapped_row[report_col] = None
                    logger.debug(f"  {report_col}: Empty (no source)")
                
                # Case 2: Source column exists in uploaded data
                elif source_col in source_data:
                    value = source_data[source_col]
                    
                    # Apply formula if specified
                    if formula:
                        value = ReportGenerator.apply_formula(formula, value, source_data)
                        logger.debug(f"  {report_col}: Applied formula '{formula}'")
                    
                    mapped_row[report_col] = value
                
                # Case 3: Source column doesn't exist in uploaded file
                else:
                    mapped_row[report_col] = None
                    logger.warning(f"  ⚠️ {report_col}: Source column '{source_col}' not found")
            
            mapped_records.append(mapped_row)
        
        # Create DataFrame with exact column order from metadata
        column_order = [col['report_column'] for col in config['columns']]
        df = pd.DataFrame(mapped_records, columns=column_order)
        
        logger.info(f"✅ Mapped to {len(df)} rows × {len(df.columns)} columns")
        
        return df
    
    @staticmethod
    def create_styled_workbook(df: pd.DataFrame, title: str, 
                               missing_data: List[Dict] = None) -> BytesIO:
        """
        Create a styled Excel workbook with formatting
        
        Features:
        - Blue header row with white text
        - Yellow highlighting for missing data
        - Auto-adjusted column widths
        - Cell borders
        """
        wb = Workbook()
        ws = wb.active
        ws.title = title[:31]  # Excel sheet name limit
        
        # Define styles
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=12)
        missing_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Write headers
        for c_idx, column_name in enumerate(df.columns, 1):
            cell = ws.cell(row=1, column=c_idx, value=column_name)
            cell.fill = header_fill
            cell.font = header_font
            cell.border = border
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Write data
        for r_idx, row_data in enumerate(df.values, 2):
            for c_idx, value in enumerate(row_data, 1):
                cell = ws.cell(row=r_idx, column=c_idx, value=value)
                cell.border = border
                cell.alignment = Alignment(horizontal='left', vertical='center')
                
                # Highlight missing data (yellow)
                if missing_data and (r_idx - 2) < len(missing_data):
                    col_name = df.columns[c_idx - 1]
                    original_missing = missing_data[r_idx - 2].get('missing_fields', [])
                    
                    # Check if this value is None or was originally missing
                    if value is None or pd.isna(value):
                        cell.fill = missing_fill
        
        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if cell.value and len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Freeze header row
        ws.freeze_panes = 'A2'
        
        # Save to BytesIO
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        
        logger.info(f"✅ Created styled workbook: {title}")
        
        return output

    @staticmethod
    async def generate_daily_report(incidents: List[Dict]) -> BytesIO:
        """
        Generate IT Daily Report using metadata configuration
        """
        if not incidents:
            raise ValueError("No incidents to generate report")
        
        # Map data using metadata
        df = ReportGenerator.map_data_to_report(incidents, "it_daily_report")
        
        # Track missing fields from original data
        missing_info = [{'missing_fields': inc.get('missing_fields', [])} for inc in incidents]
        
        return ReportGenerator.create_styled_workbook(
            df, 
            "IT Daily Report",
            missing_data=missing_info
        )

    @staticmethod
    async def generate_ageing_report(incidents: List[Dict]) -> BytesIO:
        """
        Generate Ageing Report using metadata configuration
        Sorted by Age (Days) in descending order
        """
        if not incidents:
            raise ValueError("No incidents to generate report")
        
        # Map data using metadata
        df = ReportGenerator.map_data_to_report(incidents, "ageing_report")
        
        # Sort by Age (Days) if column exists
        if 'Age (Days)' in df.columns:
            df = df.sort_values('Age (Days)', ascending=False, na_position='last')
            logger.info("📊 Sorted by Age (Days) - oldest first")
        
        missing_info = [{'missing_fields': inc.get('missing_fields', [])} for inc in incidents]
        
        return ReportGenerator.create_styled_workbook(
            df,
            "Ageing Report",
            missing_data=missing_info
        )
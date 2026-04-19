import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from io import BytesIO
from typing import List, Dict, Any, Optional
from datetime import datetime, timedelta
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
    def normalize_column_name(column_name: str) -> str:
        """Normalize column name to lowercase for matching"""
        return column_name.strip().lower()
    
    @staticmethod
    def find_source_column(source_data: Dict, source_col_from_metadata: str) -> Any:
        """Find column value using case-insensitive matching"""
        if source_col_from_metadata is None:
            return None
        
        normalized_target = ReportGenerator.normalize_column_name(source_col_from_metadata)
        
        for key, value in source_data.items():
            if ReportGenerator.normalize_column_name(key) == normalized_target:
                return value
        
        return None
    
    @staticmethod
    def parse_datetime_to_date(datetime_str: str) -> Optional[datetime]:
        """Parse datetime string to datetime object"""
        if not datetime_str:
            return None
        
        try:
            for fmt in [
                "%m/%d/%y %H:%M", "%d/%m/%y %H:%M",
                "%m/%d/%Y %H:%M", "%d/%m/%Y %H:%M"
            ]:
                try:
                    return datetime.strptime(str(datetime_str).strip(), fmt)
                except:
                    continue
            return None
        except:
            return None
    
    @staticmethod
    def apply_formula(formula: str, source_value: Any, record: Dict, selected_date: datetime = None) -> Any:
        """Apply special formulas defined in metadata"""
        if not formula:
            return source_value
        
        try:
            if formula == "age_calculation":
                if source_value:
                    try:
                        created_date = ReportGenerator.parse_datetime_to_date(str(source_value))
                        if created_date:
                            age = (datetime.now() - created_date).days
                            return age
                    except:
                        pass
                return None
            
            elif formula == "extract_yes_no":
                if pd.notna(source_value) and source_value not in [None, '', 'nan']:
                    value_lower = str(source_value).lower()
                    if 'yes' in value_lower:
                        return "Yes"
                    elif 'no' in value_lower:
                        return "No"
                return None
            
            elif formula == "cr_impact":
                if pd.notna(source_value) and source_value not in [None, '', 'nan', 'NA', 'na']:
                    return "Y"
                return "N"
            
            elif formula == "cr_number_logic":
                # For Closed sheet CR#
                if pd.notna(source_value) and source_value not in [None, '', 'nan']:
                    val_str = str(source_value).strip()
                    if val_str.upper() in ['NA', 'N/A', '']:
                        return "N"
                    return val_str
                return "N"
            
            elif formula == "cr_open_logic":
                # For Open sheet CR
                if pd.notna(source_value) and source_value not in [None, '', 'nan']:
                    val_str = str(source_value).strip()
                    if val_str.upper() in ['NA', 'N/A', '']:
                        return "NA"
                    return val_str
                return "NA"
            
            elif formula == "rca_required":
                if pd.notna(source_value) and source_value not in [None, '', 'nan']:
                    val_str = str(source_value).strip()
                    if val_str.upper() in ['NA', 'N/A', '']:
                        return "N"
                    return "Y"
                return "N"
            
            elif formula == "alarm_yes_no":
                # Handle NA in Alarm received column
                if pd.notna(source_value) and source_value not in [None, '']:
                    val_str = str(source_value).strip()
                    val_upper = val_str.upper()
                    
                    if val_upper in ['NA', 'N/A']:
                        return "NA"
                    elif 'YES' in val_upper:
                        return "Yes"
                    elif 'NO' in val_upper:
                        return "No"
                    return val_str
                return "NA"
            
            elif formula == "alarm_time_logic":
                # Get alarm status to check
                alarm_status = ReportGenerator.find_source_column(record, "alert (yes/ no/ na) initial status")
                
                # If alarm status is No or NA, return NA
                if pd.notna(alarm_status):
                    alarm_str = str(alarm_status).strip().upper()
                    if alarm_str in ['NA', 'N/A', 'NO']:
                        return "NA"
                
                # Check the actual time value
                if pd.notna(source_value) and source_value not in [None, '']:
                    val_str = str(source_value).strip()
                    if val_str.upper() in ['NA', 'N/A']:
                        return "NA"
                    return val_str
                
                return "NA"
            
            elif formula == "ack_time_logic":
                if pd.notna(source_value) and source_value not in [None, '']:
                    val_str = str(source_value).strip()
                    if val_str.upper() in ['NA', 'N/A']:
                        return "NA"
                    return val_str
                return "NA"
            
            elif formula == "open_status":
                return "Open"
            
            elif formula == "no_eta":
                return "No ETA Provided Yet"
            
            elif formula == "na_value":
                return "NA"
            
            elif formula == "age_bucket":
                if source_value:
                    try:
                        created_date = ReportGenerator.parse_datetime_to_date(str(source_value))
                        if created_date:
                            age = (datetime.now() - created_date).days
                            if age <= 3:
                                return "0-3 days"
                            elif age <= 7:
                                return "4-7 days"
                            elif age <= 15:
                                return "8-15 days"
                            else:
                                return "15+ days"
                    except:
                        pass
                return None
            
            elif formula == "remarks_with_date":
                if selected_date and source_value:
                    date_str = selected_date.strftime("%m/%d/%Y")
                    return f"{date_str} - {source_value}"
                elif selected_date:
                    return selected_date.strftime("%m/%d/%Y")
                return None
            
            elif formula == "sheet_bucket_logic":
                # Sheet Bucket logic based on Service Affected and Apps/Infra/Network
                service_affected = ReportGenerator.find_source_column(record, "services affected")
                apps_infra_network = source_value  # This is Apps/Infra/Network value
                
                # Check if "no impact"
                is_no_impact = False
                if pd.notna(service_affected):
                    service_str = str(service_affected).lower()
                    if "no impact" in service_str:
                        is_no_impact = True
                
                # Apply logic based on impact status
                if pd.notna(apps_infra_network):
                    ain_lower = str(apps_infra_network).lower()
                    
                    if is_no_impact:
                        # No Impact cases
                        if "app" in ain_lower:
                            return "Open App Non Impact Incident"
                        elif "infra" in ain_lower:
                            return "Open Infra Non Impact Incident"
                        # Network with no impact → blank
                    else:
                        # Has Impact cases
                        if "app" in ain_lower:
                            return "Open App"
                        elif "infra" in ain_lower:
                            return "Open Infra"
                        elif "network" in ain_lower:
                            return "Open Network"
                
                return None
            
            elif formula == "calculate_duration":
                # DURATION CALCULATION
                start_val = source_value
                end_val = ReportGenerator.find_source_column(record, "outage end time  (hh:mm)")
                
                logger.info(f"Duration calc - Start raw: '{start_val}' (type: {type(start_val).__name__})")
                logger.info(f"Duration calc - End raw: '{end_val}' (type: {type(end_val).__name__})")
                
                # Check if values exist
                if pd.isna(start_val) or pd.isna(end_val):
                    logger.warning(f"Duration: One or both times are NaN")
                    return None
                
                if start_val in [None, '', 'nan', 'NaN'] or end_val in [None, '', 'nan', 'NaN']:
                    logger.warning(f"Duration: One or both times are None/empty")
                    return None
                
                try:
                    start_str = str(start_val).strip()
                    end_str = str(end_val).strip()
                    
                    logger.info(f"Duration calc - Start cleaned: '{start_str}'")
                    logger.info(f"Duration calc - End cleaned: '{end_str}'")
                    
                    # Parse as datetime
                    start_dt = ReportGenerator.parse_datetime_to_date(start_str)
                    end_dt = ReportGenerator.parse_datetime_to_date(end_str)
                    
                    if not start_dt or not end_dt:
                        logger.error(f"Duration: Could not parse - Start: {start_str}, End: {end_str}")
                        return None
                    
                    logger.info(f"Duration calc - Start parsed: {start_dt}")
                    logger.info(f"Duration calc - End parsed: {end_dt}")
                    
                    # Calculate duration
                    duration = end_dt - start_dt
                    
                    if duration.total_seconds() < 0:
                        logger.warning(f"Duration: Negative, adding 1 day")
                        duration = end_dt + timedelta(days=1) - start_dt
                    
                    total_seconds = int(duration.total_seconds())
                    hours = total_seconds // 3600
                    minutes = (total_seconds % 3600) // 60
                    
                    result = f"{hours:02d}:{minutes:02d}"
                    logger.info(f"✅ Duration calculated: {result}")
                    return result
                    
                except Exception as e:
                    logger.error(f"❌ Duration exception: {str(e)}", exc_info=True)
                    return None
            
            else:
                logger.warning(f"⚠️ Unknown formula: {formula}")
                return source_value
                
        except Exception as e:
            logger.error(f"❌ Error in formula {formula}: {str(e)}", exc_info=True)
            return source_value
    
    @staticmethod
    def filter_incidents_by_date(incidents: List[Dict], selected_date: datetime, 
                                 filter_type: str, date_field: str) -> List[Dict]:
        """Filter incidents based on date and filter type"""
        filtered = []
        
        for incident in incidents:
            source_data = incident['data']
            date_value = ReportGenerator.find_source_column(source_data, date_field)
            
            if not date_value:
                continue
            
            incident_date = ReportGenerator.parse_datetime_to_date(str(date_value))
            
            if not incident_date:
                continue
            
            if filter_type == "closed":
                end_of_day = selected_date.replace(hour=23, minute=59, second=59)
                start_of_day = selected_date.replace(hour=0, minute=0, second=0)
                
                if start_of_day <= incident_date <= end_of_day:
                    filtered.append(incident)
            
            elif filter_type == "open":
                incident_date_only = incident_date.date()
                selected_date_only = selected_date.date()
                
                if incident_date_only == selected_date_only:
                    filtered.append(incident)
            
            elif filter_type == "open_as_of_date":
                if incident_date.date() <= selected_date.date():
                    end_time = ReportGenerator.find_source_column(source_data, "hpsm end time  (mm/dd/yy hh:mm)")
                    
                    if not end_time or end_time == '' or pd.isna(end_time):
                        filtered.append(incident)
            
            elif filter_type == "ageing":
                cutoff_date = selected_date - timedelta(days=3)
                
                if incident_date.date() <= cutoff_date.date():
                    end_time = ReportGenerator.find_source_column(source_data, "hpsm end time  (mm/dd/yy hh:mm)")
                    
                    if not end_time or end_time == '' or pd.isna(end_time):
                        filtered.append(incident)
        
        logger.info(f"📊 Filtered {len(filtered)} incidents for {filter_type} on {selected_date.date()}")
        return filtered
    
    @staticmethod
    def map_data_to_report(incidents: List[Dict], report_type: str, selected_date: datetime = None) -> pd.DataFrame:
        """Map Handled Incidents data to report format using metadata"""
        if report_type not in ReportGenerator.REPORT_METADATA:
            raise ValueError(f"Unknown report type: {report_type}")
        
        config = ReportGenerator.REPORT_METADATA[report_type]
        mapped_records = []
        
        logger.info(f"🔄 Mapping {len(incidents)} incidents to {config['report_name']}")
        
        for incident in incidents:
            source_data = incident['data']
            mapped_row = {}
            
            for col_config in config['columns']:
                report_col = col_config['report_column']
                source_col = col_config['source_column']
                formula = col_config['formula']
                
                if source_col is None:
                    if formula:
                        mapped_row[report_col] = ReportGenerator.apply_formula(formula, None, source_data, selected_date)
                    else:
                        mapped_row[report_col] = None
                else:
                    value = ReportGenerator.find_source_column(source_data, source_col)
                    
                    if formula:
                        value = ReportGenerator.apply_formula(formula, value, source_data, selected_date)
                    
                    mapped_row[report_col] = value
            
            mapped_records.append(mapped_row)
        
        column_order = [col['report_column'] for col in config['columns']]
        df = pd.DataFrame(mapped_records, columns=column_order)
        
        logger.info(f"✅ Mapped to {len(df)} rows × {len(df.columns)} columns")
        
        return df
    
    @staticmethod
    def create_styled_workbook(df: pd.DataFrame, sheet_name: str) -> Workbook:
        """Create a styled Excel sheet with Ericsson Hilda font"""
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name[:31]
        
        # Define styles with Ericsson Hilda font, size 9
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(name="Ericsson Hilda", bold=True, color="FFFFFF", size=9)
        data_font = Font(name="Ericsson Hilda", size=9)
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
                cell.font = data_font
                cell.border = border
                cell.alignment = Alignment(horizontal='left', vertical='center')
                
                # Highlight missing data (yellow) - but not for "NA" values
                if value is None or (pd.isna(value) and str(value) != 'NA') or value == '':
                    if str(value).upper() != 'NA':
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
        
        ws.freeze_panes = 'A2'
        
        logger.info(f"✅ Created styled sheet: {sheet_name}")
        
        return wb
    
    @staticmethod
    async def generate_daily_report(incidents: List[Dict], selected_date: datetime) -> BytesIO:
        """Generate IT Daily Report with 3 sheets"""
        if not incidents:
            raise ValueError("No incidents to generate report")
        
        target_date = selected_date - timedelta(days=1)
        
        logger.info(f"📊 Generating IT Daily Report for {target_date.date()}")
        
        closed_config = ReportGenerator.REPORT_METADATA["it_daily_closed"]
        closed_incidents = ReportGenerator.filter_incidents_by_date(
            incidents, 
            target_date, 
            closed_config['filter_type'],
            closed_config['date_field']
        )
        
        open_config = ReportGenerator.REPORT_METADATA["it_daily_open"]
        open_incidents = ReportGenerator.filter_incidents_by_date(
            incidents,
            target_date,
            open_config['filter_type'],
            open_config['date_field']
        )
        
        df_closed = ReportGenerator.map_data_to_report(closed_incidents, "it_daily_closed", target_date)
        wb = ReportGenerator.create_styled_workbook(df_closed, "IT Daily Closed")
        
        df_open = ReportGenerator.map_data_to_report(open_incidents, "it_daily_open", target_date)
        ws_open = wb.create_sheet("IT Daily Open Raw")
        
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(name="Ericsson Hilda", bold=True, color="FFFFFF", size=9)
        data_font = Font(name="Ericsson Hilda", size=9)
        missing_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        for c_idx, column_name in enumerate(df_open.columns, 1):
            cell = ws_open.cell(row=1, column=c_idx, value=column_name)
            cell.fill = header_fill
            cell.font = header_font
            cell.border = border
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        for r_idx, row_data in enumerate(df_open.values, 2):
            for c_idx, value in enumerate(row_data, 1):
                cell = ws_open.cell(row=r_idx, column=c_idx, value=value)
                cell.font = data_font
                cell.border = border
                cell.alignment = Alignment(horizontal='left', vertical='center')
                
                # Highlight missing data but not "NA" values
                if value is None or (pd.isna(value) and str(value) != 'NA') or value == '':
                    if str(value).upper() != 'NA':
                        cell.fill = missing_fill
        
        for column in ws_open.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if cell.value and len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws_open.column_dimensions[column_letter].width = adjusted_width
        
        ws_open.freeze_panes = 'A2'
        
        ws_pivot = wb.create_sheet("Pivot Table")
        pivot_cell = ws_pivot.cell(row=1, column=1, value="Pivot table will be added here")
        pivot_cell.font = data_font
        
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        
        logger.info(f"✅ IT Daily Report generated with {len(closed_incidents)} closed and {len(open_incidents)} open incidents")
        
        return output

    @staticmethod
    async def generate_ageing_report(incidents: List[Dict], selected_date: datetime) -> BytesIO:
        """Generate Ageing Report with 2 sheets"""
        if not incidents:
            raise ValueError("No incidents to generate report")
        
        logger.info(f"📊 Generating Ageing Report for incidents >= 3 days old as of {selected_date.date()}")
        
        ageing_config = ReportGenerator.REPORT_METADATA["ageing_report"]
        ageing_incidents = ReportGenerator.filter_incidents_by_date(
            incidents,
            selected_date,
            ageing_config['filter_type'],
            ageing_config['date_field']
        )
        
        df_ageing = ReportGenerator.map_data_to_report(ageing_incidents, "ageing_report", selected_date)
        
        if 'Ageing of TT (days)' in df_ageing.columns:
            df_ageing = df_ageing.sort_values('Ageing of TT (days)', ascending=False, na_position='last')
        
        wb = ReportGenerator.create_styled_workbook(df_ageing, "Ageing Open Ops Incidents")
        
        ws_summary = wb.create_sheet("Summary")
        summary_cell = ws_summary.cell(row=1, column=1, value="Summary will be added here")
        summary_cell.font = Font(name="Ericsson Hilda", size=9)
        
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        
        logger.info(f"✅ Ageing Report generated with {len(ageing_incidents)} ageing incidents")
        
        return output
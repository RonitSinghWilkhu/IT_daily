import pandas as pd
from io import BytesIO
from datetime import datetime
from typing import List, Dict, Optional, Tuple
import logging

logger = logging.getLogger(__name__)


class ExcelProcessor:
    
    @staticmethod
    def read_excel_file(file_content: bytes, filename: str) -> pd.DataFrame:
        """
        Read Excel/CSV file and return DataFrame
        Supports .xlsx, .xls, .csv formats
        """
        try:
            if filename.endswith('.csv'):
                df = pd.read_csv(BytesIO(file_content))
            elif filename.endswith('.xls'):
                df = pd.read_excel(BytesIO(file_content), engine='xlrd')
            else:  # .xlsx
                df = pd.read_excel(BytesIO(file_content), engine='openpyxl')
            
            logger.info(f"✅ Successfully read file: {filename}")
            logger.info(f"📊 Shape: {df.shape} (rows, columns)")
            
            return df
        except Exception as e:
            logger.error(f"❌ Error reading file: {str(e)}")
            raise ValueError(f"Could not read file: {str(e)}")

    @staticmethod
    def parse_date(date_value, date_format: str = "%d/%m/%Y") -> Optional[str]:
        """Parse date to standard format (DD/MM/YYYY)"""
        if pd.isna(date_value) or date_value == '' or date_value is None:
            return None
        
        try:
            # If already datetime object
            if isinstance(date_value, datetime):
                return date_value.strftime(date_format)
            
            # If pandas Timestamp
            if isinstance(date_value, pd.Timestamp):
                return date_value.strftime(date_format)
            
            # If string, try to parse
            if isinstance(date_value, str):
                # Try common formats
                for fmt in ["%d/%m/%Y", "%m/%d/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d"]:
                    try:
                        parsed = datetime.strptime(date_value.strip(), fmt)
                        return parsed.strftime(date_format)
                    except:
                        continue
            
            # If number (Excel serial date)
            if isinstance(date_value, (int, float)):
                base_date = datetime(1899, 12, 30)
                delta = pd.Timedelta(days=date_value)
                result = base_date + delta
                return result.strftime(date_format)
            
            return str(date_value)  # Fallback
        except Exception as e:
            logger.warning(f"⚠️ Could not parse date: {date_value} - {str(e)}")
            return str(date_value) if date_value else None

    @staticmethod
    def clean_and_validate(df: pd.DataFrame) -> Tuple[List[Dict], int]:
        """
        Clean data and track missing fields
        Returns: (cleaned_records, count_of_records_with_missing_data)
        """
        cleaned_records = []
        records_with_missing = 0
        upload_batch_id = datetime.utcnow().strftime("%Y%m%d%H%M%S")
        
        # Get all column names from the dataframe
        columns = df.columns.tolist()
        logger.info(f"📋 Processing columns: {columns}")
        
        for idx, row in df.iterrows():
            record_data = {}
            missing_fields = []
            
            # Process each column
            for col in columns:
                value = row[col]
                
                # Check for missing data
                if pd.isna(value) or value == '' or value is None:
                    missing_fields.append(col)
                    record_data[col] = None
                else:
                    # Special handling for date columns
                    if 'date' in col.lower():
                        record_data[col] = ExcelProcessor.parse_date(value)
                    else:
                        # Convert to native Python types
                        if isinstance(value, (pd.Timestamp, datetime)):
                            record_data[col] = value.strftime("%d/%m/%Y")
                        elif isinstance(value, (int, float)):
                            record_data[col] = float(value) if pd.notna(value) else None
                        else:
                            record_data[col] = str(value).strip()
            
            # Track if record has missing data
            if missing_fields:
                records_with_missing += 1
            
            # Find incident ID column (flexible naming)
            incident_id_col = next(
                (col for col in columns if 'incident' in col.lower() and 'id' in col.lower()), 
                columns[0]
            )
            incident_id = str(record_data.get(incident_id_col, f"INC_{idx}"))
            
            cleaned_records.append({
                "incident_id": incident_id,
                "data": record_data,
                "missing_fields": missing_fields,
                "upload_batch": upload_batch_id,
                "created_at": datetime.utcnow(),
                "updated_at": datetime.utcnow()
            })
        
        logger.info(f"✅ Cleaned {len(cleaned_records)} records")
        logger.info(f"⚠️ {records_with_missing} records have missing data")
        
        return cleaned_records, records_with_missing

    @staticmethod
    def highlight_missing_data(records: List[Dict]) -> None:
        """Add highlight flag for frontend to show missing data in yellow"""
        for record in records:
            if record.get('missing_fields'):
                record['has_missing_data'] = True
            else:
                record['has_missing_data'] = False
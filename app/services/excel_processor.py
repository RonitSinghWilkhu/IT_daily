import pandas as pd
from io import BytesIO
from datetime import datetime
from typing import List, Dict, Optional, Tuple
import logging

logger = logging.getLogger(__name__)


class ExcelProcessor:
    
    @staticmethod
    def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
        """
        Normalize column names to lowercase for case-insensitive matching
        """
        column_mapping = {col: col.strip().lower() for col in df.columns}
        df = df.rename(columns=column_mapping)
        logger.info(f" Normalized columns: {df.columns.tolist()}")
        return df
    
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
            
            # Normalize column names to lowercase
            df = ExcelProcessor.normalize_columns(df)
            
            logger.info(f" Successfully read file: {filename}")
            logger.info(f" Shape: {df.shape} (rows, columns)")
            
            return df
        except Exception as e:
            logger.error(f" Error reading file: {str(e)}")
            raise ValueError(f"Could not read file: {str(e)}")

    @staticmethod
    def parse_datetime(datetime_value) -> Optional[str]:
        """Parse datetime to format (MM/DD/YY HH:MM)"""
        if pd.isna(datetime_value) or datetime_value == '' or datetime_value is None:
            return None
        
        try:
            # If already datetime object
            if isinstance(datetime_value, datetime):
                return datetime_value.strftime("%m/%d/%y %H:%M")
            
            # If pandas Timestamp
            if isinstance(datetime_value, pd.Timestamp):
                return datetime_value.strftime("%m/%d/%y %H:%M")
            
            # If string, try to parse
            if isinstance(datetime_value, str):
                # Try common formats
                for fmt in [
                    "%m/%d/%y %H:%M", "%d/%m/%y %H:%M", 
                    "%m/%d/%Y %H:%M", "%d/%m/%Y %H:%M",
                    "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M",
                    "%m/%d/%y %H:%M:%S", "%d/%m/%y %H:%M:%S"
                ]:
                    try:
                        parsed = datetime.strptime(datetime_value.strip(), fmt)
                        return parsed.strftime("%m/%d/%y %H:%M")
                    except:
                        continue
            
            # If number (Excel serial date)
            if isinstance(datetime_value, (int, float)):
                base_date = datetime(1899, 12, 30)
                delta = pd.Timedelta(days=datetime_value)
                result = base_date + delta
                return result.strftime("%m/%d/%y %H:%M")
            
            return str(datetime_value)  # Fallback
        except Exception as e:
            logger.warning(f"⚠️ Could not parse datetime: {datetime_value} - {str(e)}")
            return str(datetime_value) if datetime_value else None

    @staticmethod
    def clean_and_validate(df: pd.DataFrame) -> Tuple[List[Dict], int]:
        """
        Clean data and track missing fields
        Returns: (cleaned_records, count_of_records_with_missing_data)
        """
        cleaned_records = []
        records_with_missing = 0
        upload_batch_id = datetime.utcnow().strftime("%Y%m%d%H%M%S")
        
        # Get all column names from the dataframe (already normalized to lowercase)
        columns = df.columns.tolist()
        logger.info(f" Processing columns: {columns}")
        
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
                    # Special handling for datetime columns (MM/DD/YY hh:mm)
                    if 'hh:mm' in col:
                        record_data[col] = ExcelProcessor.parse_datetime(value)
                    else:
                        # Convert to native Python types
                        if isinstance(value, (pd.Timestamp, datetime)):
                            record_data[col] = ExcelProcessor.parse_datetime(value)
                        elif isinstance(value, (int, float)):
                            record_data[col] = float(value) if pd.notna(value) else None
                        else:
                            record_data[col] = str(value).strip()
            
            # Track if record has missing data
            if missing_fields:
                records_with_missing += 1
            
            # Find incident ID column (flexible naming)
            incident_id_col = next(
                (col for col in columns if 'incident' in col and 'number' in col), 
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
        
        logger.info(f" Cleaned {len(cleaned_records)} records")
        logger.info(f" {records_with_missing} records have missing data")
        
        return cleaned_records, records_with_missing

    @staticmethod
    def highlight_missing_data(records: List[Dict]) -> None:
        """Add highlight flag for frontend to show missing data in yellow"""
        for record in records:
            if record.get('missing_fields'):
                record['has_missing_data'] = True
            else:
                record['has_missing_data'] = False
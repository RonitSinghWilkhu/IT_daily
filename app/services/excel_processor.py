import pandas as pd
from io import BytesIO
from datetime import datetime
from typing import List, Dict, Optional, Tuple
import logging

logger = logging.getLogger(__name__)


class ExcelProcessor:
    
    @staticmethod
    def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
        column_mapping = {
            col: str(col).strip().lower().replace("\n", "").replace("\r", "")
            for col in df.columns
        }
        df = df.rename(columns=column_mapping)
        logger.info(f"Normalized columns: {df.columns.tolist()}")
        return df
    
    @staticmethod
    def read_excel_file(file_content: bytes, filename: str) -> pd.DataFrame:
        try:
            # ================= CSV =================
            if filename.endswith('.csv'):
                try:
                    df = pd.read_csv(
                        BytesIO(file_content),
                        encoding='utf-8',
                        engine='python',
                        sep=None,                # auto detect delimiter
                        on_bad_lines='skip'      # skip broken rows
                    )
                except Exception as e:
                    logger.warning(f"UTF-8 failed, retrying latin1: {e}")
                    df = pd.read_csv(
                        BytesIO(file_content),
                        encoding='latin1',
                        engine='python',
                        sep=None,
                        on_bad_lines='skip'
                    )

                # 🔥 clean column names hard
                df.columns = [
                    str(col).strip().lower().replace("\n", "").replace("\r", "")
                    for col in df.columns
                ]

                print("🔥 HPSM COLUMNS AFTER CLEAN:", df.columns.tolist())
                print(df.head(3))

            # ================= XLS =================
            elif filename.endswith('.xls'):
                df = pd.read_excel(BytesIO(file_content), engine='xlrd')

            # ================= XLSX =================
            elif filename.endswith('.xlsx'):
                df = pd.read_excel(BytesIO(file_content), engine='openpyxl')

            else:
                raise ValueError("Unsupported file format")

            # Normalize columns
            df = ExcelProcessor.normalize_columns(df)

            # Standardize incident column
            df = ExcelProcessor.standardize_incident_column(df)
            
            logger.info(f"Successfully read file: {filename}")
            logger.info(f"Shape: {df.shape}")

            return df

        except Exception as e:
            logger.error(f"Error reading file: {str(e)}")
            raise ValueError(f"Could not read file: {str(e)}")

    # ================= INCIDENT COLUMN FIX =================
    @staticmethod
    def standardize_incident_column(df: pd.DataFrame) -> pd.DataFrame:
        columns = df.columns

        if 'incident number' in columns:
            df.rename(columns={'incident number': 'incident_number'}, inplace=True)

        elif 'incidentno' in columns:
            df.rename(columns={'incidentno': 'incident_number'}, inplace=True)

        return df

    # ================= DATETIME =================
    @staticmethod
    def parse_datetime(datetime_value) -> Optional[str]:
        if pd.isna(datetime_value) or datetime_value == '' or datetime_value is None:
            return None
        
        try:
            if isinstance(datetime_value, (datetime, pd.Timestamp)):
                return datetime_value.strftime("%m/%d/%y %H:%M")
            
            if isinstance(datetime_value, str):
                for fmt in [
                    "%m/%d/%y %H:%M", "%d/%m/%y %H:%M",
                    "%m/%d/%Y %H:%M", "%d/%m/%Y %H:%M",
                    "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"
                ]:
                    try:
                        return datetime.strptime(datetime_value.strip(), fmt).strftime("%m/%d/%y %H:%M")
                    except:
                        continue
            
            if isinstance(datetime_value, (int, float)):
                base_date = datetime(1899, 12, 30)
                return (base_date + pd.Timedelta(days=datetime_value)).strftime("%m/%d/%y %H:%M")
            
            return str(datetime_value)

        except Exception as e:
            logger.warning(f"Could not parse datetime: {datetime_value}")
            return str(datetime_value) if datetime_value else None

    # ================= CLEAN =================
    @staticmethod
    def clean_and_validate(df: pd.DataFrame) -> Tuple[List[Dict], int]:
        cleaned_records = []
        records_with_missing = 0
        upload_batch_id = datetime.utcnow().strftime("%Y%m%d%H%M%S")
        
        columns = df.columns.tolist()
        
        for idx, row in df.iterrows():
            record_data = {}
            missing_fields = []
            
            for col in columns:
                value = row[col]
                
                if pd.isna(value) or value == '' or value is None:
                    missing_fields.append(col)
                    record_data[col] = None
                else:
                    if 'hh:mm' in col:
                        record_data[col] = ExcelProcessor.parse_datetime(value)
                    elif isinstance(value, (pd.Timestamp, datetime)):
                        record_data[col] = ExcelProcessor.parse_datetime(value)
                    elif isinstance(value, (int, float)):
                        record_data[col] = float(value)
                    else:
                        record_data[col] = str(value).strip()
            
            if missing_fields:
                records_with_missing += 1
            
            incident_id = str(
                record_data.get("incident_number") or
                f"INC_{idx}"
            )
            
            cleaned_records.append({
                "incident_id": incident_id,
                "data": record_data,
                "missing_fields": missing_fields,
                "upload_batch": upload_batch_id,
                "created_at": datetime.utcnow(),
                "updated_at": datetime.utcnow()
            })
        
        return cleaned_records, records_with_missing

    # ================= UI =================
    @staticmethod
    def highlight_missing_data(records: List[Dict]) -> None:
        for record in records:
            record['has_missing_data'] = bool(record.get('missing_fields'))
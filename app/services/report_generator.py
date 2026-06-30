import pandas as pd
import matplotlib.pyplot as plt
from openpyxl.drawing.image import Image as XLImage
import tempfile
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from io import BytesIO
from typing import List, Dict, Any, Optional
from datetime import datetime, timedelta
import json
import os
import logging
import re
from app.routes.upload import hpsm_storage

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# MODULE-LEVEL HELPER — must live outside the class so it is available during
# class-body execution (where APPLICATION_OWNER_MAP is built).
#
# Normalizes an application-owner map key so that ALL of these resolve to the
# same canonical string:
#   "IT - Datawarehouse"  →  "it-datawarehouse"
#   "IT-Datawarehouse"    →  "it-datawarehouse"
#   "eShop_L1"            →  "eshop l1"
#   "IT-CVAD"             →  "it-cvad"
#
# Rules applied in order:
#   1. strip + lowercase
#   2. en-dash / em-dash  →  hyphen
#   3. underscore         →  space         (eShop_L1 → "eshop l1")
#   4. optional spaces around hyphens → bare hyphen   ("it - x" → "it-x")
#   5. collapse consecutive spaces
# ─────────────────────────────────────────────────────────────────────────────
def _normalize_owner_key(value: str) -> str:
    key = str(value).strip().lower()
    key = key.replace("\u2013", "-").replace("\u2014", "-")  # en-dash / em-dash
    key = key.replace("_", " ")                              # underscore → space
    key = re.sub(r"\s*-\s*", "-", key)                      # spaces around hyphens
    key = re.sub(r"\s{2,}", " ", key)                        # collapse extra spaces
    return key

def extract_latest_remark(update_action: str) -> str:
    if not update_action:
        return "NA"

    text = str(update_action)

    # Split by datetime patterns
    parts = re.split(r"\d{2}/\d{2}/\d{2,4} \d{2}:\d{2}:\d{2}", text)

    # Take last meaningful part
    for part in reversed(parts):
        cleaned = part.strip()

        if not cleaned:
            continue

        # Remove usernames like (cbdi27p5):
        cleaned = re.sub(r"\(.*?\):", "", cleaned)

        # Remove system noise
        if "status changed" in cleaned.lower():
            continue

        return cleaned.strip()

    return "NA"

def create_dark_chart(pivot_df):
    # Remove Grand Total row for plotting
    df = pivot_df.drop("Grand Total", errors="ignore")
    df = df.drop(columns="Grand Total", errors="ignore")

    fig, ax = plt.subplots(figsize=(10, 6))

    # Dark theme
    fig.patch.set_facecolor("#2b2b2b")
    ax.set_facecolor("#2b2b2b")

    # Plot stacked horizontal bar
    df.plot(
        kind="barh",
        stacked=True,
        ax=ax,
        color=["#4A90E2", "#F5A623", "#7ED321", "#F8E71C"]
    )

    # Style text
    ax.set_title("Incident Category", color="white", fontsize=14)
    ax.set_xlabel("Count", color="white")
    ax.set_ylabel("")

    ax.tick_params(axis='x', colors='white')
    ax.tick_params(axis='y', colors='white')

    # Remove spines
    for spine in ax.spines.values():
        spine.set_visible(False)

    ax.legend(facecolor="#2b2b2b", edgecolor="none", labelcolor="white")

    plt.tight_layout()

    # Save temp image
    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
    plt.savefig(temp_file.name, dpi=150, facecolor=fig.get_facecolor())
    plt.close()

    return temp_file.name

def create_ageing_summary(df_ageing: pd.DataFrame) -> pd.DataFrame:
    if df_ageing.empty:
        return pd.DataFrame()

    summary = pd.pivot_table(
        df_ageing,
        index="Incident Bucket",
        columns="Sheet bucket",
        values="TT",
        aggfunc="count",
        fill_value=0
    )

    # Ensure column order (VERY IMPORTANT)
    column_order = [
        "Open App",
        "Open App Non Impact Incident",
        "Open Infra",
        "Open Infra Non Impact Incident"
    ]

    summary = summary.reindex(columns=column_order, fill_value=0)

    # Add Grand Total column
    summary["Grand Total"] = summary.sum(axis=1)

    # Add Grand Total row
    total_row = summary.sum()
    total_row.name = "Grand Total"

    summary = pd.concat([summary, total_row.to_frame().T])

    return summary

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

    # Build the owner map with normalized keys so lookups always succeed.
    # Uses the module-level _normalize_owner_key — available here because it
    # is defined before the class body runs.
    APPLICATION_OWNER_MAP: Dict[str, str] = {
        _normalize_owner_key(k): v
        for k, v in REPORT_METADATA.get("application_owner_mapping", {}).items()
    }

    # Keep a static-method alias so internal call sites can use self/cls syntax
    # if ever needed, without duplicating the logic.
    _normalize_owner_key = staticmethod(_normalize_owner_key)

    # ─────────────────────────────────────────────────────────────────────────
    # BUSINESS CR DETECTION
    # Matches any of:
    #   • "business cr"  (with optional spaces between the words)
    #   • A CR-number reference such as CR-IT-8164, CR-1234, CR IT 8164, etc.
    # ─────────────────────────────────────────────────────────────────────────
    _BUSINESS_CR_PATTERN = re.compile(
        r"business\s*cr"          # "Business CR", "BusinessCR", etc.
        r"|"
        r"\bcr-[a-z0-9]"          # CR-IT-8164, CR-1234, etc. (dash required)
        r"|"
        r"\bcr\s+\d",             # CR 8164, CR 1234 (space + digit, no false "CR referenced")
        re.IGNORECASE
    )

    @staticmethod
    def generate_ageing_from_df(df_open: pd.DataFrame) -> pd.DataFrame:
        if df_open.empty:
            return pd.DataFrame()

        df = df_open.copy()

        # ─────────────────────────────────────────────
        # CONDITION 1 — AGE ≥ 3 days
        # (exclude 0-5 bucket if using bucket logic)
        # ─────────────────────────────────────────────
        df = df[df["Age Bucket"] != "0-5"]

        # ─────────────────────────────────────────────
        # CONDITION 2 — EXCLUDE DEV / PDI
        # Based on IT Daily Incident Bucket
        # ─────────────────────────────────────────────
        df = df[
            ~df["Incident Bucket"].str.lower().str.contains("dev|pdi", na=False)
        ]

        return df

    @classmethod
    def is_business_cr_text(cls, text: Any) -> bool:
        """Return True if *text* contains a Business CR reference."""
        if not text or str(text).strip().lower() in ("", "none", "nan", "n/a", "na"):
            return False
        return bool(cls._BUSINESS_CR_PATTERN.search(str(text)))

    @staticmethod
    def normalize_column_name(column_name: str) -> str:
        """Normalize column name to lowercase for matching"""
        return column_name.strip().lower().replace("_", " ").replace("\n", " ")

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
    def is_incident_open(record: Dict, hpsm_lookup: Dict) -> bool:
        """
        Decide if incident is OPEN based on HPSM presence
        """
        incident_number = record.get("incident_number")
        if not incident_number:
            return False

        incident_number = str(incident_number).strip().upper().replace(" ", "")
        return incident_number in hpsm_lookup

    @staticmethod
    def parse_datetime_to_date(datetime_str: str) -> Optional[datetime]:
        """Parse datetime string to datetime object"""
        if not datetime_str:
            return None

        try:
            for fmt in [
                "%m/%d/%y %H:%M:%S",
                "%d/%m/%y %H:%M:%S",
                "%m/%d/%Y %H:%M:%S",
                "%d/%m/%Y %H:%M:%S",
                "%m/%d/%y %H:%M",
                "%d/%m/%y %H:%M",
                "%m/%d/%Y %H:%M",
                "%d/%m/%Y %H:%M",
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
                open_time = ReportGenerator.find_source_column(
                    record, "hpsm open time  (mm/dd/yy hh:mm)"
                )
                open_dt = ReportGenerator.parse_datetime_to_date(open_time)

                if open_dt and selected_date:
                    return (selected_date.date() - open_dt.date()).days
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

            elif formula == "application_owner_mapping":
                # ─────────────────────────────────────────────────────────────
                # Use the shared _normalize_owner_key so the lookup key is
                # always produced by the same rules as the pre-built map keys.
                # ─────────────────────────────────────────────────────────────
                if source_value:
                    normalized_key = ReportGenerator._normalize_owner_key(str(source_value))
                    result = ReportGenerator.APPLICATION_OWNER_MAP.get(normalized_key, "NA")
                    if result == "NA":
                        logger.warning(
                            f"⚠️ No owner mapping for resolver group: "
                            f"'{source_value}' → normalized: '{normalized_key}'"
                        )
                    return result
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
                return "No ETR Provided Yet"

            elif formula == "na_value":
                return "NA"

            elif formula == "age_bucket":
                if source_value:
                    try:
                        created_date = ReportGenerator.parse_datetime_to_date(str(source_value))
                        if created_date:
                            ref_date = selected_date if selected_date else datetime.now()
                            age = (ref_date - created_date).days
                            if age <= 5:
                                return "0-5"
                            elif age <= 30:
                                return "6-30"
                            elif age <= 100:
                                return "30-100"
                            else:
                                return "100+ Days"
                    except:
                        pass
                return None

            elif formula == "sd_logic":
                if source_value and str(source_value).strip():
                    return str(source_value).strip()
                return "NA"

            elif formula == "remarks_with_date":
                update_action = ReportGenerator.find_source_column(record, "update action")

                remark = extract_latest_remark(update_action)

                date_str = selected_date.strftime("%d/%m/%Y") if selected_date else ""

                return f"{date_str}: {remark}" if remark != "NA" else "NA"

            elif formula == "resolved_value":
                return "Resolved"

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

            elif formula == "ageing_incident_bucket":
                # ─────────────────────────────────────────────────────────────────
                # Incident Bucket for Ageing Report:
                #   • Resolution mentions "business cr" OR a CR-number ref  → "Business CR"
                #   • Otherwise return the category value as-is
                # ─────────────────────────────────────────────────────────────────
                resolution = ReportGenerator.find_source_column(record, "resolution")

                if ReportGenerator.is_business_cr_text(resolution):
                    return "Business CR"

                if source_value and str(source_value).strip():
                    return str(source_value).strip()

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
                # ─────────────────────────────────────────────────────────────────
                # AGEING REPORT FILTER — all 3 conditions must pass to include:
                #
                # CONDITION 1 — AGE:
                #   Incident must have opened >= 3 days before target_date
                #
                # CONDITION 2 — OPEN as of target_date:
                #   a) hpsm end time is blank, OR
                #   b) hpsm end time > send_date
                #
                # CONDITION 3 — BUCKET:
                #   category contains "it ops" or "network ops"  → include
                #   OR resolution contains "business cr" / CR-number ref → include
                #   anything else (Dev, PDI, etc)                → exclude
                # ─────────────────────────────────────────────────────────────────

                incident_id = incident.get('incident_id', 'unknown')

                send_date   = selected_date
                target_date = send_date - timedelta(days=2)
                target_date = target_date.replace(hour=23, minute=59, second=59)

                # ── CONDITION 1: Age check ────────────────────────────────────────
                if incident_date.date() > target_date.date():
                    logger.info(
                        f"❌ EXCLUDE (too new) | ID={incident_id} | "
                        f"opened={incident_date.date()} | target_date={target_date.date()}"
                    )
                    continue

                # ── CONDITION 2: Open check ───────────────────────────────────────
                end_time = ReportGenerator.find_source_column(source_data, "hpsm end time  (mm/dd/yy hh:mm)")
                BLANK_VALUES = {'', 'none', 'nan', 'n/a', 'na', 'nat'}
                end_time_str = str(end_time).strip().lower() if end_time is not None else ''

                if end_time is None or end_time_str in BLANK_VALUES:
                    is_open = True
                    logger.info(f"✅ OPEN (blank end_time) | ID={incident_id}")
                else:
                    end_dt = ReportGenerator.parse_datetime_to_date(str(end_time))
                    if end_dt and end_dt > send_date:
                        is_open = True
                        logger.info(
                            f"✅ OPEN (end={end_time} > send={send_date.date()}) | ID={incident_id}"
                        )
                    else:
                        is_open = False
                        logger.info(
                            f"❌ EXCLUDE (closed by send date) | ID={incident_id} | "
                            f"end_time='{end_time}' | send_date={send_date.date()}"
                        )

                if not is_open:
                    continue

                # ── CONDITION 3: Bucket check ─────────────────────────────────────
                category = ReportGenerator.find_source_column(source_data, "category")
                category_str = str(category).strip().lower() if category else ""

                # Look for Business CR reference in resolution
                resolution_value = ReportGenerator.find_source_column(source_data, "resolution")
                if not resolution_value or str(resolution_value).strip().lower() in ('none', 'nan', ''):
                    for key in source_data.keys():
                        if 'resolution' in str(key).strip().lower():
                            val = source_data[key]
                            if val and str(val).strip().lower() not in ('none', 'nan', ''):
                                resolution_value = val
                                break

                # ✅ Use shared helper — catches "business cr" AND "CR-IT-xxxx" etc.
                is_business_cr = ReportGenerator.is_business_cr_text(resolution_value)
                is_allowed_category = any(
                    kw in category_str for kw in ["it ops", "network ops"]
                )

                if is_business_cr:
                    filtered.append(incident)
                    logger.info(
                        f"✅ INCLUDE (Business CR) | ID={incident_id} | "
                        f"category='{category}' | resolution='{str(resolution_value)[:60]}'"
                    )
                elif is_allowed_category:
                    filtered.append(incident)
                    logger.info(f"✅ INCLUDE (Category) | ID={incident_id} | category='{category}'")
                else:
                    logger.info(
                        f"❌ EXCLUDE (bucket not matched) | ID={incident_id} | "
                        f"category='{category}' | resolution='{str(resolution_value)[:60]}'"
                    )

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

                if report_col == "Incident Bucket":
                    mapped_row[report_col] = source_data.get("category")
                    continue

                if report_col == "Workaround":
                    # Scan ALL keys for any workaround variant — handles any casing/spacing
                    value = None
                    for _k, _v in source_data.items():
                        if "workaround" in str(_k).lower():
                            if _v is not None and str(_v).strip() not in ("", "nan", "None"):
                                value = _v
                                break

                    if value is None:
                        mapped_row[report_col] = "NA"
                    else:
                        if formula:
                            value = ReportGenerator.apply_formula(formula, value, source_data, selected_date)
                        mapped_row[report_col] = str(value).strip() if value is not None else "NA"
                    continue

                if source_col is None:
                    if formula:
                        mapped_row[report_col] = ReportGenerator.apply_formula(formula, None, source_data, selected_date)
                    else:
                        mapped_row[report_col] = None
                else:
                    value = ReportGenerator.find_source_column(source_data, source_col)

                    if formula:
                        value = ReportGenerator.apply_formula(formula, value, source_data, selected_date)

                    if report_col.lower() in ["no of sd/interactions", "no of sd interactions"]:
                        if value:
                            sd_list = re.findall(r"SD\d+", str(value).upper())
                            value = len(sd_list) if sd_list else "NA"
                            sd_list = [x for x in sd_list if x.strip()]
                            value = len(sd_list)
                        else:
                            value = "NA"
                        
                    mapped_row[report_col] = value

                print("COLUMN NAME:", report_col)

            mapped_records.append(mapped_row)

        column_order = [col['report_column'] for col in config['columns']]
        df = pd.DataFrame(mapped_records, columns=column_order)

        logger.info(f"✅ Mapped to {len(df)} rows × {len(df.columns)} columns")

        return df

    @staticmethod
    def create_pivot_dataframe(df_open: pd.DataFrame) -> pd.DataFrame:
        if df_open.empty:
            return pd.DataFrame()
        
        pivot = pd.pivot_table(
            df_open,
            index="Incident Bucket",
            columns="Age Bucket",
            aggfunc="size",
            fill_value=0
        )
        column_order = ["0-5", "6-30", "30-100", "100+ Days"]
        pivot = pivot.reindex(columns=column_order, fill_value=0)

        pivot["Grand Total"] = pivot.sum(axis=1)

        total_row = pivot.sum()
        total_row.name = "Grand Total"
        pivot = pd.concat([pivot, total_row.to_frame().T])

        return pivot

    @staticmethod
    def create_styled_workbook(df: pd.DataFrame, sheet_name: str) -> Workbook:
        """Create a styled Excel sheet with Ericsson Hilda font"""
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name[:31]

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
    async def _build_open_df(incidents: List[Dict], selected_date: datetime) -> pd.DataFrame:
        """
        Shared helper: builds the IT Daily Open dataframe.
        Called by both generate_daily_report and generate_ageing_report.
        """

        hpsm_lookup = {}
        for row in hpsm_storage:
            incident_number = row.get("incident_number") or row.get("incidentno")
            if incident_number:
                key = str(incident_number).strip().upper().replace(" ", "")
                normalized_row = {
                    ReportGenerator.normalize_column_name(k): v
                    for k, v in row.items()
                }
                hpsm_lookup[key] = normalized_row

        target_date = selected_date - timedelta(days=1)

        open_incidents = []
        for inc in incidents:
            data = inc["data"]

            incident_number = data.get("incident_number")
            if not incident_number:
                continue

            incident_number = str(incident_number).strip().upper().replace(" ", "")
            hpsm_data = hpsm_lookup.get(incident_number, {})

            open_time = ReportGenerator.find_source_column(
                data, "hpsm open time  (mm/dd/yy hh:mm)"
            )
            open_dt = ReportGenerator.parse_datetime_to_date(open_time)
            if not open_dt:
                logger.warning(f"Parse failed: {open_time}")

            if open_dt.date() > target_date.date():
                logger.warning(f"Parse failed: {open_time}")

            hpsm_data = hpsm_lookup.get(incident_number, {})
            priority = hpsm_data.get("priority")
            try:
                if int(priority) not in [1, 2, 3]:
                    continue
            except:
                continue

            open_incidents.append(inc)

        def enrich_with_hpsm(incident_list):
            enriched = []
            for inc in incident_list:
                data = inc["data"].copy()
                incident_number = data.get("incident_number") or data.get("incident number")

                if incident_number:
                    key = str(incident_number).strip().upper().replace(" ", "")

                    handled_workaround = None
                    for _k, _v in data.items():
                        if "workaround" in str(_k).lower():
                            if _v is not None and str(_v).strip() not in ("", "nan", "None"):
                                handled_workaround = _v
                                break

                    if key in hpsm_lookup:
                        hpsm_data = hpsm_lookup[key]
                        for k, v in hpsm_data.items():
                            norm_k = str(k).strip().lower()
                            if norm_k in ["category", "workaround", "workaround yes/no"]:
                                continue
                            data[norm_k] = v

                    if handled_workaround and str(handled_workaround).strip() != "":
                        data["Workaround Yes/No"] = handled_workaround

                    resolution = ReportGenerator.find_source_column(data, "resolution")
                    original_category = data.get("category") or data.get("Category")

                    if ReportGenerator.is_business_cr_text(resolution):
                        data["Category"] = "Business CR"
                    else:
                        data["category"] = original_category

                    data["Workaround Yes/No"] = (
                        data.get("Workaround Yes/No") or
                        data.get("workaround yes/no")
                    )

                    if handled_workaround:
                        data["Workaround"] = handled_workaround

                new_inc = inc.copy()
                new_inc["data"] = data
                enriched.append(new_inc)

            return enriched

        open_incidents = enrich_with_hpsm(open_incidents)
        
        # ✅ CRITICAL: Return the list of open incidents
        return open_incidents

    @staticmethod
    async def generate_daily_report(incidents: List[Dict], selected_date: datetime) -> BytesIO:
        """Generate IT Daily Report with 3 sheets"""
        if not incidents:
            raise ValueError("No incidents to generate report")

        target_date = selected_date - timedelta(days=1)

        # 🔹 Build HPSM lookup
        hpsm_lookup = {}

        for row in hpsm_storage:
            incident_number = row.get("incident_number") or row.get("incidentno")

            if incident_number:
                key = str(incident_number).strip().upper().replace(" ", "")

                normalized_row = {
                    ReportGenerator.normalize_column_name(k): v
                    for k, v in row.items()
                }

                hpsm_lookup[key] = normalized_row

        logger.info(f"📊 Generating IT Daily Report for {target_date.date()}")

        closed_incidents = []

        for inc in incidents:
            data = inc["data"]

            is_open = ReportGenerator.is_incident_open(data, hpsm_lookup)

            if is_open:
                continue

            end_time = ReportGenerator.find_source_column(
                data,
                "hpsm end time  (mm/dd/yy hh:mm)"
            )

            end_dt = ReportGenerator.parse_datetime_to_date(end_time)

            if end_dt and end_dt.date() == target_date.date():
                closed_incidents.append(inc)

        count_total = 0
        count_match = 0
        count_priority_found = 0
        count_after_priority = 0

        open_incidents = []

        for inc in incidents:
            data = inc["data"]

            incident_number = data.get("incident_number")
            if not incident_number:
                continue

            incident_number = str(incident_number).strip().upper().replace(" ", "")

            if incident_number not in hpsm_lookup:
                continue

            open_time = ReportGenerator.find_source_column(
                data, "hpsm open time  (mm/dd/yy hh:mm)"
            )

            open_dt = ReportGenerator.parse_datetime_to_date(open_time)

            if not open_dt:
                continue

            if open_dt.date() > target_date.date():
                continue

            hpsm_data = hpsm_lookup.get(incident_number, {})
            priority = hpsm_data.get("priority")

            try:
                if int(priority) not in [1, 2, 3]:
                    continue
            except:
                continue

            open_incidents.append(inc)

        print("TOTAL:", count_total)
        print("MATCHED:", count_match)
        print("PRIORITY FOUND:", count_priority_found)
        print("AFTER PRIORITY:", count_after_priority)

        # 🔹 Enrich incidents with HPSM data
        def enrich_with_hpsm(incident_list):
            enriched = []

            for inc in incident_list:
                data = inc["data"].copy()

                incident_number = data.get("incident_number") or data.get("incident number")

                if incident_number:
                    key = str(incident_number).strip().upper().replace(" ", "")

                    # Preserve workaround from Handled sheet before HPSM overwrites
                    handled_workaround = None
                    for _k, _v in data.items():
                        if "workaround" in str(_k).lower():
                            if _v is not None and str(_v).strip() not in ("", "nan", "None"):
                                handled_workaround = _v
                                break

                    if key in hpsm_lookup:
                        hpsm_data = hpsm_lookup[key]

                        for k, v in hpsm_data.items():
                            norm_k = str(k).strip().lower()

                            if norm_k in ["category", "workaround", "workaround yes/no"]:
                                continue

                            data[norm_k] = v

                    if handled_workaround and str(handled_workaround).strip() != "":
                        data["Workaround Yes/No"] = handled_workaround

                    resolution = ReportGenerator.find_source_column(data, "resolution")

                    original_category = (
                        data.get("category") or
                        data.get("Category")
                    )

                    # ✅ Use shared helper — catches "business cr" AND "CR-IT-xxxx" etc.
                    if ReportGenerator.is_business_cr_text(resolution):
                        data["category"] = "Business CR"
                    else:
                        data["category"] = original_category

                    data["Workaround Yes/No"] = (
                        data.get("Workaround Yes/No") or
                        data.get("workaround yes/no")
                    )

                    if handled_workaround:
                        data["workaround"] = handled_workaround

                new_inc = inc.copy()
                new_inc["data"] = data
                enriched.append(new_inc)

            return enriched

        # 🔥 APPLY ENRICHMENT
        closed_incidents = enrich_with_hpsm(closed_incidents)
        open_incidents = enrich_with_hpsm(open_incidents)

        df_closed = ReportGenerator.map_data_to_report(closed_incidents, "it_daily_closed", target_date)
        wb = ReportGenerator.create_styled_workbook(df_closed, "IT Daily Closed")

        df_open = ReportGenerator.map_data_to_report(open_incidents, "it_daily_open", selected_date)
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

        pivot_df = ReportGenerator.create_pivot_dataframe(df_open)

        ws_pivot = wb.create_sheet("Pivot Table")

        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(name="Ericsson Hilda", bold=True, color="FFFFFF", size=9)
        total_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        total_font = Font(name="Ericsson Hilda", bold=True, size=9)
        data_font = Font(name="Ericsson Hilda", size=9)
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

        headers = ["Incident Category"] + list(pivot_df.columns)
        for c_idx, col in enumerate(headers, 1):
            cell = ws_pivot.cell(row=1, column=c_idx, value=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.border = border
            cell.alignment = Alignment(horizontal='center', vertical='center')

        pivot_reset = pivot_df.reset_index()

        for r_idx, row in enumerate(pivot_reset.values, 2):
            for c_idx, val in enumerate(row, 1):
                cell = ws_pivot.cell(row=r_idx, column=c_idx, value=val)
                cell.font = data_font
                cell.border = border
                cell.alignment = Alignment(horizontal='center', vertical='center')

                if str(row[0]).strip().lower() == "grand total":
                    cell.fill = total_fill
                    cell.font = total_font

                if headers[c_idx - 1] == "Grand Total":
                    cell.fill = total_fill
                    cell.font = total_font

        for col in ws_pivot.columns:
            max_len = max(len(str(cell.value)) if cell.value else 0 for cell in col)
            ws_pivot.column_dimensions[col[0].column_letter].width = min(max_len + 2, 40)

        ws_pivot.freeze_panes = "A2"

        # Create matplotlib chart
        chart_path = create_dark_chart(pivot_df)

        # Insert into Excel
        img = XLImage(chart_path)

        chart_start_row = len(pivot_df) + 4
        ws_pivot.add_image(img, f"A{chart_start_row}")

        output = BytesIO()
        wb.save(output)
        output.seek(0)

        logger.info(f"✅ IT Daily Report generated with {len(closed_incidents)} closed and {len(open_incidents)} open incidents")

        return output

    @staticmethod
    async def generate_ageing_report(incidents: List[Dict], selected_date: datetime) -> BytesIO:
        """Generate Ageing Report.
        User enters report SEND date (e.g. 16th April).
        Data cutoff = send_date - 2 days (e.g. 14th April 23:59).
        Open incidents >= 3 days old as of cutoff are included.
        """
        if not incidents:
            raise ValueError("No incidents to generate report")

        target_date = (selected_date - timedelta(days=2)).replace(hour=23, minute=59, second=59)

        logger.info(f"📊 Ageing Report | Send date: {selected_date.date()} | Data as of: {target_date}")

        # 🔥 NEW FLOW — derive ageing from IT Daily Open
        df_open_incidents = await ReportGenerator._build_open_df(incidents, selected_date)

        df_open = ReportGenerator.map_data_to_report(
            df_open_incidents,
            "it_daily_open",
            selected_date
        )

        df_ageing = ReportGenerator.generate_ageing_from_df(df_open)

        if 'Ageing of TT (days)' in df_ageing.columns:
            df_ageing = df_ageing.sort_values('Ageing of TT (days)', ascending=False, na_position='last')

        wb = ReportGenerator.create_styled_workbook(df_ageing, "Ageing Open Ops Incidents")

        summary_df = create_ageing_summary(df_ageing)

        ws_summary = wb.create_sheet("Summary")

        # Styles (reuse your existing ones if you want)
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(name="Ericsson Hilda", bold=True, color="FFFFFF", size=9)
        data_font = Font(name="Ericsson Hilda", size=9)
        total_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
        total_font = Font(name="Ericsson Hilda", bold=True, size=9)

        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

        # Write headers
        headers = ["Category"] + list(summary_df.columns)

        for col_idx, col_name in enumerate(headers, 1):
            cell = ws_summary.cell(row=1, column=col_idx, value=col_name)
            cell.fill = header_fill
            cell.font = header_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center")

        # Write data
        summary_reset = summary_df.reset_index()

        for r_idx, row in enumerate(summary_reset.values, 2):
            for c_idx, val in enumerate(row, 1):
                cell = ws_summary.cell(row=r_idx, column=c_idx, value=val)
                cell.font = data_font
                cell.border = border
                cell.alignment = Alignment(horizontal="center")

                # Highlight totals
            if str(row[0]).lower() == "grand total" or headers[c_idx-1] == "Grand Total":
                cell.fill = total_fill
                cell.font = total_font

        # Auto width
        for col in ws_summary.columns:
            max_len = max(len(str(cell.value)) if cell.value else 0 for cell in col)
            ws_summary.column_dimensions[col[0].column_letter].width = min(max_len + 2, 40)

        ws_summary.freeze_panes = "A2"

        output = BytesIO()
        wb.save(output)
        output.seek(0)

        logger.info(f"✅ Ageing Report generated with {len(df_ageing)} ageing incidents")

        return output
    
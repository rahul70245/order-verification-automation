import os
import re
import io
import logging
from pathlib import Path
from datetime import datetime
import difflib

import requests
import gspread
import pytesseract

from dotenv import load_dotenv
from dateutil import parser as date_parser
from PIL import Image, ImageOps, ImageEnhance

from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload


# ============================================================
# 1. CONFIGURATION
# ============================================================

load_dotenv()

BASE_DIR = Path(__file__).resolve().parent

GOOGLE_CREDENTIALS_FILE = os.getenv("GOOGLE_CREDENTIALS_FILE", "service_account.json")
SPREADSHEET_ID = os.getenv("SPREADSHEET_ID", "")
WORKSHEET_NAME = os.getenv("WORKSHEET_NAME", "Sheet1")

LEADSQUARED_API_HOST = os.getenv(
    "LEADSQUARED_API_HOST", "https://api-in21.leadsquared.com/v2"
).rstrip("/")
LEADSQUARED_ACCESS_KEY = os.getenv("LEADSQUARED_ACCESS_KEY", "")
LEADSQUARED_SECRET_KEY = os.getenv("LEADSQUARED_SECRET_KEY", "")

CALL_EVENT_CODES = {
    code.strip()
    for code in os.getenv("CALL_EVENT_CODES", "21,22").split(",")
    if code.strip()
}

CALL_THRESHOLD_SECONDS = int(os.getenv("CALL_THRESHOLD_SECONDS", "60"))

# Allowed values: seconds, minutes, unknown
LEADSQUARED_DURATION_UNIT = os.getenv("LEADSQUARED_DURATION_UNIT", "unknown").strip().lower()

MAX_ORDERS = int(os.getenv("MAX_ORDERS", "5"))

DRY_RUN = os.getenv("DRY_RUN", "true").strip().lower() == "true"

# When true, saves the cropped cell images to ./debug_crops for inspection.
DEBUG_OCR = os.getenv("DEBUG_OCR", "false").strip().lower() == "true"

TESSERACT_PATH = os.getenv(
    "TESSERACT_PATH", r"C:\Program Files\Tesseract-OCR\tesseract.exe"
)

if Path(TESSERACT_PATH).exists():
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH


# ============================================================
# 2. LOGGING
# ============================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-8s | %(message)s",
    datefmt="%H:%M:%S",
    handlers=[logging.StreamHandler()],
    force=True
)

logger = logging.getLogger("order_verification")


def log_section(title):
    logger.info("")
    logger.info("=" * 75)
    logger.info("  %s", title)
    logger.info("=" * 75)


def log_step(message):
    logger.info("  >> %s", message)


def log_success(message):
    logger.info("  [SUCCESS] %s", message)


def log_warning(message):
    logger.warning("  [WARNING] %s", message)


def log_failure(message):
    logger.error("  [FAILED] %s", message)


# ============================================================
# 3. GENERAL HELPERS
# ============================================================

def clean_text(value):
    if value is None:
        return ""
    return str(value).strip()


def safe_error(exc):
    return str(exc).splitlines()[0][:250]


def normalize_phone(phone):
    digits = re.sub(r"\D", "", clean_text(phone))
    if len(digits) > 10:
        return digits[-10:]
    return digits


def normalize_name(name):
    name = clean_text(name).lower()
    name = re.sub(r"[^a-z0-9 ]", " ", name)
    return " ".join(name.split())


def names_are_compatible(sheet_name, lead_name):
    sheet_name = normalize_name(sheet_name)
    lead_name = normalize_name(lead_name)

    if not sheet_name or not lead_name:
        return None

    if sheet_name == lead_name:
        return True

    sheet_parts = set(sheet_name.split())
    lead_parts = set(lead_name.split())

    return bool(sheet_parts.intersection(lead_parts))


def parse_order_date(value):
    if not clean_text(value):
        return None
    try:
        return date_parser.parse(clean_text(value), dayfirst=True, fuzzy=True).date()
    except (ValueError, TypeError, OverflowError):
        return None


def parse_datetime(value):
    """
    Supports:
    1. LeadSquared .NET format: /Date(1793367293000+0000)/
    2. Normal date/time strings.
    """
    if not clean_text(value):
        return None

    value = clean_text(value)

    match = re.search(r"/Date\((-?\d+)(?:[+-]\d{4})?\)/", value)

    if match:
        try:
            timestamp_ms = int(match.group(1))
            return datetime.fromtimestamp(timestamp_ms / 1000)
        except (ValueError, OSError, OverflowError):
            return None

    try:
        return date_parser.parse(value, dayfirst=True, fuzzy=True)
    except (ValueError, TypeError, OverflowError):
        return None


def first_value(data, possible_keys):
    if not isinstance(data, dict):
        return ""

    for key in possible_keys:
        value = data.get(key)
        if value not in (None, ""):
            return value

    return ""


def get_nested_value(data, possible_keys):
    if isinstance(data, dict):
        for key in possible_keys:
            if key in data and data[key] not in (None, ""):
                return data[key]
        for value in data.values():
            result = get_nested_value(value, possible_keys)
            if result not in (None, ""):
                return result

    elif isinstance(data, list):
        for item in data:
            result = get_nested_value(item, possible_keys)
            if result not in (None, ""):
                return result

    return ""


def get_activity_field(details, possible_keys):
    """
    LeadSquared activity fields are stored inside details["Fields"].
    This function reads the actual field values.
    """
    if not isinstance(details, dict):
        return ""

    fields = details.get("Fields", [])

    if not isinstance(fields, list):
        return ""

    possible_keys = {key.lower() for key in possible_keys}

    for field in fields:
        if not isinstance(field, dict):
            continue

        schema_name = clean_text(field.get("SchemaName")).lower()
        internal_name = clean_text(field.get("InternalName")).lower()
        display_name = clean_text(field.get("DisplayName")).lower()

        if (
            schema_name in possible_keys
            or internal_name in possible_keys
            or display_name in possible_keys
        ):
            value = field.get("Value")
            if value not in (None, ""):
                return value

    return ""


def extract_lead_fields(response):
    if isinstance(response, list):
        if response and isinstance(response[0], dict):
            response = response[0]

    if not isinstance(response, dict):
        return {}

    if isinstance(response.get("LeadDetails"), list):
        result = {}
        for item in response["LeadDetails"]:
            if isinstance(item, dict):
                key = item.get("Attribute") or item.get("SchemaName")
                value = item.get("Value")
                if key:
                    result[key] = value
        if result:
            return result

    return response


# ============================================================
# 4. GOOGLE SHEETS + DRIVE CONNECTION
# ============================================================

def connect_google_services():

    log_section("GOOGLE SERVICES CONNECTION")

    credentials_path = BASE_DIR / GOOGLE_CREDENTIALS_FILE

    log_step(f"Looking for credentials file: {credentials_path.name}")

    if not credentials_path.exists():
        raise RuntimeError("Google credentials file not found.")

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive.readonly"
    ]

    credentials = Credentials.from_service_account_file(
        str(credentials_path),
        scopes=scopes
    )

    log_success("Google credentials loaded.")

    sheets_client = gspread.authorize(credentials)

    log_step("Connecting to Google Spreadsheet...")

    if not SPREADSHEET_ID:
        raise RuntimeError("SPREADSHEET_ID missing in .env")

    spreadsheet = sheets_client.open_by_key(SPREADSHEET_ID)
    worksheet = spreadsheet.worksheet(WORKSHEET_NAME)

    log_success(f"Connected to worksheet: {WORKSHEET_NAME}")

    drive_service = build(
        "drive",
        "v3",
        credentials=credentials,
        cache_discovery=False
    )

    log_success("Google Drive service initialized.")

    return worksheet, drive_service


# ============================================================
# 5. LEADSQUARED API
# ============================================================

def leadsquared_request(method, endpoint, params=None, json_body=None):

    if not LEADSQUARED_ACCESS_KEY or not LEADSQUARED_SECRET_KEY:
        raise RuntimeError("LeadSquared API credentials missing in .env")

    request_params = {
        "accessKey": LEADSQUARED_ACCESS_KEY,
        "secretKey": LEADSQUARED_SECRET_KEY
    }

    if params:
        request_params.update(params)

    url = f"{LEADSQUARED_API_HOST}/{endpoint.lstrip('/')}"

    log_step(f"LeadSquared API: {endpoint}")

    try:
        response = requests.request(
            method=method,
            url=url,
            params=request_params,
            json=json_body,
            timeout=30
        )

        logger.info("API HTTP Status: %s", response.status_code)

        if not response.ok:
            log_failure(f"LeadSquared API returned HTTP {response.status_code}")
            raise RuntimeError(f"LeadSquared API error: HTTP {response.status_code}")

        try:
            return response.json()
        except ValueError:
            raise RuntimeError("LeadSquared returned invalid JSON.")

    except requests.Timeout:
        raise RuntimeError("LeadSquared API request timed out.")

    except requests.ConnectionError:
        raise RuntimeError("Could not connect to LeadSquared.")

    except requests.RequestException:
        raise RuntimeError("LeadSquared API request failed.")


def get_lead_details(lead_id):

    log_step("Fetching LeadSquared lead details...")

    response = leadsquared_request(
        "GET",
        "LeadManagement.svc/Leads.GetById",
        params={"id": lead_id}
    )

    lead = extract_lead_fields(response)

    if lead:
        log_success("Lead details received.")
    else:
        log_warning("Lead details response is empty.")

    return lead


def get_lead_activities(lead_id):

    log_step("Fetching LeadSquared activities...")

    response = leadsquared_request(
        "POST",
        "ProspectActivity.svc/Retrieve",
        params={"leadId": lead_id},
        json_body={}
    )

    if isinstance(response, list):
        return response

    if isinstance(response, dict):
        for key in ["ProspectActivities", "Activities", "data", "Results"]:
            if isinstance(response.get(key), list):
                return response[key]

    return []


def get_activity_details(activity_id):

    return leadsquared_request(
        "GET",
        "ProspectActivity.svc/GetActivityDetails",
        params={"activityId": activity_id}
    )


# ============================================================
# 6. LEAD LINK + CUSTOMER MATCHING
# ============================================================

def extract_lead_id(lead_link):

    value = clean_text(lead_link)

    if not value:
        return ""

    uuid_match = re.search(
        r"[0-9a-fA-F]{8}-"
        r"[0-9a-fA-F]{4}-"
        r"[0-9a-fA-F]{4}-"
        r"[0-9a-fA-F]{4}-"
        r"[0-9a-fA-F]{12}",
        value
    )

    if uuid_match:
        return uuid_match.group(0)

    return value


def verify_customer(sheet_row, lead_details):

    log_section("CUSTOMER MATCHING")

    errors = []
    manual = []

    sheet_phone = normalize_phone(sheet_row.get("Contact Number"))
    sheet_name = clean_text(sheet_row.get("Cx Name"))

    lead_phone = normalize_phone(
        first_value(lead_details, ["Phone", "Mobile", "MobileNumber", "PhoneNumber"])
    )

    first_name = clean_text(first_value(lead_details, ["FirstName", "First Name"]))
    last_name = clean_text(first_value(lead_details, ["LastName", "Last Name"]))
    lead_name = clean_text(first_value(lead_details, ["Name", "FullName", "Full Name"]))

    if not lead_name:
        lead_name = f"{first_name} {last_name}".strip()

    logger.info("Sheet Customer Name : %s", sheet_name)
    logger.info("LeadSquared Name    : %s", lead_name)
    logger.info("Sheet Phone         : %s", sheet_phone)
    logger.info("LeadSquared Phone   : %s", lead_phone)

    if not sheet_phone or not lead_phone:
        log_warning("Phone number unavailable for comparison.")
        manual.append("CUSTOMER PHONE COULD NOT BE VERIFIED")

    elif sheet_phone == lead_phone:
        log_success("Customer phone number matched.")

    else:
        log_failure("Customer phone number mismatch.")
        errors.append("CUSTOMER CONTACT MISMATCH")

    name_match = names_are_compatible(sheet_name, lead_name)

    if name_match is True:
        log_success("Customer name matched.")

    elif name_match is False:
        log_warning("Customer name needs manual review.")
        manual.append("CUSTOMER NAME NEEDS MANUAL REVIEW")

    else:
        log_warning("Customer name unavailable.")
        manual.append("CUSTOMER NAME COULD NOT BE VERIFIED")

    return errors, manual, lead_name, lead_phone


# ============================================================
# 7. CALL DURATION CONVERSION
# ============================================================

def parse_call_duration(value):

    if value in (None, ""):
        return None

    value = clean_text(value)

    # MM:SS or HH:MM:SS format
    if ":" in value:
        try:
            parts = [float(x) for x in value.split(":")]

            if len(parts) == 2:
                minutes, seconds = parts
                return int(minutes * 60 + seconds)

            if len(parts) == 3:
                hours, minutes, seconds = parts
                return int(hours * 3600 + minutes * 60 + seconds)

        except (ValueError, TypeError):
            return None

    try:
        number = float(re.sub(r"[^0-9.]", "", value))

        if LEADSQUARED_DURATION_UNIT == "seconds":
            return int(number)

        if LEADSQUARED_DURATION_UNIT == "minutes":
            return int(number * 60)

        return None

    except (ValueError, TypeError):
        return None


# ============================================================
# 8. CALL VERIFICATION - INBOUND + OUTBOUND
# ============================================================

def verify_call_before_order(lead_id, order_date):

    log_section("CALL VERIFICATION")

    logger.info("Lead ID                 : %s", lead_id)
    logger.info("Order Date              : %s", order_date)
    logger.info("Allowed Event Codes     : %s", CALL_EVENT_CODES)
    logger.info("Duration Threshold      : > %s seconds", CALL_THRESHOLD_SECONDS)
    logger.info("Configured Duration Unit: %s", LEADSQUARED_DURATION_UNIT)

    result = {
        "passed": False,
        "errors": [],
        "manual": [],
        "matched_call": None
    }

    if not order_date:
        log_failure("Order date is invalid.")
        result["manual"].append("INVALID ORDER DATE - CALL VERIFICATION NOT POSSIBLE")
        return result

    # Fetch activities
    try:
        activities = get_lead_activities(lead_id)
        log_success(f"Retrieved {len(activities)} activities.")

    except Exception as exc:
        log_failure(f"Could not retrieve activities: {safe_error(exc)}")
        result["manual"].append("CALL ACTIVITIES COULD NOT BE FETCHED")
        return result

    if not activities:
        log_warning("No activities found for this lead.")
        result["errors"].append("NO ACTIVITIES FOUND IN LEADSQUARED")
        return result

    # Display event codes
    log_step("Inspecting activity event codes...")

    all_codes = []

    for index, activity in enumerate(activities, start=1):

        if not isinstance(activity, dict):
            continue

        event_code = clean_text(
            first_value(activity, ["EventCode", "Eventcode", "ActivityEventCode"])
        )

        activity_id = first_value(activity, ["ActivityId", "ActivityID", "Id"])

        all_codes.append(event_code)

        logger.info(
            "Activity %s | ID: %s | Event Code: %s",
            index,
            activity_id or "Unavailable",
            event_code or "Unavailable"
        )

    logger.info("All Event Codes Found: %s", sorted(set(all_codes)))

    # Filter inbound + outbound call activities
    call_activities = [
        activity
        for activity in activities
        if isinstance(activity, dict)
        and clean_text(
            first_value(activity, ["EventCode", "Eventcode", "ActivityEventCode"])
        ) in CALL_EVENT_CODES
    ]

    logger.info("Activities matching configured call codes: %s", len(call_activities))

    if not call_activities:
        log_warning("No activity matched configured call event codes.")
        result["manual"].append(
            "CALL EVENT CODE NOT MATCHED - CHECK LEADSQUARED EVENT CODES"
        )
        return result

    found_call_before_order = False
    found_answered_call = False
    found_duration = False
    unknown_duration = False
    activity_detail_failures = 0

    for index, activity in enumerate(call_activities, start=1):

        activity_id = first_value(activity, ["ActivityId", "ActivityID", "Id"])

        log_section(f"CALL {index} OF {len(call_activities)}")

        logger.info("Activity ID: %s", activity_id)

        if not activity_id:
            log_warning("Activity ID missing. Skipping.")
            continue

        try:
            details = get_activity_details(activity_id)
            log_success("Activity details received.")

        except Exception as exc:
            activity_detail_failures += 1
            log_failure(f"Activity details failed: {safe_error(exc)}")
            continue

        if isinstance(details, dict):
            logger.info("Returned detail fields: %s", list(details.keys()))

        fields = details.get("Fields", []) if isinstance(details, dict) else []

        if isinstance(fields, list):

            logger.info("Activity field values:")

            for field in fields:

                if not isinstance(field, dict):
                    continue

                schema = field.get("SchemaName", "")
                display = field.get("DisplayName", "")
                value = field.get("Value", "")

                logger.info(
                    "  Field: %s | Display: %s | Value: %s",
                    schema,
                    display,
                    value
                )

        # CALL DATE
        call_date_value = first_value(
            details,
            ["CreatedOn", "CreatedOnString", "ActivityDateTime", "ActivityDate"]
        )

        if not call_date_value:
            call_date_value = first_value(
                activity,
                ["ActivityDateTime", "ActivityDate", "CreatedOn", "CreatedOnString"]
            )

        logger.info("Raw Call Date: %s", call_date_value or "Not found")

        call_datetime = parse_datetime(call_date_value)

        if not call_datetime:
            log_warning("Call date could not be parsed.")
            continue

        call_date = call_datetime.date()

        logger.info("Parsed Call Date: %s", call_date)
        logger.info("Order Date: %s", order_date)

        # Ignore time. Same date is accepted.
        if call_date > order_date:
            log_warning("Call happened after order date. Not eligible.")
            continue

        found_call_before_order = True

        log_success("Call date is on or before order date.")

        # CALL STATUS
        status = clean_text(
            get_activity_field(details, ["Status", "ActivityStatus", "CallStatus"])
        ).lower()

        logger.info("Call Status: %s", status or "Not found")

        if status != "answered":
            log_warning(
                f"Call status is '{status or 'unknown'}'. Only Answered calls qualify."
            )
            continue

        found_answered_call = True

        log_success("Answered call found.")

        # CALL DURATION
        duration_value = get_activity_field(
            details,
            ["mx_Custom_3", "Duration", "CallDuration", "Call Duration"]
        )

        logger.info("Raw Call Duration: %s", duration_value or "Not found")

        if duration_value in (None, ""):
            unknown_duration = True
            log_warning("Duration field not found in activity Fields.")
            continue

        if LEADSQUARED_DURATION_UNIT not in ("seconds", "minutes"):
            unknown_duration = True
            log_warning(
                "Duration unit is unknown. Set LEADSQUARED_DURATION_UNIT in .env."
            )
            continue

        duration_seconds = parse_call_duration(duration_value)

        if duration_seconds is None:
            unknown_duration = True
            log_warning("Duration could not be converted into seconds.")
            continue

        logger.info("Converted Call Duration: %s seconds", duration_seconds)
        logger.info("Required Duration: MORE THAN %s seconds", CALL_THRESHOLD_SECONDS)

        # Strictly greater than threshold
        if duration_seconds > CALL_THRESHOLD_SECONDS:

            found_duration = True

            log_success(
                f"Duration passed: {duration_seconds} > {CALL_THRESHOLD_SECONDS}"
            )

            result["passed"] = True

            result["matched_call"] = {
                "activity_id": activity_id,
                "call_date": str(call_date),
                "duration_seconds": duration_seconds,
                "status": status
            }

            break

        else:
            log_warning(
                f"Duration failed: {duration_seconds} is not "
                f"greater than {CALL_THRESHOLD_SECONDS}"
            )

    # FINAL CALL DECISION
    log_section("CALL VERIFICATION RESULT")

    if result["passed"]:

        log_success("CALL VERIFICATION PASSED.")
        logger.info("Matched Call: %s", result["matched_call"])

    elif not found_call_before_order:

        if activity_detail_failures == len(call_activities):
            result["manual"].append("CALL DETAILS COULD NOT BE FETCHED - MANUAL REVIEW")
        else:
            result["errors"].append(
                "NO INBOUND/OUTBOUND CALL FOUND ON OR BEFORE ORDER DATE"
            )

        log_failure("No eligible call found on or before order date.")

    elif not found_answered_call:

        result["errors"].append("NO ANSWERED CALL FOUND ON OR BEFORE ORDER DATE")
        log_failure("No answered call found.")

    elif unknown_duration and not found_duration:

        result["manual"].append("CALL DURATION UNIT OR FIELD UNKNOWN - MANUAL REVIEW")
        log_warning("Call duration could not be verified.")

    elif not found_duration:

        result["errors"].append(
            f"NO ANSWERED CALL ABOVE {CALL_THRESHOLD_SECONDS} SECONDS"
        )
        log_failure("No answered call exceeded the configured duration.")

    return result


# ============================================================
# 9. GOOGLE DRIVE SCREENSHOT DOWNLOAD
# ============================================================

def extract_drive_file_id(link):

    link = clean_text(link)

    if not link:
        return ""

    patterns = [
        r"/file/d/([a-zA-Z0-9_-]+)",
        r"[?&]id=([a-zA-Z0-9_-]+)",
        r"/d/([a-zA-Z0-9_-]+)"
    ]

    for pattern in patterns:
        match = re.search(pattern, link)
        if match:
            return match.group(1)

    if re.fullmatch(r"[a-zA-Z0-9_-]+", link):
        return link

    return ""


def download_screenshot(drive_service, screenshot_link):

    file_id = extract_drive_file_id(screenshot_link)

    if not file_id:
        raise RuntimeError("Invalid Google Drive screenshot link.")

    log_step(f"Google Drive File ID: {file_id}")

    try:

        metadata = drive_service.files().get(
            fileId=file_id,
            fields="id,name,mimeType"
        ).execute()

        file_name = metadata.get("name", "")
        mime_type = metadata.get("mimeType", "")

        logger.info("Screenshot File Name: %s", file_name)
        logger.info("Screenshot MIME Type: %s", mime_type)

        if not mime_type.startswith("image/"):
            raise RuntimeError("Screenshot file is not an image.")

        request = drive_service.files().get_media(fileId=file_id)

        file_buffer = io.BytesIO()
        downloader = MediaIoBaseDownload(file_buffer, request)

        done = False

        while not done:
            status, done = downloader.next_chunk()
            if status:
                logger.info(
                    "Screenshot download progress: %s%%",
                    int(status.progress() * 100)
                )

        file_buffer.seek(0)

        log_success("Screenshot downloaded successfully.")

        return file_buffer, file_id, file_name

    except Exception as exc:

        message = safe_error(exc)

        if "404" in message or "File not found" in message:
            raise RuntimeError("File not found or service account has no Drive access.")

        if "403" in message or "Permission" in message:
            raise RuntimeError("Drive permission denied for service account.")

        raise RuntimeError(f"Screenshot download failed: {message}")



# ============================================================
# 10. OCR - PAYMENT ID + AMOUNT EXTRACTION
# ============================================================

def prepare_ocr_image(image):
    """Prepare multiple OCR-friendly versions of the screenshot."""

    image = ImageOps.exif_transpose(image).convert("RGB")
    gray = ImageOps.grayscale(image)

    # Upscale for better character recognition.
    if gray.width < 3000:
        scale = 3
        gray = gray.resize(
            (gray.width * scale, gray.height * scale),
            Image.Resampling.LANCZOS
        )

    gray = ImageOps.autocontrast(gray)

    sharpened = ImageEnhance.Sharpness(gray).enhance(2.0)
    contrast = ImageEnhance.Contrast(sharpened).enhance(1.8)

    threshold_value = otsu_threshold(contrast)

    binary = contrast.point(
        lambda p: 255 if p > threshold_value else 0
    )

    return {
        "grayscale": gray,
        "sharpened": sharpened,
        "contrast": contrast,
        "binary": binary
    }


def run_ocr_variants(image, kind="general"):
    """Run multiple OCR configurations and retain distinct results."""

    prepared = prepare_ocr_image(image)
    results = []

    if kind == "payment_id":
        configs = [
            "--oem 3 --psm 6",
            "--oem 3 --psm 7",
            "--oem 3 --psm 8",
            "--oem 3 --psm 13"
        ]

    elif kind == "amount":
        configs = [
            "--oem 3 --psm 6",
            "--oem 3 --psm 7",
            "--oem 3 --psm 8",
            "--oem 3 --psm 13",
            "--oem 3 --psm 7 -c tessedit_char_whitelist=0123456789.,₹RsINR"
        ]

    else:
        configs = [
            "--oem 3 --psm 6",
            "--oem 3 --psm 11"
        ]

    for variant in prepared.values():
        for config in configs:
            try:
                text = pytesseract.image_to_string(
                    variant,
                    config=config
                ).strip()

                if text and text not in results:
                    results.append(text)

            except Exception as exc:
                logger.warning("OCR variant failed: %s", safe_error(exc))

    return results


def extract_ocr_text(image_buffer):

    log_step("Opening screenshot for OCR...")

    try:
        image_buffer.seek(0)
        image = Image.open(image_buffer)
        image = ImageOps.exif_transpose(image).convert("RGB")

        logger.info(
            "Original image dimensions: %s x %s",
            image.width,
            image.height
        )

        prepared = prepare_ocr_image(image)
        candidates = []
        all_lines = []

        for variant_name, variant in prepared.items():

            for psm in (6, 11, 12):

                config = f"--oem 3 --psm {psm}"

                data = pytesseract.image_to_data(
                    variant,
                    config=config,
                    output_type=pytesseract.Output.DICT
                )

                text = pytesseract.image_to_string(
                    variant,
                    config=config
                ).strip()

                grouped = {}

                for i, raw_word in enumerate(data.get("text", [])):

                    word = clean_text(raw_word)

                    if not word:
                        continue

                    key = (
                        data["block_num"][i],
                        data["par_num"][i],
                        data["line_num"][i]
                    )

                    grouped.setdefault(key, []).append(word)

                lines = [
                    " ".join(words)
                    for words in grouped.values()
                    if words
                ]

                word_count = sum(
                    1 for word in data.get("text", [])
                    if clean_text(word)
                )

                candidates.append({
                    "text": text,
                    "lines": lines,
                    "word_count": word_count,
                    "variant": variant_name,
                    "psm": psm
                })

                for line in lines:
                    if line not in all_lines:
                        all_lines.append(line)

                logger.info(
                    "OCR %s PSM %s: %s words",
                    variant_name,
                    psm,
                    word_count
                )

        if not candidates:
            return "", []

        best = max(
            candidates,
            key=lambda item: (
                item["word_count"],
                len(item["text"])
            )
        )

        logger.info(
            "Selected general OCR: %s / PSM %s",
            best["variant"],
            best["psm"]
        )

        if best["text"]:
            log_success("General OCR extraction completed.")
        else:
            log_warning("OCR returned empty text.")

        return best["text"], all_lines

    except pytesseract.TesseractNotFoundError:
        raise RuntimeError(
            "Tesseract OCR not found. Check TESSERACT_PATH."
        )

    except Exception as exc:
        raise RuntimeError(
            f"OCR processing failed: {safe_error(exc)}"
        )


def otsu_threshold(img):
    """Calculate automatic black/white threshold."""

    hist = img.histogram()[:256]
    total = sum(hist)

    if total == 0:
        return 128

    sum_all = sum(i * h for i, h in enumerate(hist))
    sum_b = 0
    weight_b = 0
    best_var = -1.0
    best_t = 128

    for t in range(256):

        weight_b += hist[t]

        if weight_b == 0:
            continue

        weight_f = total - weight_b

        if weight_f == 0:
            break

        sum_b += t * hist[t]

        mean_b = sum_b / weight_b
        mean_f = (sum_all - sum_b) / weight_f

        variance = (
            weight_b * weight_f * (mean_b - mean_f) ** 2
        )

        if variance > best_var:
            best_var = variance
            best_t = t

    return best_t


def pad_image(img, px=40, fill=255):
    return ImageOps.expand(img, border=px, fill=fill)


def extract_dynamic_payment_cells(image_buffer, contact_number=""):
    """
    Extract payment information without using customer phone number.

    Reads the screenshot using:
    - Full screenshot OCR
    - Payment ID / Transaction ID labels
    - Amount Paid / Amount labels
    - OCR line proximity

    The contact_number argument is retained only for compatibility
    with older calls. It is never read or used.
    """

    result = {
        "amount_text": "",
        "payment_id_text": "",
        "row_found": False,
        "payment_document": False
    }

    try:
        image_buffer.seek(0)
        original = ImageOps.exif_transpose(
            Image.open(image_buffer)
        ).convert("RGB")

        prepared = prepare_ocr_image(original)

        all_lines = []
        payment_reference_lines = []
        amount_lines = []

        payment_label_pattern = re.compile(
            r"payment\s*(id|no|number|reference|ref)"
            r"|transaction\s*(id|no|number|reference|ref)"
            r"|txn\s*(id|no|number|reference|ref)"
            r"|upi\s*(transaction\s*)?(id|reference|ref)"
            r"|utr|rrn|bank\s*reference",
            re.IGNORECASE
        )

        amount_label_pattern = re.compile(
            r"amount\s*(paid|received|credited|debited|inr|rs)?"
            r"|paid\s*amount"
            r"|total\s*(amount|paid)"
            r"|transaction\s*(amount|value)"
            r"|payment\s*(amount|value)",
            re.IGNORECASE
        )

        # Read every prepared image using multiple OCR layouts.
        for variant_name, variant in prepared.items():

            for psm in (6, 11, 12):

                data = pytesseract.image_to_data(
                    variant,
                    config=f"--oem 3 --psm {psm}",
                    output_type=pytesseract.Output.DICT
                )

                grouped = {}

                for i, raw_word in enumerate(data.get("text", [])):

                    word = clean_text(raw_word)

                    if not word:
                        continue

                    key = (
                        data["block_num"][i],
                        data["par_num"][i],
                        data["line_num"][i]
                    )

                    grouped.setdefault(key, []).append({
                        "text": word,
                        "left": int(data["left"][i]),
                        "top": int(data["top"][i]),
                        "width": int(data["width"][i]),
                        "height": int(data["height"][i])
                    })

                for words in grouped.values():

                    if not words:
                        continue

                    line_text = " ".join(
                        word["text"] for word in words
                    )

                    line = {
                        "text": line_text,
                        "top": min(w["top"] for w in words),
                        "bottom": max(
                            w["top"] + w["height"] for w in words
                        ),
                        "left": min(w["left"] for w in words),
                        "right": max(
                            w["left"] + w["width"] for w in words
                        )
                    }

                    if line_text not in [
                        item["text"] for item in all_lines
                    ]:
                        all_lines.append(line)

        # Find payment reference and amount labels.
        for line in all_lines:

            text = line["text"]

            if payment_label_pattern.search(text):
                payment_reference_lines.append(line)

            if amount_label_pattern.search(text):
                amount_lines.append(line)

        # Full screenshot OCR from all variants.
        full_text_candidates = []

        for variant in prepared.values():

            for psm in (6, 11, 12, 13):

                text = pytesseract.image_to_string(
                    variant,
                    config=f"--oem 3 --psm {psm}"
                ).strip()

                if text and text not in full_text_candidates:
                    full_text_candidates.append(text)

        full_text = "\n".join(full_text_candidates)

        # Extract lines near payment reference labels.
        reference_context = []

        for label in payment_reference_lines:

            label_y = (label["top"] + label["bottom"]) / 2

            nearby = sorted(
                all_lines,
                key=lambda item: abs(
                    ((item["top"] + item["bottom"]) / 2) - label_y
                )
            )

            for line in nearby[:5]:
                if line["text"] not in reference_context:
                    reference_context.append(line["text"])

        # Extract lines near amount labels.
        amount_context = []

        for label in amount_lines:

            label_y = (label["top"] + label["bottom"]) / 2

            nearby = sorted(
                all_lines,
                key=lambda item: abs(
                    ((item["top"] + item["bottom"]) / 2) - label_y
                )
            )

            for line in nearby[:5]:
                if line["text"] not in amount_context:
                    amount_context.append(line["text"])

        # Keep full OCR too, because payment ID may be on a separate line.
        result["payment_id_text"] = "\n".join(
            reference_context + full_text_candidates
        )

        result["amount_text"] = "\n".join(
            amount_context + full_text_candidates
        )

        # A payment document needs payment-related indicators.
        payment_keywords = [
            "payment",
            "transaction",
            "amount paid",
            "amount",
            "paid",
            "payment id",
            "transaction id",
            "receipt",
            "utr",
            "rrn",
            "successful",
            "success",
            "captured",
            "razorpay",
            "upi"
        ]

        text_lower = full_text.lower()

        keyword_hits = sum(
            1 for keyword in payment_keywords
            if keyword in text_lower
        )

        has_reference_label = bool(payment_reference_lines)
        has_amount_label = bool(amount_lines)

        # Payment document must have multiple payment-related indicators.
        result["payment_document"] = (
            keyword_hits >= 2
            and (has_reference_label or has_amount_label)
        )

        result["row_found"] = result["payment_document"]

        log_section("PAYMENT DOCUMENT OCR")

        logger.info(
            "Payment reference labels found: %s",
            len(payment_reference_lines)
        )

        logger.info(
            "Amount labels found: %s",
            len(amount_lines)
        )

        logger.info(
            "Payment-related keyword hits: %s",
            keyword_hits
        )

        logger.info(
            "Payment document detected: %s",
            result["payment_document"]
        )

        logger.info(
            "Reference OCR context:\n%s",
            result["payment_id_text"][:2500]
        )

        logger.info(
            "Amount OCR context:\n%s",
            result["amount_text"][:2500]
        )

        if DEBUG_OCR:

            debug_dir = BASE_DIR / "debug_crops"
            debug_dir.mkdir(parents=True, exist_ok=True)

            original.save(debug_dir / "original_screenshot.png")

            for name, variant in prepared.items():
                variant.save(debug_dir / f"ocr_{name}.png")

            logger.info("Debug images saved in: %s", debug_dir)

        return result

    except pytesseract.TesseractNotFoundError:
        raise RuntimeError(
            "Tesseract OCR not found. Check TESSERACT_PATH."
        )

    except Exception as exc:
        logger.exception("Payment OCR failed.")
        raise RuntimeError(
            f"Payment OCR failed: {safe_error(exc)}"
        )

# ============================================================
# 11. PAYMENT REFERENCE + AMOUNT HELPERS
# ============================================================

def normalize_payment_id(value):
    return re.sub(r"[^A-Z0-9]", "", clean_text(value).upper())


PAYMENT_REFERENCE_LABEL_PATTERN = re.compile(
    r"\b("
    r"payment\s*(?:id|no\.?|number|reference|ref)"
    r"|transaction\s*(?:id|no\.?|number|reference|ref)"
    r"|txn\s*(?:id|no\.?|number|reference|ref)"
    r"|upi\s*(?:transaction\s*)?(?:id|reference|ref)"
    r"|reference\s*(?:no\.?|number|id)"
    r"|utr"
    r"|bank\s*reference"
    r"|rrn"
    r")\b",
    flags=re.IGNORECASE
)

AMOUNT_LABEL_PATTERN = re.compile(
    r"\b("
    r"amount\s*(?:paid|received|credited|debited|transferred|inr|rs)"
    r"|paid\s*amount"
    r"|total\s*(?:amount|paid)"
    r"|transaction\s*(?:amount|value)"
    r"|payment\s*(?:amount|value)"
    r"|net\s*amount"
    r"|gross\s*amount"
    r"|amount"
    r"|paid"
    r"|received"
    r"|credited"
    r"|debited"
    r")\b",
    flags=re.IGNORECASE
)


def extract_amounts(ocr_text):

    amounts = []

    patterns = [
        r"(?:₹|rs\.?|inr)\s*([0-9][0-9,]*(?:\.[0-9]{1,2})?)",
        r"([0-9][0-9,]*(?:\.[0-9]{1,2})?)\s*(?:₹|rs\.?|inr)\b",
        r"\b([0-9]{2,}(?:,[0-9]{2,3})*(?:\.[0-9]{1,2})?)\b",
        r"\b([0-9]{2,}(?:\.[0-9]{1,2}))\b",
        # rupee symbol misread as a letter/symbol glued to the number
        # (Z4779, T4779, ¥4779)
        r"[^\d\s,.]\s?([0-9][0-9,]{2,}(?:\.[0-9]{1,2})?)"
    ]

    for pattern in patterns:
        for match in re.findall(pattern, ocr_text, flags=re.IGNORECASE):
            try:
                value = float(match.replace(",", ""))
                if value not in amounts:
                    amounts.append(value)
            except (ValueError, TypeError):
                continue

    return amounts


def amount_matches(detected, expected):
    """Exact match only. No guessing about leading digits."""
    return abs(detected - expected) <= 0.01


def amount_candidates_near_labels(ocr_lines):

    labelled_amounts = []
    all_amounts = []

    for index, line in enumerate(ocr_lines):

        for amount in extract_amounts(line):
            if amount not in all_amounts:
                all_amounts.append(amount)

        if AMOUNT_LABEL_PATTERN.search(line):

            # Amount may appear on the same line or immediately below it.
            nearby_lines = ocr_lines[index:index + 3]

            for nearby_line in nearby_lines:
                for amount in extract_amounts(nearby_line):
                    if amount not in labelled_amounts:
                        labelled_amounts.append(amount)

    return labelled_amounts, all_amounts


def find_payment_reference_match(expected_payment_id, ocr_text, allow_truncated=False):

    expected = normalize_payment_id(expected_payment_id)
    actual = normalize_payment_id(ocr_text)

    if not expected:
        return "SKIPPED"

    if expected in actual:
        return "MATCH"

    tokens = re.findall(r"[A-Za-z0-9][A-Za-z0-9_-]{5,}", ocr_text)

    # OCR often drops the very last character of a selected/edge cell.
    # Accept only when: customer row was located, exactly one trailing
    # character is missing, and at least 14 leading characters match exactly.
    if allow_truncated and len(expected) > 14:
        for tok in tokens:
            normalized_token = normalize_payment_id(tok)
            if (
                len(normalized_token) == len(expected) - 1
                and len(normalized_token) >= 14
                and expected.startswith(normalized_token)
            ):
                return "MATCH_TRUNCATED"

    best_similarity = 0.0
    best_token = ""

    for tok in tokens:

        normalized_token = normalize_payment_id(tok)

        if not normalized_token:
            continue

        similarity = difflib.SequenceMatcher(
            None, expected, normalized_token
        ).ratio()

        if similarity > best_similarity:
            best_similarity = similarity
            best_token = tok

    if (
        best_similarity >= 0.88
        and abs(len(expected) - len(normalize_payment_id(best_token))) <= 2
    ):
        return "POSSIBLE_OCR_MISMATCH"

    return "NOT_FOUND"


def looks_like_single_leading_digit_merge(detected_amount, expected_amount):

    detected = f"{detected_amount:.2f}"
    expected = f"{expected_amount:.2f}"

    return (
        len(detected) == len(expected) + 1
        and detected.endswith(expected)
        and detected[0].isdigit()
    )


# ============================================================
# 12. SCREENSHOT VERIFICATION
# ============================================================

def verify_screenshot(
    drive_service,
    screenshot_link,
    payment_id,
    subscription_order_value,
    contact_number=""
):

    log_section("PAYMENT SCREENSHOT VERIFICATION")

    result = {
        "errors": [],
        "manual": [],
        "file_id": "",
        "amount": "",
        "screenshot_type": "",
        "ocr_status": "NOT STARTED",
        "ocr_text": ""
    }

    if not clean_text(screenshot_link):

        log_warning("Payment screenshot link is blank.")

        result["manual"].append("PAYMENT SCREENSHOT NOT PROVIDED")
        result["ocr_status"] = "NOT PROVIDED"

        return result

    # --------------------------------------------------------
    # 1. DOWNLOAD SCREENSHOT
    # --------------------------------------------------------

    try:

        log_step("Downloading screenshot from Google Drive...")

        image_buffer, file_id, file_name = download_screenshot(
            drive_service,
            screenshot_link
        )

        result["file_id"] = file_id

        result["screenshot_type"] = (
            Path(file_name).suffix.lower().replace(".", "") or "image"
        )

    except Exception as exc:

        log_failure(f"Screenshot download failed: {safe_error(exc)}")

        result["manual"].append(
            "SCREENSHOT DOWNLOAD FAILED - CHECK DRIVE ACCESS OR FILE LINK"
        )

        result["ocr_status"] = "DOWNLOAD FAILED"

        return result

    # --------------------------------------------------------
    # 2. OCR
    # --------------------------------------------------------

    try:

        ocr_text, ocr_lines = extract_ocr_text(image_buffer)

        # Phone number is deliberately not passed or used.
        dynamic_cells = extract_dynamic_payment_cells(image_buffer)

        targeted_amount_text = dynamic_cells.get("amount_text", "")
        targeted_payment_text = dynamic_cells.get("payment_id_text", "")

        payment_document = dynamic_cells.get(
            "payment_document",
            False
        )

        logger.info(
            "Payment document detected: %s",
            payment_document
        )

        logger.info(
            "Targeted Amount OCR:\n%s",
            targeted_amount_text[:2500]
        )

        logger.info(
            "Targeted Payment ID OCR:\n%s",
            targeted_payment_text[:2500]
        )

        result["ocr_text"] = (
            "========== PAYMENT DOCUMENT CHECK ==========\n"
            + str(payment_document)
            + "\n\n========== TARGETED AMOUNT OCR ==========\n"
            + targeted_amount_text[:1800]
            + "\n\n========== TARGETED PAYMENT ID OCR ==========\n"
            + targeted_payment_text[:1800]
            + "\n\n========== FULL SCREENSHOT OCR ==========\n"
            + ocr_text[:1800]
        )[:6500]

        log_section("FULL SCREENSHOT OCR")

        logger.info(
            "%s",
            ocr_text[:4000] if ocr_text else "No text extracted."
        )

        if ocr_lines:

            logger.info("OCR line-by-line output:")

            for line_number, line in enumerate(ocr_lines, start=1):
                logger.info("  Line %s: %s", line_number, line)

    except Exception as exc:

        log_failure(f"OCR failed: {safe_error(exc)}")

        result["manual"].append(
            "OCR FAILED - SCREENSHOT NEEDS MANUAL REVIEW"
        )

        result["ocr_status"] = "FAILED"

        return result

    result["ocr_status"] = "COMPLETED"

    if not ocr_text.strip():

        result["manual"].append(
            "OCR COULD NOT READ SCREENSHOT - MANUAL REVIEW REQUIRED"
        )

        return result

    # --------------------------------------------------------
    # 3. CHECK WHETHER IT IS A PAYMENT DOCUMENT
    # --------------------------------------------------------

    if not payment_document:

        log_failure(
            "Screenshot does not contain sufficient payment-related information."
        )

        result["errors"].append(
            "UPLOADED SCREENSHOT DOES NOT APPEAR TO BE A PAYMENT DOCUMENT"
        )

        return result

    log_success("Payment-related screenshot detected.")

    # --------------------------------------------------------
    # 4. PAYMENT ID VERIFICATION
    # --------------------------------------------------------

    if clean_text(payment_id):

        log_step("Checking Payment ID / Transaction ID / Reference...")

        # Use full OCR + targeted OCR.
        combined_payment_text = "\n".join([
            targeted_payment_text,
            ocr_text
        ]).strip()

        reference_result = find_payment_reference_match(
            payment_id,
            combined_payment_text,
            allow_truncated=False
        )

        logger.info(
            "Expected Payment ID: %s",
            payment_id
        )

        logger.info(
            "Reference verification result: %s",
            reference_result
        )

        if reference_result == "MATCH":

            log_success("Exact Payment ID found in screenshot.")

        elif reference_result == "POSSIBLE_OCR_MISMATCH":

            log_warning(
                "Payment ID looks similar but exact characters do not match."
            )

            result["manual"].append(
                "PAYMENT ID OCR UNCERTAIN - EXACT MATCH NOT CONFIRMED"
            )

        else:

            log_failure(
                "Exact Payment ID was not found in screenshot."
            )

            result["errors"].append(
                "PAYMENT ID NOT FOUND OR DOES NOT MATCH SCREENSHOT"
            )

    else:

        log_warning("Payment ID is blank in the Google Sheet.")

        result["manual"].append(
            "PAYMENT ID IS BLANK - COULD NOT VERIFY PAYMENT REFERENCE"
        )

    # --------------------------------------------------------
    # 5. AMOUNT VERIFICATION
    # --------------------------------------------------------

    log_step("Checking payment amount...")

    try:

        order_value = float(
            clean_text(subscription_order_value).replace(",", "")
        )

        expected_amount = round(order_value * 1.18, 2)

        logger.info(
            "Subscription Order Value: %s",
            order_value
        )

        logger.info(
            "Expected Amount with 18%% GST: %.2f",
            expected_amount
        )

        # Amounts from the targeted amount context.
        targeted_amounts = extract_amounts(
            targeted_amount_text
        )

        # Amounts associated with amount-related labels in full OCR.
        labelled_amounts, all_amounts = amount_candidates_near_labels(
            ocr_lines
        )

        logger.info(
            "Amounts from targeted OCR: %s",
            targeted_amounts
        )

        logger.info(
            "Amounts near amount labels: %s",
            labelled_amounts
        )

        logger.info(
            "All amounts found in screenshot: %s",
            all_amounts
        )

        def first_exact(candidates):

            for amount in candidates:

                if amount_matches(amount, expected_amount):
                    return amount

            return None

        # Prefer labelled amount, then targeted amount.
        exact_labelled = first_exact(labelled_amounts)
        exact_targeted = first_exact(targeted_amounts)

        # Exact amount in a clearly labelled area is required.
        if exact_labelled is not None:

            result["amount"] = f"{exact_labelled:.2f}"

            log_success(
                f"Amount matched near payment amount label: "
                f"{exact_labelled:.2f}"
            )

        elif exact_targeted is not None:

            result["amount"] = f"{exact_targeted:.2f}"

            log_warning(
                "Expected amount found in targeted OCR, but its label "
                "could not be confirmed."
            )

            result["manual"].append(
                "EXPECTED AMOUNT FOUND BUT AMOUNT LABEL COULD NOT BE CONFIRMED"
            )

        else:

            # Check whether OCR may have merged a rupee symbol
            # with the first digit. Never auto-approve this.
            merged_values = [
                amount
                for amount in (
                    targeted_amounts + labelled_amounts + all_amounts
                )
                if looks_like_single_leading_digit_merge(
                    amount,
                    expected_amount
                )
            ]

            if merged_values:

                result["amount"] = str(merged_values[0])

                log_warning(
                    "Possible extra leading character detected before amount."
                )

                result["manual"].append(
                    "AMOUNT OCR HAS POSSIBLE EXTRA LEADING DIGIT - MANUAL REVIEW"
                )

            elif targeted_amounts or labelled_amounts:

                detected = (
                    targeted_amounts + labelled_amounts
                )[0]

                result["amount"] = str(detected)

                log_failure(
                    f"Amount mismatch. Expected: {expected_amount:.2f}, "
                    f"detected: {detected}"
                )

                result["errors"].append(
                    "SCREENSHOT AMOUNT MISMATCH"
                )

            elif all_amounts:

                log_warning(
                    "Numbers were detected, but no reliable amount "
                    "could be associated with a payment label."
                )

                result["manual"].append(
                    "PAYMENT AMOUNT COULD NOT BE RELIABLY IDENTIFIED"
                )

            else:

                log_warning("No readable payment amount detected.")

                result["manual"].append(
                    "PAYMENT AMOUNT NOT CLEARLY READABLE IN SCREENSHOT"
                )

    except (ValueError, TypeError):

        log_warning("Subscription Order Value is invalid.")

        result["manual"].append(
            "SUBSCRIPTION ORDER VALUE INVALID"
        )

    return result

# ============================================================
# 13. VERIFY ONE ORDER
# ============================================================

def verify_order(sheet_row, drive_service, sheet_row_number):

    log_section(f"ORDER VERIFICATION - SHEET ROW {sheet_row_number}")

    errors = []
    manual = []

    result = {
        "Verification Status": "",
        "Verification Errors": "",
        "Verified Screenshot ID": "",
        "Verified Screenshot Amount": "",
        "Screenshot Type": "",
        "OCR Status": "",
        "OCR Extracted Text": "",
        "Verified At": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    }

    # Order details
    log_section("ORDER DETAILS")

    logger.info("Customer Name: %s", sheet_row.get("Cx Name"))
    logger.info("Contact Number: %s", sheet_row.get("Contact Number"))
    logger.info("Email: %s", sheet_row.get("Email"))
    logger.info("Company Name: %s", sheet_row.get("Company Name"))
    logger.info("Order Date: %s", sheet_row.get("DATE"))
    logger.info("Payment ID: %s", sheet_row.get("Payment ID"))
    logger.info(
        "Subscription Order Value: %s",
        sheet_row.get("Subscription Order Value")
    )

    # Order date
    order_date = parse_order_date(sheet_row.get("DATE"))

    if order_date:
        log_success(f"Order date parsed: {order_date}")
    else:
        log_failure("Order date is invalid or missing.")
        manual.append("INVALID OR MISSING ORDER DATE")

    # LeadSquared
    log_section("LEADSQUARED VERIFICATION")

    lead_id = extract_lead_id(sheet_row.get("Lead Link"))

    if not lead_id:

        log_failure("Lead Link missing or invalid.")
        manual.append("LEAD LINK MISSING OR INVALID")

    else:

        logger.info("Extracted Lead ID: %s", lead_id)

        try:

            lead_details = get_lead_details(lead_id)

            if not lead_details:

                log_failure("LeadSquared lead not found.")
                manual.append("LEADSQUARED LEAD NOT FOUND - CHECK LEAD LINK")

            else:

                log_success("LeadSquared lead matched.")

                (
                    customer_errors,
                    customer_manual,
                    lead_name,
                    lead_phone
                ) = verify_customer(sheet_row, lead_details)

                errors.extend(customer_errors)
                manual.extend(customer_manual)

                if order_date:

                    call_result = verify_call_before_order(lead_id, order_date)

                    errors.extend(call_result["errors"])
                    manual.extend(call_result["manual"])

                    if call_result["passed"]:
                        log_success("Call verification passed.")
                        logger.info(
                            "Matched Call Details: %s",
                            call_result["matched_call"]
                        )

        except Exception as exc:

            log_failure(f"LeadSquared verification failed: {safe_error(exc)}")

            manual.append(
                "LEADSQUARED VERIFICATION FAILED - CHECK LEAD LINK OR API ACCESS"
            )

    # Screenshot verification
    screenshot_result = verify_screenshot(
    drive_service=drive_service,
    screenshot_link=sheet_row.get("Payment Screenshot"),
    payment_id=sheet_row.get("Payment ID"),
    subscription_order_value=sheet_row.get("Subscription Order Value")
)

    errors.extend(screenshot_result["errors"])
    manual.extend(screenshot_result["manual"])

    result["Verified Screenshot ID"] = screenshot_result["file_id"]
    result["Verified Screenshot Amount"] = screenshot_result["amount"]
    result["Screenshot Type"] = screenshot_result["screenshot_type"]
    result["OCR Status"] = screenshot_result["ocr_status"]
    result["OCR Extracted Text"] = screenshot_result["ocr_text"]

    # Final status
    log_section("FINAL VERIFICATION RESULT")

    if errors:
        status = "ERROR"
    elif manual:
        status = "MANUAL REVIEW"
    else:
        status = "VERIFIED"

    result["Verification Status"] = status

    all_messages = errors + manual

    result["Verification Errors"] = (
        " | ".join(all_messages) if all_messages else "No issues found"
    )

    logger.info("FINAL STATUS: %s", status)

    if errors:
        logger.error("ERRORS:")
        for item in errors:
            logger.error("  - %s", item)

    if manual:
        logger.warning("MANUAL REVIEW ITEMS:")
        for item in manual:
            logger.warning("  - %s", item)

    if not all_messages:
        log_success("All verification checks passed.")

    return result


# ============================================================
# 14. GOOGLE SHEETS UPDATE
# ============================================================

OUTPUT_COLUMNS = [
    "Verification Status",
    "Verification Errors",
    "Verified Screenshot ID",
    "Verified Screenshot Amount",
    "Screenshot Type",
    "OCR Status",
    "OCR Extracted Text",
    "Verified At"
]


def update_sheet_row(worksheet, row_number, result, header_map):

    log_step(f"Updating Google Sheet row {row_number}...")

    updates = []

    for column_name in OUTPUT_COLUMNS:

        column_number = header_map.get(column_name)

        if not column_number:
            log_warning(f"Output column missing: {column_name}")
            continue

        updates.append({
            "range": gspread.utils.rowcol_to_a1(row_number, column_number),
            "values": [[result.get(column_name, "")]]
        })

    if updates:

        worksheet.batch_update(updates, value_input_option="USER_ENTERED")

        log_success(f"Google Sheet row {row_number} updated.")


# ============================================================
# 15. MAIN EXECUTION
# ============================================================

def main():

    log_section("ORDER VERIFICATION AUTOMATION")

    logger.info("Project Directory: %s", BASE_DIR)
    logger.info("Dry Run: %s", DRY_RUN)
    logger.info("Maximum Orders: %s", MAX_ORDERS)
    logger.info("Call Threshold: > %s seconds", CALL_THRESHOLD_SECONDS)
    logger.info("Duration Unit: %s", LEADSQUARED_DURATION_UNIT)
    logger.info("Call Event Codes: %s", CALL_EVENT_CODES)

    if not CALL_EVENT_CODES:
        raise RuntimeError("CALL_EVENT_CODES is empty in .env")

    if LEADSQUARED_DURATION_UNIT not in ("seconds", "minutes", "unknown"):
        raise RuntimeError(
            "LEADSQUARED_DURATION_UNIT must be seconds, minutes, or unknown."
        )

    # Google connections
    worksheet, drive_service = connect_google_services()

    # Read Google Sheet
    log_section("READING GOOGLE SHEET")

    all_values = worksheet.get_all_values()

    if not all_values:
        raise RuntimeError("Google Sheet is empty.")

    headers = [clean_text(header) for header in all_values[0]]

    header_map = {
        header: index + 1
        for index, header in enumerate(headers)
        if header
    }

    logger.info("Total sheet columns: %s", len(headers))

    rows = all_values[1:]

    logger.info("Total data rows: %s", len(rows))

    required_columns = [
        "Cx Name",
        "Contact Number",
        "Payment Screenshot",
        "Lead Link",
        "DATE",
        "Payment ID",
        "Subscription Order Value"
    ]

    missing_columns = [c for c in required_columns if c not in header_map]

    if missing_columns:
        raise RuntimeError(
            "Missing required sheet columns: " + ", ".join(missing_columns)
        )

    missing_output_columns = [c for c in OUTPUT_COLUMNS if c not in header_map]

    if missing_output_columns:
        raise RuntimeError(
            "Add these output columns to your Google Sheet: "
            + ", ".join(missing_output_columns)
        )

    log_success("All required sheet columns found.")

    # Process orders
    processed = 0
    skipped = 0

    for index, values in enumerate(rows, start=2):

        if processed >= MAX_ORDERS:
            break

        sheet_row = {}

        for column_name, column_number in header_map.items():
            position = column_number - 1
            sheet_row[column_name] = (
                values[position] if position < len(values) else ""
            )

        # Skip blank rows
        if not any(clean_text(value) for value in sheet_row.values()):
            logger.info("Skipping row %s: completely blank.", index)
            skipped += 1
            continue

        # Skip missing Lead Link
        if not clean_text(sheet_row.get("Lead Link")):
            log_warning(f"Skipping row {index}: Lead Link is blank.")
            skipped += 1
            continue

        # Verify order
        result = verify_order(sheet_row, drive_service, index)

        # Dry run or update
        if DRY_RUN:

            log_warning(f"DRY RUN: Row {index} NOT updated in Google Sheets.")

        else:

            try:
                update_sheet_row(worksheet, index, result, header_map)

            except Exception as exc:
                log_failure(
                    f"Sheet update failed for row {index}: {safe_error(exc)}"
                )

        processed += 1

    # Execution summary
    log_section("EXECUTION SUMMARY")

    logger.info("Orders Processed: %s", processed)
    logger.info("Rows Skipped: %s", skipped)
    logger.info("Dry Run: %s", DRY_RUN)

    if DRY_RUN:
        log_warning("No verification results were written to Google Sheets.")

    log_success("Automation execution completed.")


# ============================================================
# 16. RUN
# ============================================================

if __name__ == "__main__":

    try:
        main()

    except KeyboardInterrupt:
        logger.warning("Automation stopped manually by user.")

    except Exception as exc:
        log_section("FATAL ERROR")
        logger.error("%s", safe_error(exc))
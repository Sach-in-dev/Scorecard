"""
Scorecard PDF Downloader - Production-Ready FastAPI Application.

Automates downloading scorecard PDFs from https://iiiexams.org/Candidates/Scorecard
using Playwright browser automation. Processes CSV files containing candidate data
and downloads PDFs sequentially with comprehensive error handling and logging.

Author: Scorecard Automation Tool
Version: 1.0.0
"""

import asyncio
import csv
import io
import logging
import os
import re
import shutil
import sys
import tempfile
import time
import uuid
from datetime import datetime, timedelta
from enum import Enum
from pathlib import Path
from typing import Any, Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import pandas as pd
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field, field_validator
from playwright.async_api import async_playwright, Browser, Page, Download

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
APP_NAME = "Scorecard PDF Downloader"
APP_VERSION = "1.0.0"
SCORECARD_URL = "https://iiiexams.org/Candidates/Scorecard"
MAX_CSV_SIZE_MB = 10
MAX_CSV_ROWS = 5000
ALLOWED_EXTENSIONS = {".csv"}
DOWNLOAD_TIMEOUT_MS = 60_000  # 60 seconds per download
PAGE_LOAD_TIMEOUT_MS = 30_000
NAVIGATION_TIMEOUT_MS = 30_000

# Month abbreviation map for date formatting
MONTH_ABBR = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr",
    5: "May", 6: "Jun", 7: "Jul", 8: "Aug",
    9: "Sep", 10: "Oct", 11: "Nov", 12: "Dec",
}

# ---------------------------------------------------------------------------
# Logging Configuration
# ---------------------------------------------------------------------------
LOG_FORMAT = "[%(asctime)s] %(levelname)-8s %(message)s"
DATE_FORMAT = "%Y-%m-%d %H:%M:%S"

logger = logging.getLogger("scorecard_downloader")
logger.setLevel(logging.DEBUG)

# Console handler
console_handler = logging.StreamHandler(sys.stdout)
console_handler.setLevel(logging.INFO)
console_handler.setFormatter(logging.Formatter(LOG_FORMAT, datefmt=DATE_FORMAT))
logger.addHandler(console_handler)

# File handler — logs to Desktop/Scorecards/app.log
_desktop = Path.home() / "Desktop"
_log_dir = _desktop / "Scorecards"
_log_dir.mkdir(parents=True, exist_ok=True)
file_handler = logging.FileHandler(_log_dir / "app.log", encoding="utf-8")
file_handler.setLevel(logging.DEBUG)
file_handler.setFormatter(logging.Formatter(LOG_FORMAT, datefmt=DATE_FORMAT))
logger.addHandler(file_handler)


# ---------------------------------------------------------------------------
# Pydantic Models
# ---------------------------------------------------------------------------
class ProcessingStatus(str, Enum):
    """Enumeration of processing states."""

    IDLE = "idle"
    UPLOADING = "uploading"
    VALIDATING = "validating"
    PROCESSING = "processing"
    COMPLETED = "completed"
    FAILED = "failed"
    CANCELLED = "cancelled"


class CandidateRecord(BaseModel):
    """Validated candidate record from CSV."""

    roll_number: str = Field(..., min_length=1, max_length=100)
    date_of_birth: str = Field(..., min_length=1, max_length=20)
    exam_date: str = Field(..., min_length=1, max_length=20)

    @field_validator("roll_number")
    @classmethod
    def validate_roll_number(cls, v: str) -> str:
        """Sanitize roll number — alphanumeric only."""
        sanitized = re.sub(r"[^\w\-]", "", v.strip())
        if not sanitized:
            raise ValueError("Roll number is empty after sanitization.")
        return sanitized

    @field_validator("date_of_birth", "exam_date")
    @classmethod
    def validate_date_field(cls, v: str) -> str:
        """Ensure the date string is non-empty after stripping."""
        cleaned = v.strip()
        if not cleaned:
            raise ValueError("Date field cannot be empty.")
        return cleaned


class ProgressResponse(BaseModel):
    """Live progress data returned to the frontend."""

    status: ProcessingStatus
    total_records: int = 0
    current_record: int = 0
    current_roll_number: str = ""
    success_count: int = 0
    failed_count: int = 0
    percentage: float = 0.0
    message: str = ""
    start_time: Optional[str] = None
    elapsed_seconds: float = 0.0
    download_folder: str = ""


class UploadResponse(BaseModel):
    """Response after CSV upload and validation."""

    success: bool
    message: str
    total_records: int = 0
    columns_found: list[str] = []
    session_id: str = ""


class LogEntry(BaseModel):
    """Single log entry for the UI."""

    timestamp: str
    level: str
    message: str


# ---------------------------------------------------------------------------
# In-Memory Log Handler (for /logs endpoint)
# ---------------------------------------------------------------------------
class InMemoryLogHandler(logging.Handler):
    """Stores log records in memory for the /logs API endpoint."""

    def __init__(self, max_entries: int = 2000) -> None:
        super().__init__()
        self.entries: list[dict[str, str]] = []
        self.max_entries = max_entries

    def emit(self, record: logging.LogRecord) -> None:
        entry = {
            "timestamp": datetime.fromtimestamp(record.created).strftime(DATE_FORMAT),
            "level": record.levelname,
            "message": self.format(record),
        }
        self.entries.append(entry)
        if len(self.entries) > self.max_entries:
            self.entries = self.entries[-self.max_entries:]

    def get_entries(self) -> list[dict[str, str]]:
        return list(self.entries)

    def clear(self) -> None:
        self.entries.clear()


memory_handler = InMemoryLogHandler()
memory_handler.setLevel(logging.DEBUG)
memory_handler.setFormatter(logging.Formatter("%(message)s"))
logger.addHandler(memory_handler)


# ---------------------------------------------------------------------------
# Application State
# ---------------------------------------------------------------------------
class AppState:
    """Centralised mutable state for the running application."""

    def __init__(self) -> None:
        self.reset()

    def reset(self) -> None:
        """Reset all state to defaults."""
        self.status: ProcessingStatus = ProcessingStatus.IDLE
        self.records: list[dict[str, str]] = []
        self.session_id: str = ""
        self.total_records: int = 0
        self.current_record: int = 0
        self.current_roll_number: str = ""
        self.success_count: int = 0
        self.failed_count: int = 0
        self.message: str = "Ready"
        self.start_time: Optional[datetime] = None
        self.end_time: Optional[datetime] = None
        self.processing: bool = False
        self.failed_records: list[dict[str, str]] = []
        self.all_results: list[dict[str, str]] = []  # Track every record's result
        self.report_path: str = ""  # Path to generated Excel report
        self.download_folder: str = str(_desktop / "Scorecards")


state = AppState()


# ---------------------------------------------------------------------------
# Utility Functions
# ---------------------------------------------------------------------------
def sanitize_filename(name: str) -> str:
    """
    Sanitize a filename to prevent path traversal and invalid characters.

    Args:
        name: Raw filename string.

    Returns:
        A safe filename string.
    """
    # Remove path separators and dangerous characters
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", name)
    safe = safe.strip(". ")
    if not safe:
        safe = "unnamed"
    # Prevent path traversal
    safe = os.path.basename(safe)
    return safe


def parse_date_flexible(date_str: str) -> Optional[datetime]:
    """
    Parse a date string in multiple common formats.

    Supported formats:
        DD/MM/YYYY, DD-MM-YYYY, DD-Mon-YYYY, YYYY-MM-DD,
        DD/MM/YY, DD-MM-YY, MM/DD/YYYY

    Args:
        date_str: Raw date string from CSV.

    Returns:
        Parsed datetime object or None if parsing fails.
    """
    date_str = date_str.strip()
    formats = [
        "%d/%m/%Y",    # 25/01/1967
        "%d-%m-%Y",    # 25-01-1967
        "%d-%b-%Y",    # 25-Jan-1967
        "%Y-%m-%d",    # 1967-01-25
        "%d/%m/%y",    # 25/01/67
        "%d-%m-%y",    # 25-01-67
        "%m/%d/%Y",    # 01/25/1967
        "%d.%m.%Y",    # 25.01.1967
    ]
    for fmt in formats:
        try:
            return datetime.strptime(date_str, fmt)
        except ValueError:
            continue
    return None


def format_date_for_website(dt: datetime) -> str:
    """
    Format a datetime into the website's expected format: DD-Mon-YYYY.

    Example: 25-Jan-1967

    Args:
        dt: Parsed datetime object.

    Returns:
        Formatted date string.
    """
    day = str(dt.day).zfill(2)
    month = MONTH_ABBR[dt.month]
    year = dt.year
    return f"{day}-{month}-{year}"


def validate_csv_content(content: bytes) -> tuple[bool, str, list[dict[str, str]], list[str]]:
    """
    Validate uploaded CSV content.

    Checks:
        - File is valid CSV
        - Required columns exist
        - At least one data row
        - Row count within limits

    Args:
        content: Raw bytes of the CSV file.

    Returns:
        Tuple of (is_valid, message, records, columns_found).
    """
    try:
        text = content.decode("utf-8-sig")  # Handle BOM
    except UnicodeDecodeError:
        try:
            text = content.decode("latin-1")
        except UnicodeDecodeError:
            return False, "Unable to decode file. Please use UTF-8 encoding.", [], []

    try:
        df = pd.read_csv(io.StringIO(text), dtype=str, keep_default_na=False)
    except Exception as exc:
        return False, f"Failed to parse CSV: {exc}", [], []

    if df.empty:
        return False, "CSV file is empty.", [], []

    # Normalize column names
    df.columns = [col.strip().lower().replace(" ", "_") for col in df.columns]
    columns_found = list(df.columns)

    # Map expected columns to possible CSV header names
    column_map: dict[str, list[str]] = {
        "roll_number": [
            "roll_number", "rollnumber", "roll_no", "rollno",
            "urn", "urnnumber", "urn_number", "registration_number",
            "reg_no", "regno", "candidate_id",
        ],
        "date_of_birth": [
            "date_of_birth", "dateofbirth", "dob", "birth_date",
            "birthdate", "date_birth",
        ],
        "exam_date": [
            "exam_date", "examdate", "exam_dt", "examination_date",
            "test_date", "testdate",
        ],
    }

    resolved: dict[str, str] = {}
    for field, aliases in column_map.items():
        for alias in aliases:
            if alias in df.columns:
                resolved[field] = alias
                break

    missing = [k for k in column_map if k not in resolved]
    if missing:
        return (
            False,
            f"Missing required columns: {', '.join(missing)}. "
            f"Found columns: {', '.join(columns_found)}",
            [],
            columns_found,
        )

    if len(df) > MAX_CSV_ROWS:
        return (
            False,
            f"CSV exceeds maximum row limit of {MAX_CSV_ROWS}. Found {len(df)} rows.",
            [],
            columns_found,
        )

    # Build clean records
    records: list[dict[str, str]] = []
    for idx, row in df.iterrows():
        roll = str(row[resolved["roll_number"]]).strip()
        dob = str(row[resolved["date_of_birth"]]).strip()
        exam = str(row[resolved["exam_date"]]).strip()

        if not roll:
            logger.warning("Row %d: Empty roll number — skipping.", idx + 2)
            continue

        records.append({
            "roll_number": roll,
            "date_of_birth": dob,
            "exam_date": exam,
        })

    if not records:
        return False, "No valid records found in CSV.", [], columns_found

    return True, f"Validated {len(records)} records successfully.", records, columns_found


# ---------------------------------------------------------------------------
# Playwright Automation
# ---------------------------------------------------------------------------
async def download_single_scorecard(
    page: Page,
    roll_number: str,
    dob_str: str,
    exam_date_str: str,
    download_dir: Path,
) -> tuple[bool, str]:
    """
    Download a single scorecard PDF using Playwright.

    Steps:
        1. Navigate to the scorecard page.
        2. Fill the URN field.
        3. Set Date of Birth via JavaScript (jQuery UI datepicker).
        4. Set Exam Date via JavaScript (jQuery UI datepicker).
        5. Click Download and wait for PDF.
        6. Rename the downloaded file.

    Args:
        page: Playwright page instance.
        roll_number: Candidate's roll/URN number.
        dob_str: Date of birth string from CSV.
        exam_date_str: Exam date string from CSV.
        download_dir: Directory to save the PDF.

    Returns:
        Tuple of (success, message).
    """
    try:
        # Parse dates
        dob_dt = parse_date_flexible(dob_str)
        if not dob_dt:
            return False, f"Invalid date of birth format: '{dob_str}'"

        exam_dt = parse_date_flexible(exam_date_str)
        if not exam_dt:
            return False, f"Invalid exam date format: '{exam_date_str}'"

        dob_formatted = format_date_for_website(dob_dt)
        exam_formatted = format_date_for_website(exam_dt)

        logger.info(
            "Processing: Roll=%s, DOB=%s, ExamDate=%s",
            roll_number, dob_formatted, exam_formatted,
        )

        # Navigate to the scorecard page
        await page.goto(SCORECARD_URL, wait_until="networkidle", timeout=PAGE_LOAD_TIMEOUT_MS)
        await page.wait_for_timeout(1500)

        # --- Fill URN ---
        # Try multiple selectors to find the URN input
        urn_selectors = [
            "#txtURN",
            "input[name='txtURN']",
            "input[placeholder*='URN']",
            "input[placeholder*='Roll']",
            "#ContentPlaceHolder1_txtURN",
        ]
        urn_filled = False
        for selector in urn_selectors:
            try:
                el = page.locator(selector)
                if await el.count() > 0:
                    await el.first.click()
                    await el.first.fill("")
                    await el.first.fill(roll_number)
                    urn_filled = True
                    logger.debug("URN filled using selector: %s", selector)
                    break
            except Exception:
                continue

        if not urn_filled:
            # Fallback: find input near "URN" label text
            try:
                await page.evaluate("""() => {
                    const labels = document.querySelectorAll('label, span, td, th');
                    for (const label of labels) {
                        if (label.textContent.includes('URN')) {
                            const parent = label.closest('td') || label.closest('div') || label.parentElement;
                            const input = parent.querySelector('input[type="text"]') ||
                                          parent.nextElementSibling?.querySelector('input[type="text"]');
                            if (input) {
                                input.value = '';
                                input.focus();
                                return;
                            }
                        }
                    }
                }""")
                await page.keyboard.type(roll_number)
                urn_filled = True
                logger.debug("URN filled using label-based fallback.")
            except Exception as exc:
                logger.warning("URN label fallback failed: %s", exc)

        if not urn_filled:
            # Last resort: fill the first visible text input in the scorecard form
            try:
                inputs = page.locator(
                    "input[type='text']:not([style*='display:none']):not([style*='display: none'])"
                )
                count = await inputs.count()
                if count > 0:
                    await inputs.first.click()
                    await inputs.first.fill(roll_number)
                    urn_filled = True
                    logger.debug("URN filled using first-visible-input fallback.")
            except Exception as exc:
                logger.warning("First-input fallback failed: %s", exc)

        if not urn_filled:
            return False, "Could not find URN input field on the page."

        await page.wait_for_timeout(500)

        # --- Set Date of Birth via JavaScript ---
        # jQuery UI datepicker: set value and trigger change
        dob_set = await _set_datepicker_field(
            page,
            field_name="DOB",
            selectors=["#txtDOB", "#ContentPlaceHolder1_txtDOB",
                        "input[name='txtDOB']", "input[name*='DOB']"],
            label_text="Date of birth",
            formatted_date=dob_formatted,
            dt=dob_dt,
        )
        if not dob_set:
            return False, "Could not set Date of Birth field."

        await page.wait_for_timeout(500)

        # --- Set Exam Date via JavaScript ---
        exam_set = await _set_datepicker_field(
            page,
            field_name="ExamDate",
            selectors=["#txtExamDate", "#ContentPlaceHolder1_txtExamDate",
                        "input[name='txtExamDate']", "input[name*='Exam']",
                        "input[name*='exam']"],
            label_text="Exam Date",
            formatted_date=exam_formatted,
            dt=exam_dt,
        )
        if not exam_set:
            return False, "Could not set Exam Date field."

        await page.wait_for_timeout(500)

        # Close any open datepicker before clicking download
        await page.evaluate("""() => {
            try {
                if (typeof jQuery !== 'undefined' && jQuery.datepicker) {
                    jQuery('.hasDatepicker').datepicker('hide');
                }
            } catch(e) {}
        }""")
        await page.wait_for_timeout(300)

        # --- Click Download button ---
        async with page.expect_download(timeout=DOWNLOAD_TIMEOUT_MS) as download_info:
            download_clicked = False
            download_selectors = [
                "#btnDownload",
                "#ContentPlaceHolder1_btnDownload",
                "input[value='Download']",
                "button:has-text('Download')",
                "input[type='submit'][value='Download']",
                "input[type='button'][value='Download']",
                "a:has-text('Download')",
            ]
            for selector in download_selectors:
                try:
                    btn = page.locator(selector)
                    if await btn.count() > 0:
                        await btn.first.click()
                        download_clicked = True
                        logger.debug("Download button clicked: %s", selector)
                        break
                except Exception:
                    continue

            if not download_clicked:
                # Fallback: find any clickable element with "Download" text
                try:
                    await page.evaluate("""() => {
                        const elements = document.querySelectorAll(
                            'input[type="submit"], input[type="button"], button, a.btn'
                        );
                        for (const el of elements) {
                            const text = el.value || el.textContent || '';
                            if (text.trim().toLowerCase() === 'download') {
                                el.click();
                                return true;
                            }
                        }
                        return false;
                    }""")
                    download_clicked = True
                except Exception as exc:
                    logger.warning("Download button JS fallback failed: %s", exc)

            if not download_clicked:
                return False, "Could not find or click the Download button."

        download: Download = await download_info.value

        # Wait for download to finish
        download_path = await download.path()
        if not download_path:
            failure = await download.failure()
            return False, f"Download failed: {failure or 'Unknown error'}"

        # Save with sanitized filename
        safe_name = sanitize_filename(roll_number)
        target_path = download_dir / f"{safe_name}.pdf"

        await download.save_as(str(target_path))
        logger.info("Saved PDF: %s", target_path)

        return True, f"Successfully downloaded {safe_name}.pdf"

    except TimeoutError:
        return False, "Operation timed out — the website may be slow or unresponsive."
    except Exception as exc:
        return False, f"Unexpected error: {type(exc).__name__}: {exc}"


async def _set_datepicker_field(
    page: Page,
    field_name: str,
    selectors: list[str],
    label_text: str,
    formatted_date: str,
    dt: datetime,
) -> bool:
    """
    Set a jQuery UI datepicker field using multiple strategies.

    Strategy 1: Direct JavaScript — set value + trigger change event.
    Strategy 2: jQuery datepicker API — setDate method.
    Strategy 3: Clear field and type the date string.
    Strategy 4: Label-based fallback.

    Args:
        page: Playwright page instance.
        field_name: Human-readable name for logging.
        selectors: List of CSS selectors to try.
        label_text: Text near the label (for fallback).
        formatted_date: Date formatted as DD-Mon-YYYY.
        dt: Parsed datetime object.

    Returns:
        True if the field was set successfully.
    """
    # Strategy 1 & 2: Try each selector with JS
    for selector in selectors:
        try:
            count = await page.locator(selector).count()
            if count == 0:
                continue

            # Try jQuery datepicker API first
            result = await page.evaluate(f"""(args) => {{
                const el = document.querySelector(args.selector);
                if (!el) return false;

                // Clear existing value
                el.value = '';

                // Try jQuery datepicker API
                try {{
                    if (typeof jQuery !== 'undefined') {{
                        const $el = jQuery(el);
                        if ($el.hasClass('hasDatepicker') || $el.data('datepicker')) {{
                            $el.datepicker('setDate',
                                new Date(args.year, args.month - 1, args.day));
                            $el.trigger('change');
                            return true;
                        }}
                    }}
                }} catch(e) {{}}

                // Fallback: direct value set
                el.value = args.formatted;
                el.dispatchEvent(new Event('change', {{ bubbles: true }}));
                el.dispatchEvent(new Event('input', {{ bubbles: true }}));
                el.dispatchEvent(new Event('blur', {{ bubbles: true }}));
                return true;
            }}""", {
                "selector": selector,
                "formatted": formatted_date,
                "year": dt.year,
                "month": dt.month,
                "day": dt.day,
            })

            if result:
                logger.debug("%s set via JS with selector: %s", field_name, selector)
                return True
        except Exception as exc:
            logger.debug("Selector %s failed for %s: %s", selector, field_name, exc)
            continue

    # Strategy 3: Type into the field
    for selector in selectors:
        try:
            el = page.locator(selector)
            if await el.count() > 0:
                await el.first.click(click_count=3)  # Select all
                await page.keyboard.press("Backspace")
                await page.keyboard.type(formatted_date, delay=50)
                await page.keyboard.press("Escape")  # Close datepicker popup
                await page.keyboard.press("Tab")
                logger.debug("%s typed with selector: %s", field_name, selector)
                return True
        except Exception:
            continue

    # Strategy 4: Label-based fallback
    try:
        result = await page.evaluate(f"""(args) => {{
            const cells = document.querySelectorAll('td, th, label, span, div');
            for (const cell of cells) {{
                const text = cell.textContent.trim();
                if (text.includes(args.label)) {{
                    const parent = cell.closest('tr') || cell.closest('div') || cell.parentElement;
                    if (!parent) continue;
                    const inputs = parent.querySelectorAll('input[type="text"], input.hasDatepicker');
                    for (const input of inputs) {{
                        input.value = args.formatted;
                        input.dispatchEvent(new Event('change', {{ bubbles: true }}));
                        input.dispatchEvent(new Event('blur', {{ bubbles: true }}));
                        return true;
                    }}
                }}
            }}
            return false;
        }}""", {
            "label": label_text,
            "formatted": formatted_date,
        })

        if result:
            logger.debug("%s set via label fallback.", field_name)
            return True
    except Exception as exc:
        logger.debug("Label fallback failed for %s: %s", field_name, exc)

    logger.error("All strategies failed for %s.", field_name)
    return False


# ---------------------------------------------------------------------------
# Excel Report Generator
# ---------------------------------------------------------------------------
def generate_excel_report(
    results: list[dict[str, str]],
    download_dir: Path,
    total: int,
    success: int,
    failed: int,
    elapsed: float,
    start_time: Optional[datetime],
    end_time: Optional[datetime],
    session_id: str,
) -> Path:
    """
    Generate a styled Excel report with processing results.

    Creates two sheets:
        1. Summary — Overall statistics and metadata.
        2. Detailed Results — Per-record status with color coding.

    Args:
        results: List of per-record result dicts.
        download_dir: Folder where PDFs were saved.
        total: Total records processed.
        success: Number of successful downloads.
        failed: Number of failed downloads.
        elapsed: Total elapsed time in seconds.
        start_time: Processing start timestamp.
        end_time: Processing end timestamp.
        session_id: Session identifier.

    Returns:
        Path to the generated Excel file.
    """
    wb = Workbook()

    # ----- Styles -----
    header_font = Font(name="Calibri", bold=True, size=12, color="FFFFFF")
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    title_font = Font(name="Calibri", bold=True, size=16, color="2F5496")
    subtitle_font = Font(name="Calibri", bold=True, size=11, color="333333")
    normal_font = Font(name="Calibri", size=11)
    bold_font = Font(name="Calibri", bold=True, size=11)

    success_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    failed_fill = PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid")
    summary_label_fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
    alt_row_fill = PatternFill(start_color="F5F5F5", end_color="F5F5F5", fill_type="solid")

    success_font = Font(name="Calibri", bold=True, size=11, color="2E7D32")
    failed_font = Font(name="Calibri", bold=True, size=11, color="C62828")

    thin_border = Border(
        left=Side(style="thin", color="CCCCCC"),
        right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC"),
    )

    center_align = Alignment(horizontal="center", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # =====================================================================
    # Sheet 1: Summary
    # =====================================================================
    ws_summary = wb.active
    ws_summary.title = "Summary"
    ws_summary.sheet_properties.tabColor = "2F5496"

    # Title
    ws_summary.merge_cells("A1:C1")
    cell = ws_summary["A1"]
    cell.value = "📊 Scorecard Download Report"
    cell.font = title_font
    cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_summary.row_dimensions[1].height = 40

    # Subtitle — generated timestamp
    ws_summary.merge_cells("A2:C2")
    cell = ws_summary["A2"]
    cell.value = f"Generated on {datetime.now().strftime('%d-%b-%Y at %I:%M %p')}"
    cell.font = Font(name="Calibri", size=10, color="666666", italic=True)
    cell.alignment = Alignment(horizontal="center")
    ws_summary.row_dimensions[2].height = 22

    # Summary data rows
    summary_data = [
        ("Session ID", session_id),
        ("Total Records", str(total)),
        ("Successful Downloads", str(success)),
        ("Failed Downloads", str(failed)),
        (
            "Success Rate",
            f"{(success / total * 100):.1f}%" if total > 0 else "N/A",
        ),
        (
            "Start Time",
            start_time.strftime("%d-%b-%Y %I:%M:%S %p") if start_time else "N/A",
        ),
        (
            "End Time",
            end_time.strftime("%d-%b-%Y %I:%M:%S %p") if end_time else "N/A",
        ),
        ("Total Time", _format_elapsed(elapsed)),
        ("Download Folder", str(download_dir)),
    ]

    start_row = 4
    for i, (label, value) in enumerate(summary_data):
        row = start_row + i
        ws_summary.row_dimensions[row].height = 28

        label_cell = ws_summary.cell(row=row, column=1, value=label)
        label_cell.font = bold_font
        label_cell.fill = summary_label_fill
        label_cell.border = thin_border
        label_cell.alignment = Alignment(horizontal="right", vertical="center")

        value_cell = ws_summary.cell(row=row, column=2, value=value)
        value_cell.font = normal_font
        value_cell.border = thin_border
        value_cell.alignment = left_align

        # Color code success/failed values
        if label == "Successful Downloads":
            value_cell.font = success_font
            value_cell.fill = success_fill
        elif label == "Failed Downloads" and failed > 0:
            value_cell.font = failed_font
            value_cell.fill = failed_fill

    # Column widths for Summary
    ws_summary.column_dimensions["A"].width = 28
    ws_summary.column_dimensions["B"].width = 50
    ws_summary.column_dimensions["C"].width = 5

    # =====================================================================
    # Sheet 2: Detailed Results
    # =====================================================================
    ws_details = wb.create_sheet("Detailed Results")
    ws_details.sheet_properties.tabColor = "548235"

    # Headers
    detail_headers = [
        "Sr. No.",
        "Roll Number",
        "Date of Birth",
        "Exam Date",
        "Status",
        "Reason / Details",
        "Processed At",
    ]

    ws_details.row_dimensions[1].height = 32
    for col_idx, header_text in enumerate(detail_headers, start=1):
        cell = ws_details.cell(row=1, column=col_idx, value=header_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    # Data rows
    for row_idx, result in enumerate(results, start=2):
        ws_details.row_dimensions[row_idx].height = 26
        is_success = result.get("status", "") == "SUCCESS"

        row_data = [
            result.get("sr_no", ""),
            result.get("roll_number", ""),
            result.get("date_of_birth", ""),
            result.get("exam_date", ""),
            result.get("status", ""),
            result.get("reason", ""),
            result.get("timestamp", ""),
        ]

        row_fill = success_fill if is_success else failed_fill

        for col_idx, value in enumerate(row_data, start=1):
            cell = ws_details.cell(row=row_idx, column=col_idx, value=value)
            cell.font = normal_font
            cell.border = thin_border
            cell.fill = row_fill
            cell.alignment = center_align if col_idx != 6 else left_align

            # Style the status column
            if col_idx == 5:
                cell.font = success_font if is_success else failed_font
                cell.alignment = center_align

    # Auto-fit column widths for details
    detail_col_widths = [10, 22, 16, 16, 12, 55, 22]
    for i, width in enumerate(detail_col_widths, start=1):
        ws_details.column_dimensions[get_column_letter(i)].width = width

    # Freeze the header row
    ws_details.freeze_panes = "A2"

    # Auto-filter
    ws_details.auto_filter.ref = f"A1:G{len(results) + 1}"

    # ----- Save -----
    timestamp_str = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"Scorecard_Report_{timestamp_str}.xlsx"
    report_path = download_dir / filename
    wb.save(str(report_path))
    wb.close()

    return report_path


def _format_elapsed(seconds: float) -> str:
    """Format elapsed seconds into a human-readable string."""
    if seconds < 60:
        return f"{seconds:.1f} seconds"
    minutes = int(seconds // 60)
    secs = int(seconds % 60)
    if minutes < 60:
        return f"{minutes}m {secs}s"
    hours = minutes // 60
    mins = minutes % 60
    return f"{hours}h {mins}m {secs}s"


async def process_all_records(records: list[dict[str, str]]) -> None:
    """
    Process all candidate records sequentially.

    Opens a single browser instance and iterates through each record,
    downloading scorecards one at a time.

    Args:
        records: List of candidate record dicts.
    """
    state.status = ProcessingStatus.PROCESSING
    state.start_time = datetime.now()
    state.message = "Initializing browser..."
    state.processing = True

    # Create a unique session folder for this bulk upload
    base_dir = Path(state.download_folder)
    session_name = f"bulk_{state.start_time.strftime('%Y%m%d_%H%M%S')}"
    download_dir = base_dir / session_name
    download_dir.mkdir(parents=True, exist_ok=True)
    state.download_folder = str(download_dir)

    logger.info("=" * 60)
    logger.info("PROCESSING STARTED")
    logger.info("Total records: %d", len(records))
    logger.info("Download folder: %s", download_dir)
    logger.info("Start time: %s", state.start_time.strftime(DATE_FORMAT))
    logger.info("=" * 60)

    browser: Optional[Browser] = None
    pw = None

    try:
        pw = await async_playwright().start()
        browser = await pw.chromium.launch(
            headless=True,
            args=[
                "--disable-blink-features=AutomationControlled",
                "--no-sandbox",
                "--disable-dev-shm-usage",
            ],
        )

        context = await browser.new_context(
            accept_downloads=True,
            viewport={"width": 1280, "height": 720},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
        )
        context.set_default_timeout(NAVIGATION_TIMEOUT_MS)

        page = await context.new_page()

        for idx, record in enumerate(records, start=1):
            if not state.processing:
                state.message = "Processing cancelled by user."
                state.status = ProcessingStatus.CANCELLED
                logger.warning("Processing cancelled at record %d.", idx)
                break

            roll = record["roll_number"]
            dob = record["date_of_birth"]
            exam = record["exam_date"]

            state.current_record = idx
            state.current_roll_number = roll
            state.message = f"Processing record {idx}/{len(records)}: {roll}"
            state.percentage = round((idx - 1) / len(records) * 100, 1)

            logger.info("-" * 40)
            logger.info("Record %d/%d — Roll: %s", idx, len(records), roll)

            try:
                # Validate record with Pydantic
                validated = CandidateRecord(
                    roll_number=roll,
                    date_of_birth=dob,
                    exam_date=exam,
                )

                success, msg = await download_single_scorecard(
                    page=page,
                    roll_number=validated.roll_number,
                    dob_str=validated.date_of_birth,
                    exam_date_str=validated.exam_date,
                    download_dir=download_dir,
                )

                if success:
                    state.success_count += 1
                    state.all_results.append({
                        "sr_no": str(idx),
                        "roll_number": roll,
                        "date_of_birth": dob,
                        "exam_date": exam,
                        "status": "SUCCESS",
                        "reason": msg,
                        "timestamp": datetime.now().strftime(DATE_FORMAT),
                    })
                    logger.info("✓ SUCCESS: %s — %s", roll, msg)
                else:
                    state.failed_count += 1
                    state.failed_records.append({
                        "roll_number": roll,
                        "reason": msg,
                    })
                    state.all_results.append({
                        "sr_no": str(idx),
                        "roll_number": roll,
                        "date_of_birth": dob,
                        "exam_date": exam,
                        "status": "FAILED",
                        "reason": msg,
                        "timestamp": datetime.now().strftime(DATE_FORMAT),
                    })
                    logger.error("✗ FAILED: %s — %s", roll, msg)

            except Exception as exc:
                state.failed_count += 1
                error_msg = f"Validation/processing error: {exc}"
                state.failed_records.append({
                    "roll_number": roll,
                    "reason": error_msg,
                })
                state.all_results.append({
                    "sr_no": str(idx),
                    "roll_number": roll,
                    "date_of_birth": dob,
                    "exam_date": exam,
                    "status": "FAILED",
                    "reason": error_msg,
                    "timestamp": datetime.now().strftime(DATE_FORMAT),
                })
                logger.error("✗ FAILED: %s — %s", roll, error_msg)

            # Brief pause between records to be respectful to the server
            await page.wait_for_timeout(1000)

        await context.close()

    except Exception as exc:
        logger.critical("Browser automation error: %s", exc)
        state.message = f"Critical error: {exc}"
        state.status = ProcessingStatus.FAILED

    finally:
        if browser:
            try:
                await browser.close()
            except Exception:
                pass
        if pw:
            try:
                await pw.stop()
            except Exception:
                pass

    # Final summary
    state.end_time = datetime.now()
    elapsed = (state.end_time - state.start_time).total_seconds()
    state.elapsed_seconds = elapsed
    state.percentage = 100.0

    if state.status != ProcessingStatus.CANCELLED:
        state.status = ProcessingStatus.COMPLETED

    state.message = (
        f"Completed! {state.success_count} succeeded, "
        f"{state.failed_count} failed out of {state.total_records} records. "
        f"Time: {elapsed:.1f}s"
    )

    logger.info("=" * 60)
    logger.info("PROCESSING COMPLETE")
    logger.info("Total:   %d", state.total_records)
    logger.info("Success: %d", state.success_count)
    logger.info("Failed:  %d", state.failed_count)
    logger.info("Time:    %.1fs", elapsed)
    logger.info("Folder:  %s", download_dir)
    logger.info("=" * 60)

    if state.failed_records:
        logger.info("FAILED RECORDS:")
        for fr in state.failed_records:
            logger.info("  • %s: %s", fr["roll_number"], fr["reason"])

    # Generate Excel report
    try:
        report_path = generate_excel_report(
            results=state.all_results,
            download_dir=download_dir,
            total=state.total_records,
            success=state.success_count,
            failed=state.failed_count,
            elapsed=elapsed,
            start_time=state.start_time,
            end_time=state.end_time,
            session_id=state.session_id,
        )
        state.report_path = str(report_path)
        logger.info("Excel report saved: %s", report_path)
    except Exception as exc:
        logger.error("Failed to generate Excel report: %s", exc)


# ---------------------------------------------------------------------------
# FastAPI Application
# ---------------------------------------------------------------------------
app = FastAPI(
    title=APP_NAME,
    version=APP_VERSION,
    description="Automates downloading scorecard PDFs from iiiexams.org",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# ---------------------------------------------------------------------------
# API Endpoints
# ---------------------------------------------------------------------------
@app.get("/", response_class=HTMLResponse)
async def serve_frontend() -> HTMLResponse:
    """Serve the main frontend page."""
    html_path = Path(__file__).parent / "templates" / "index.html"
    if not html_path.exists():
        raise HTTPException(status_code=500, detail="Frontend not found.")
    return HTMLResponse(content=html_path.read_text(encoding="utf-8"))


@app.post("/upload-csv", response_model=UploadResponse)
async def upload_csv(file: UploadFile = File(...)) -> UploadResponse:
    """
    Upload and validate a CSV file.

    Validates:
        - File extension is .csv
        - File size within limits
        - Required columns present
        - Data rows are valid
    """
    # Reset state for new upload
    state.reset()
    memory_handler.clear()

    logger.info("CSV upload received: %s", file.filename)

    # Validate extension
    if file.filename:
        ext = Path(file.filename).suffix.lower()
        if ext not in ALLOWED_EXTENSIONS:
            logger.warning("Rejected file with extension: %s", ext)
            return UploadResponse(
                success=False,
                message=f"Invalid file type '{ext}'. Only CSV files are accepted.",
            )

    # Read and validate size
    content = await file.read()
    size_mb = len(content) / (1024 * 1024)
    if size_mb > MAX_CSV_SIZE_MB:
        logger.warning("File too large: %.2f MB", size_mb)
        return UploadResponse(
            success=False,
            message=f"File size ({size_mb:.1f} MB) exceeds limit of {MAX_CSV_SIZE_MB} MB.",
        )

    if not content.strip():
        return UploadResponse(success=False, message="Uploaded file is empty.")

    # Validate CSV content
    is_valid, message, records, columns = validate_csv_content(content)

    if not is_valid:
        logger.warning("CSV validation failed: %s", message)
        return UploadResponse(
            success=False,
            message=message,
            columns_found=columns,
        )

    # Store validated records
    session_id = str(uuid.uuid4())[:8]
    state.records = records
    state.total_records = len(records)
    state.session_id = session_id
    state.status = ProcessingStatus.IDLE
    state.message = f"{len(records)} records ready for processing."

    logger.info(
        "CSV validated — %d records, session: %s",
        len(records), session_id,
    )

    return UploadResponse(
        success=True,
        message=message,
        total_records=len(records),
        columns_found=columns,
        session_id=session_id,
    )


@app.post("/start-download")
async def start_download() -> JSONResponse:
    """
    Start the download process for all uploaded records.

    Must have previously uploaded and validated a CSV.
    """
    if not state.records:
        raise HTTPException(
            status_code=400,
            detail="No records to process. Please upload a CSV first.",
        )

    if state.processing:
        raise HTTPException(
            status_code=409,
            detail="Processing is already in progress.",
        )

    state.success_count = 0
    state.failed_count = 0
    state.current_record = 0
    state.current_roll_number = ""
    state.failed_records = []
    state.message = "Starting download process..."

    logger.info("Download process initiated for %d records.", state.total_records)

    # Run in background
    asyncio.create_task(process_all_records(state.records))

    return JSONResponse(content={
        "success": True,
        "message": f"Download started for {state.total_records} records.",
        "total_records": state.total_records,
    })


@app.get("/progress", response_model=ProgressResponse)
async def get_progress() -> ProgressResponse:
    """Return current processing progress."""
    elapsed = 0.0
    if state.start_time:
        end = state.end_time or datetime.now()
        elapsed = (end - state.start_time).total_seconds()

    return ProgressResponse(
        status=state.status,
        total_records=state.total_records,
        current_record=state.current_record,
        current_roll_number=state.current_roll_number,
        success_count=state.success_count,
        failed_count=state.failed_count,
        percentage=state.percentage,
        message=state.message,
        start_time=state.start_time.strftime(DATE_FORMAT) if state.start_time else None,
        elapsed_seconds=round(elapsed, 1),
        download_folder=state.download_folder,
    )


@app.get("/status")
async def get_status() -> JSONResponse:
    """Return application status and failed record details."""
    return JSONResponse(content={
        "status": state.status.value,
        "message": state.message,
        "total_records": state.total_records,
        "success_count": state.success_count,
        "failed_count": state.failed_count,
        "failed_records": state.failed_records,
        "download_folder": state.download_folder,
        "session_id": state.session_id,
    })


@app.get("/logs")
async def get_logs() -> JSONResponse:
    """Return application logs for the UI."""
    return JSONResponse(content={
        "logs": memory_handler.get_entries(),
    })


@app.post("/cancel")
async def cancel_processing() -> JSONResponse:
    """Cancel ongoing processing."""
    if state.processing:
        state.processing = False
        state.message = "Cancellation requested..."
        logger.warning("User requested cancellation.")
        return JSONResponse(content={"success": True, "message": "Cancellation requested."})
    return JSONResponse(content={"success": False, "message": "No active processing to cancel."})


# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    import uvicorn

    logger.info("Starting %s v%s", APP_NAME, APP_VERSION)
    uvicorn.run(
        app,
        host="127.0.0.1",
        port=8000,
        log_level="info",
    )

"""Export the DLA Published QPL report, export 'Suppliers by QPL Number' for each QPL, # Module docstring summarizing workflow
then export the CAGE code report for every supplier. # Continuation of workflow overview

Execution & caching rules: # Heading for execution and caching rules
1. Check SQLite DB first for valid files, parsed QPL lists, CAGE code lists, # Rule 1: query SQLite cache first
   QPL dropdown options, and item completion status. # Rule 1 detail: cached entities
2. If absent from DB, check local .xlsx/.pdf files, validate/parse them, and # Rule 2: fall back to local disk files
   save results into the single SQLite DB (qpl_exporter.sqlite). # Rule 2 detail: persist parsed/validated state
3. Only when a required report is neither valid in DB nor present locally, # Rule 3: network fetch only as last resort
   launch Chromium, send the request to the DLA server, save and validate the # Rule 3 detail: browser download and validation
   files, record them in SQLite, and close the browser immediately. # Rule 3 detail: persist and close browser
4. Keep only .pdf, .xlsx, and the single SQLite DB file (no .txt, .json, or STOP files). # Rule 4: strict artifact hygiene
5. Every row of every .xlsx is stored in SQLite, and all later parsing (QPL numbers, CAGE codes, # Rule 5: full spreadsheet content lives in the DB
   record counts) reads those DB rows instead of reopening workbooks. Items already finished # Rule 5 detail: no workbook re-reads
   in the DB are filtered out before any worker, Playwright driver, or Chromium is started. # Rule 5 detail: no browser for finished items
6. Data lookup order is always: SQLite DB, then local files (parsed and saved to the DB), then the server. # Rule 6: server is the last resort
   Every QPL number, CAGE code, QPL-to-CAGE link, and data-source decision has a record in SQLite. # Rule 6 detail: complete DB records
7. Everything is logged to the console at DEBUG level. # Rule 7: verbose console logging
8. The run lock lives only in SQLite (table run_lock): written before the run starts, refreshed by a heartbeat, # Rule 8: DB-only run lock
   and removed when the run ends, including on Ctrl+C or SIGTERM. A row left by a dead run is replaced. # Rule 8 detail: stale lock rows
9. Government Designations and their NSNs are parsed from every Manufacturer_Designation_by_CAGE_Code_*.xlsx # Rule 9: designation and NSN extraction
   (rows come from SQLite) and stored without duplicates; this local work never starts Chrome. # Rule 9 detail: no browser needed
"""  # End of module docstring

from collections.abc import (
    Callable,
    Iterable,
)  # Import typing abstractions for callables and iterables
from concurrent.futures import (
    ThreadPoolExecutor,
    TimeoutError as FutureTimeoutError,
)  # Import thread pool and timeout exception for bounded file I/O
from dataclasses import dataclass, field  # Import dataclass decorator and field helper
from datetime import datetime  # Import datetime for timestamps
import functools  # Import functools for decorator preservation
import hashlib  # Import hashlib for SHA-1 filename truncation hashes
import http.client  # Import HTTP client exception base class
import json  # Import json to store every spreadsheet row as JSON text inside SQLite
import logging  # Import logging framework
import os  # Import OS utilities for process ids, file permissions, and file descriptors
from pathlib import Path  # Import Path for cross-platform filesystem paths
import queue  # Import thread-safe Queue for worker pool task distribution
import random  # Import random for jittered retry backoff and inter-item pauses
import re  # Import regular expressions for parsing and filename sanitization
import shutil  # Import shutil for disk space usage checks
import signal  # Import signal for graceful termination handling
import socket  # Import socket for TCP and DNS connectivity probes
import sqlite3  # Import sqlite3 for the single-file relational state database
import ssl  # Import ssl for TLS context configuration in connectivity probes
import sys  # Import sys for stdout logging, platform detection, and exit codes
import threading  # Import threading primitives for multi-worker synchronization
import time  # Import time for monotonic timers and sleep intervals
from typing import Any, NamedTuple  # Import Any and NamedTuple type helpers
from urllib.parse import parse_qs, urlparse  # Import URL and query string parsers
import urllib.error  # Import URL error classes for HTTP probes
import urllib.request  # Import URL request utilities for connectivity checks
from zipfile import (
    BadZipFile,
    is_zipfile,
)  # Import ZIP validation tools for .xlsx integrity checks

from openpyxl import load_workbook  # Import openpyxl workbook loader
from openpyxl.utils.exceptions import (
    InvalidFileException,
)  # Import openpyxl invalid file exception
from openpyxl.workbook.workbook import Workbook  # Import Workbook type for annotations
from playwright.sync_api import (  # Import synchronous Playwright API classes and errors
    Browser,  # Playwright Browser type
    BrowserContext,  # Playwright BrowserContext type
    Error as PlaywrightError,  # Base Playwright runtime error
    Locator,  # Playwright DOM Locator type
    Page,  # Playwright Page type
    Playwright,  # Playwright root driver type
    Request,  # Playwright intercepted Request type
    Route,  # Playwright network Route handler type
    TimeoutError as PlaywrightTimeoutError,  # Playwright timeout exception
    sync_playwright,  # Synchronous Playwright context entry point
)  # End of Playwright imports

# ------------------------------------------------------------------------------ # Section divider: exit codes
# Process exit codes # Section title: process exit codes
# ------------------------------------------------------------------------------ # Section divider: exit codes
EXIT_SUCCESS = 0  # Exit code indicating all stages completed with zero failures
EXIT_AUTOMATION_ERROR = (
    1  # Exit code indicating an unrecoverable automation or browser error
)
EXIT_PARTIAL = 2  # Exit code indicating workflow finished with some failed items
EXIT_ABORTED_RESUMABLE = (
    3  # Exit code indicating an abort (outage/disk/circuit breaker) that can resume
)
EXIT_PREFLIGHT_FAILED = 5  # Exit code indicating startup preflight or lock check failed
EXIT_INTERRUPTED = (
    130  # Exit code indicating manual or signal interruption (SIGINT/SIGTERM)
)

# ------------------------------------------------------------------------------ # Section divider: DOM constants
# DLA QPL portal DOM identifiers, report labels, and client scripts # Section title: portal constants
# ------------------------------------------------------------------------------ # Section divider: DOM constants
REPORTS_TAB_LINK_ELEMENT_ID = (
    "Top1_TABreportsLink"  # HTML id of the Reports navigation tab on DLA home page
)
SHOW_REPORT_BUTTON_ELEMENT_ID = (
    "cmdShowReport"  # HTML id of the Show Report submit button
)
EXPORT_MENU_BUTTON_ELEMENT_ID = "reportViewer_ctl05_ctl04_ctl00_ButtonLink"  # HTML id of the ReportViewer export dropdown button
EXPORT_MENU_BUTTON_TITLE = (
    "Export drop down menu"  # Title attribute fallback for the export dropdown button
)
REPORT_VIEWER_ASYNC_WAIT_SELECTOR = "[id^='reportViewer_AsyncWait']"  # CSS selector for the ReportViewer loading spinner
SEARCH_BOX_ELEMENT_ID = (
    "txtCriteria"  # HTML id of the QPL/CAGE search criteria text box
)
NEXT_STEP_BUTTON_ELEMENT_ID = "btnNext"  # HTML id of the Next Step button
QPL_CHOICE_SELECT_ELEMENT_ID = (
    "ddlQpl"  # HTML id of the QPL selection dropdown on CAGE reports
)

PUBLISHED_REPORT_LABEL = "Published QPL"  # Human-readable label for Stage 1 report
SUPPLIER_REPORT_LABEL = (
    "Suppliers by QPL Number"  # Human-readable label for Stage 2 report
)
CAGE_REPORT_LABEL = (
    "Manufacturer Designation by CAGE Code"  # Human-readable label for Stage 3 report
)

PUBLISHED_STAGE = "Published QPL"  # Progress and DB stage identifier for Stage 1
SUPPLIER_STAGE = (
    "Suppliers by QPL Number"  # Progress and DB stage identifier for Stage 2
)
CAGE_STAGE = "CAGE code reports"  # Progress and DB stage identifier for Stage 3
PROGRESS_STAGE_NAMES = (
    PUBLISHED_STAGE,
    SUPPLIER_STAGE,
    CAGE_STAGE,
)  # Ordered tuple of all workflow stage names

RUN_LOCK_NAME = "qpl_exporter_run"  # Name of the single run lock row stored in the SQLite run_lock table
RUN_LOCK_HEARTBEAT_SECONDS = (
    20.0  # How often the running process refreshes its lock row
)
RUN_LOCK_STALE_SECONDS = 120.0  # A lock row whose heartbeat is older than this belongs to a dead run and may be replaced
SQLITE_DATABASE_FILE_NAME = (
    "qpl_exporter.sqlite"  # Filename for the single SQLite database file
)
# ============================================================================== # USER SETTINGS: edit these two lines, save, then run: python main.py
RUN_CHROME_HEADLESS = True  # False = a normal Chrome window (started minimized); True = headless, Chrome runs invisibly with no window at all
MAX_CONCURRENT_WORKERS = 2  # How many Chrome browsers run at the same time (1 to 10); every browser uses a lot of RAM, so 1 or 2 is safest
# ============================================================================== # END OF USER SETTINGS
MAX_FILE_BASE_NAME_LENGTH = (
    150  # Maximum character length for generated export file stems
)
FILE_LOAD_TIMEOUT_SECONDS = (
    30.0  # Per-attempt timeout in seconds when reading/validating local files
)
FILE_LOAD_MAX_ATTEMPTS = 3  # Maximum retry attempts when reading/validating local files

DISK_FULL_ERRNOS = {  # Set of OS error numbers indicating exhausted disk space or quota
    error_code  # Include resolved errno integer
    for error_code in (
        getattr(os, "ENOSPC", None),
        getattr(os, "EDQUOT", None),
    )  # Inspect ENOSPC and EDQUOT safely
    if error_code is not None  # Filter out None on platforms lacking an errno constant
}  # End of DISK_FULL_ERRNOS set
INTERNET_PROBE_TARGETS = (
    ("1.1.1.1", 443),
    ("8.8.8.8", 443),
    ("9.9.9.9", 443),
)  # Public DNS TLS endpoints for raw internet checks
PROBE_USER_AGENT = "Mozilla/5.0 (compatible; QPLExporterConnectivityProbe/1.0)"  # User-Agent header sent on HTTP reachability probes
CONNECTIVITY_DESCRIPTIONS = {  # Human-readable descriptions mapped by connectivity diagnostic state
    "internet_down": "the local internet connection is down",  # Description when public TCP probes fail
    "dns_down": "DNS lookups are failing",  # Description when hostname resolution fails
    "site_down": "the internet works but the DLA website is not responding",  # Description when DLA server is unreachable
}  # End of CONNECTIVITY_DESCRIPTIONS mapping

ASYNC_POSTBACK_IDLE_SCRIPT = """() => { // JS snippet returning true when ASP.NET PageRequestManager is idle
    try { // Guard against pages without ASP.NET AJAX loaded
        return !Sys.WebForms.PageRequestManager.getInstance().get_isInAsyncPostBack(); // Return true if no async postback is active
    } catch (error) { // Catch ReferenceError if Sys is undefined
        return true; // Treat page as idle when ASP.NET AJAX object is absent
    } // End of try/catch block
}"""  # End of ASYNC_POSTBACK_IDLE_SCRIPT

OPTION_DETAILS_SCRIPT = (  # JS snippet extracting index, value, and trimmed label from <select> options
    "(element) => Array.from(element.options).map((option, option_index) => "  # Map over HTMLOptionsCollection
    "({index: option_index, value: option.value, label: option.text.trim()}))"  # Build plain object per option
)  # End of OPTION_DETAILS_SCRIPT

EXPORT_REQUEST_URL_PATTERN = (
    re.compile(  # Regex matching SSRS ReportViewer HTTP handler URLs
        r"Reserved\.ReportViewerWebControl\.axd",
        re.IGNORECASE,  # Case-insensitive match on ReportViewer handler
    )
)  # End of EXPORT_REQUEST_URL_PATTERN
EXPORT_OPERATION_MARKER = (
    "optype=export"  # Substring identifying an export operation in query parameters
)

VIEWER_READY_SCRIPT = """() => { // JS snippet verifying ReportViewer client control is initialized
    try { // Guard against missing $find helper
        const viewer = window.$find && window.$find('reportViewer'); // Look up ReportViewer client component
        return !!viewer && typeof viewer.exportReport === 'function'; // Confirm exportReport method exists
    } catch (error) { // Catch any JS evaluation error
        return false; // Report viewer is not yet ready
    } // End of try/catch block
}"""  # End of VIEWER_READY_SCRIPT

PREVENT_POPUP_SCRIPT = """(() => { // Init script redirecting ReportViewer window.open calls into a hidden iframe
    const original_open = window.open; // Preserve original window.open reference
    window.open = function (url, target, features) { // Override window.open on page context
        if (url && /Reserved\\.ReportViewerWebControl\\.axd/i.test(url)) { // Intercept ReportViewer export URLs
            const iframe_element = document.createElement('iframe'); // Create hidden iframe to trigger request interception
            iframe_element.style.display = 'none'; // Keep iframe invisible
            iframe_element.src = url; // Point iframe at the export URL
            (document.body || document.documentElement).appendChild(iframe_element); // Attach iframe to DOM
            setTimeout(() => iframe_element.remove(), 2000); // Clean up iframe after 2 seconds
            return null; // Prevent new browser tab/popup from opening
        } // End of ReportViewer URL branch
        return original_open ? original_open.apply(this, arguments) : null; // Delegate non-export popups to original window.open
    }; // End of overridden window.open
})();"""  # End of PREVENT_POPUP_SCRIPT

application_logger = logging.getLogger(
    "qpl_report_exporter"
)  # Module-level logger instance


# ------------------------------------------------------------------------------ # Section divider: exceptions & state
# Exceptions, shared concurrency state, and helpers # Section title: exceptions and concurrency state
# ------------------------------------------------------------------------------ # Section divider: exceptions & state
class ReportAutomationError(
    Exception
):  # Base exception for report download, navigation, or validation failures
    """Base exception raised when a report automation or file validation step fails."""  # Class docstring


class FatalAutomationError(
    ReportAutomationError
):  # Exception indicating the entire run must halt immediately
    """Exception raised when the run must stop immediately instead of continuing."""  # Class docstring

    exit_code = (
        EXIT_ABORTED_RESUMABLE  # Default process exit code for fatal resumable aborts
    )


class OutageAbortError(
    FatalAutomationError
):  # Exception raised when network/site outage exceeds max wait
    """Raised when network or site outages exceed max_outage_wait_seconds."""  # Class docstring


class CircuitBreakerError(
    FatalAutomationError
):  # Exception raised when repeated consecutive failures trip breaker max times
    """Raised when consecutive item failures exceed circuit breaker cooldown limits."""  # Class docstring


class DiskSpaceError(
    FatalAutomationError
):  # Exception raised when free disk space drops below threshold or ENOSPC occurs
    """Raised when the output folder is unavailable or low on disk space."""  # Class docstring


class PreflightError(
    FatalAutomationError
):  # Exception raised when startup lock or directory checks fail
    """Raised when startup preflight checks fail."""  # Class docstring

    exit_code = (
        EXIT_PREFLIGHT_FAILED  # Exit code specific to startup preflight failures
    )


class WorkerAbortedError(
    FatalAutomationError
):  # Exception raised inside worker threads once abort_event is set
    """Raised inside a worker when another worker or signal already aborted the run."""  # Class docstring


class LocalStorageError(
    ReportAutomationError
):  # Exception raised when local file write fails (non-ENOSPC)
    """Raised when writing or moving an output file fails."""  # Class docstring


FILE_ERRORS = (  # Tuple of exception types caught during local file reading and validation
    ReportAutomationError,  # Custom automation/validation failure
    OSError,  # Filesystem I/O or permission failure
    BadZipFile,  # Corrupt .xlsx ZIP archive error
    InvalidFileException,  # Openpyxl unsupported/corrupt file error
    KeyError,  # Missing archive member or worksheet key
    ValueError,  # Corrupt XML/numeric value inside workbook
    TypeError,  # Unexpected cell/structure type in workbook
    AttributeError,  # Missing attribute on malformed workbook object
    SyntaxError,  # Malformed XML syntax inside workbook
)  # End of FILE_ERRORS tuple

abort_event = (
    threading.Event()
)  # Global thread-safe event signaling all workers to stop
first_fatal_error: BaseException | None = (
    None  # Stores the first fatal error raised across any thread
)
fatal_error_lock = threading.Lock()  # Lock protecting access to first_fatal_error
network_recovery_lock = (
    threading.Lock()
)  # Lock serializing network outage polling across workers


def synchronized(
    lock_attribute_name: str,
) -> Callable:  # Decorator factory synchronizing a method on an instance lock
    """Decorator: run the method while holding the lock stored on self.<lock_attribute_name>."""  # Function docstring

    def decorator(
        method: Callable,
    ) -> Callable:  # Inner decorator wrapping the target method
        @functools.wraps(method)  # Preserve original function metadata
        def wrapper(self, *args, **kwargs):  # Synchronized wrapper function
            with getattr(self, lock_attribute_name):  # Acquire the lock stored on self
                try:  # Run the method and recover once when SQLite turns read-only or fails on disk I/O
                    return method(
                        self, *args, **kwargs
                    )  # Execute the wrapped method inside the lock
                except (
                    sqlite3.OperationalError
                ) as database_error:  # SQLite reported an operational problem
                    reopen_connection = getattr(
                        self, "reopen_connection", None
                    )  # Only the DB store can reopen its connection
                    error_text = str(
                        database_error
                    ).lower()  # Lower-case message for matching
                    if reopen_connection is None or not any(
                        marker in error_text for marker in ("readonly", "disk i/o")
                    ):  # Not a recoverable condition
                        raise  # Propagate the original error
                    application_logger.error(
                        "SQLite error %r; reopening the database connection and retrying once.",
                        str(database_error),
                    )  # Log recovery
                    reopen_connection()  # Open a fresh connection (the file may have been moved, deleted or its handle invalidated)
                    return method(self, *args, **kwargs)  # Retry the call once

        return wrapper  # Return synchronized wrapper

    return decorator  # Return decorator


def register_fatal_error(
    error: BaseException,
) -> None:  # Record the first fatal exception and broadcast abort
    """Remember the first real error and tell every worker to stop."""  # Function docstring
    global first_fatal_error  # Declare module global assignment
    with fatal_error_lock:  # Synchronize access to first_fatal_error
        if first_fatal_error is None and not isinstance(
            error, WorkerAbortedError
        ):  # Record only the originating non-cascade error
            first_fatal_error = error  # Store the originating fatal exception
    abort_event.set()  # Signal all worker threads to terminate promptly


def format_duration_hms(
    total_seconds: float,
) -> str:  # Convert seconds into zero-padded HH:MM:SS string
    """Format a non-negative duration in seconds as HH:MM:SS."""  # Function docstring
    whole_hours, remainder_seconds = divmod(
        int(max(total_seconds, 0)), 3600
    )  # Split total seconds into hours and remainder
    whole_minutes, remaining_seconds = divmod(
        remainder_seconds, 60
    )  # Split remainder into minutes and seconds
    return f"{whole_hours:02d}:{whole_minutes:02d}:{remaining_seconds:02d}"  # Format as HH:MM:SS


# ------------------------------------------------------------------------------ # Section divider: filename helpers
# Filename sanitization & base name builders # Section title: filename utilities
# ------------------------------------------------------------------------------ # Section divider: filename helpers
def ensure_output_directory(
    output_directory: Path,
) -> Path:  # Ensure the target download directory exists
    """Create output_directory and parent folders if they do not exist."""  # Function docstring
    output_directory.mkdir(
        parents=True, exist_ok=True
    )  # Create directory tree idempotently
    return output_directory  # Return the created Path


def sanitize_filename_segment(
    raw_text: str,
) -> str:  # Sanitize arbitrary text for safe filesystem naming
    """Replace runs of non-alphanumeric characters with a single underscore."""  # Function docstring
    return re.sub(r"[^A-Za-z0-9]+", "_", raw_text).strip(
        "_"
    )  # Replace non-alphanumerics and trim leading/trailing underscores


def build_export_base_name(  # Construct a length-bounded filename stem for an exported report
    report_label: str,
    date_stamp: str,
    *detail_segments: str,  # Accept report label, optional date stamp, and detail identifiers
) -> str:  # Return sanitized base filename without extension
    """Build a safe export base filename without extension."""  # Function docstring
    filename_parts = [
        sanitize_filename_segment(report_label)
    ]  # Start parts list with sanitized report label
    for (
        detail_segment
    ) in (
        detail_segments
    ):  # Iterate over extra identifiers (QPL number, CAGE code, etc.)
        cleaned_segment = sanitize_filename_segment(
            detail_segment
        )  # Sanitize each detail segment
        if cleaned_segment:  # Skip empty segments
            filename_parts.append(cleaned_segment)  # Append non-empty sanitized segment
    if date_stamp:  # Check whether a date stamp is configured
        filename_parts.append(date_stamp)  # Append date stamp segment
    base_name = "_".join(
        part for part in filename_parts if part
    )  # Join all non-empty parts with underscores
    if (
        len(base_name) > MAX_FILE_BASE_NAME_LENGTH
    ):  # Enforce maximum stem length to prevent OS path limits
        hash_suffix = hashlib.sha1(base_name.encode("utf-8")).hexdigest()[
            :8
        ]  # Compute 8-char SHA-1 suffix for uniqueness
        base_name = (  # Truncate base name and append deterministic hash
            f"{base_name[: MAX_FILE_BASE_NAME_LENGTH - 9].rstrip('_')}_{hash_suffix}"  # Format truncated stem with hash  # End of truncated base_name assignment
        )
    return base_name  # Return final safe base filename


def contains_token_run(
    tokens: list[str], wanted_tokens: list[str]
) -> bool:  # Check if wanted_tokens appears contiguously in tokens
    """Return True if wanted_tokens appears as a contiguous run inside tokens."""  # Function docstring
    if not wanted_tokens or len(wanted_tokens) > len(
        tokens
    ):  # Reject empty target or target longer than candidate
        return False  # Cannot contain the token sequence
    window = len(wanted_tokens)  # Length of sliding comparison window
    return any(  # Return True if any slice matches wanted_tokens
        tokens[start : start + window]
        == wanted_tokens  # Compare contiguous slice against wanted_tokens
        for start in range(
            len(tokens) - window + 1
        )  # Slide window across all valid starting indices
    )  # End of any() check


def is_cage_report_stem_match(  # Verify whether a filename stem belongs to a specific CAGE + QPL report
    file_stem: str,
    target_cage_code: str,
    qpl_option_label: str,  # Accept file stem, CAGE code, and QPL dropdown label
) -> bool:  # Return True if file_stem matches the exact CAGE code and QPL label
    """Return True if file_stem looks like a CAGE report file for this exact CAGE code and QPL."""  # Function docstring
    upper_stem = (
        file_stem.upper()
    )  # Normalize stem to uppercase for case-insensitive token matching
    for other_label in (
        SUPPLIER_REPORT_LABEL,
        PUBLISHED_REPORT_LABEL,
    ):  # Exclude Stage 1 and Stage 2 file prefixes
        if upper_stem.startswith(
            sanitize_filename_segment(other_label).upper()
        ):  # Check if stem starts with another report type
            return False  # Not a CAGE report file
    stem_tokens = [
        token for token in upper_stem.split("_") if token
    ]  # Split uppercase stem into non-empty underscore tokens
    cage_token = sanitize_filename_segment(
        target_cage_code
    ).upper()  # Normalize target CAGE code token
    qpl_tokens = [  # Tokenize sanitized QPL option label
        token  # Keep non-empty uppercase token
        for token in sanitize_filename_segment(qpl_option_label)
        .upper()
        .split("_")  # Sanitize and split QPL label
        if token  # Filter empty strings
    ]  # End of qpl_tokens list comprehension
    if (
        qpl_tokens and qpl_tokens[0] == "QPL"
    ):  # Strip leading 'QPL' prefix if present in dropdown label
        qpl_tokens = qpl_tokens[1:]  # Retain numeric/identifier QPL tokens
    if (
        not cage_token or not qpl_tokens or cage_token not in stem_tokens
    ):  # Ensure CAGE token and QPL tokens are present
        return False  # Missing required CAGE or QPL tokens
    return contains_token_run(
        stem_tokens, qpl_tokens
    )  # Confirm QPL tokens appear contiguously in filename stem


# ------------------------------------------------------------------------------ # Section divider: export formats
# Export formats # Section title: supported export formats
# ------------------------------------------------------------------------------ # Section divider: export formats
@dataclass(frozen=True)  # Immutable dataclass defining an export format's attributes
class ExportFormat:  # Represents a ReportViewer export format (.xlsx or .pdf)
    """Describe an export format's menu text, URL parameter value, file extension, and magic header."""  # Class docstring

    menu_label: str  # Visible text in the ReportViewer Export menu
    url_format_value: str  # Query parameter value passed in Format=<value>
    file_extension: str  # File extension including leading dot
    file_signature: bytes  # Expected leading magic bytes of a valid file


EXPORT_FORMATS = (  # Tuple of all export formats downloaded for every report
    ExportFormat(
        "Excel", "EXCELOPENXML", ".xlsx", b"PK"
    ),  # Excel OOXML format (ZIP header 'PK')
    ExportFormat("PDF", "PDF", ".pdf", b"%PDF"),  # Adobe PDF format (header '%PDF')
)  # End of EXPORT_FORMATS tuple
EXCEL_EXPORT_FORMAT = EXPORT_FORMATS[0]  # Convenience reference to Excel ExportFormat
PDF_EXPORT_FORMAT = EXPORT_FORMATS[1]  # Convenience reference to PDF ExportFormat
REQUIRED_FORMATS_TO_SKIP_SERVER = (
    EXCEL_EXPORT_FORMAT,
)  # A valid Excel file already holds the data, so no server call is needed (add PDF_EXPORT_FORMAT here to also require PDFs)


# ------------------------------------------------------------------------------ # Section divider: SQLite DB store
# Single SQLite database store & cache (thread-safe: shared connection + RLock) # Section title: single SQLite database
# ------------------------------------------------------------------------------ # Section divider: SQLite DB store
class SqliteStateStore:  # Thread-safe repository storing all workflow state, caches, and parsed file contents in one DB
    """Single-DB store for runs, item statuses, exported files, attempts, caches, and XLSX contents."""  # Class docstring

    def __init__(
        self, database_path: Path
    ) -> None:  # Initialize connection and schema on database_path
        self.database_path = database_path  # Store Path to qpl_exporter.sqlite
        self.state_lock = (
            threading.RLock()
        )  # Reentrant lock serializing all SQLite operations across worker threads
        self.database_connection = sqlite3.connect(  # Open shared SQLite connection
            str(database_path),
            timeout=30.0,
            check_same_thread=False,  # Allow multi-thread access under state_lock
        )  # End of sqlite3.connect
        self.database_connection.row_factory = (
            sqlite3.Row
        )  # Return rows supporting column-name indexing
        self.current_run_id: int | None = None  # Active workflow_runs primary key
        self._closed = False  # Flag preventing queries after connection shutdown
        self.run_lock_name: str | None = (
            None  # Name of the run lock this process holds (None when not holding it)
        )
        self.lock_stop_event: threading.Event | None = (
            None  # Stops the lock heartbeat thread
        )
        self.lock_heartbeat_thread: threading.Thread | None = (
            None  # Daemon thread refreshing the lock row
        )
        self._initialize_schema()  # Create all required tables and indexes

    def reopen_connection(
        self,
    ) -> None:  # Replace the SQLite connection after a read-only or I/O failure
        """Close the broken connection, open a new one on the same path, and recreate any missing tables."""  # Method docstring
        try:  # Close the old handle quietly
            self.database_connection.close()  # Release the old connection
        except sqlite3.Error as close_error:  # Ignore errors from the broken handle
            application_logger.debug(
                "Ignored error closing the broken SQLite connection: %s", close_error
            )  # Log debug note
        self.database_connection = sqlite3.connect(  # Open a new shared connection
            str(self.database_path),
            timeout=30.0,
            check_same_thread=False,  # Same settings as the original connection
        )  # End of sqlite3.connect
        self.database_connection.row_factory = (
            sqlite3.Row
        )  # Rows support column-name indexing again
        self._initialize_schema()  # Recreate tables if the file was replaced by an empty database
        application_logger.warning(
            "SQLite connection reopened on %s.", self.database_path
        )  # Report the recovery

    def _initialize_schema(
        self,
    ) -> None:  # Create single-file SQLite tables and indexes
        """Create tables and indexes inside the single SQLite database."""  # Method docstring
        with self.state_lock, self.database_connection:  # Hold lock and open transaction
            connection = self.database_connection  # Local alias for SQLite connection
            connection.execute(
                "PRAGMA journal_mode=DELETE;"
            )  # Use rollback journal so no persistent -wal/-shm files remain
            connection.execute(
                "PRAGMA synchronous=NORMAL;"
            )  # Balance durability and throughput
            connection.execute(
                "PRAGMA busy_timeout=30000;"
            )  # Wait up to 30s if SQLite reports transient lock contention
            connection.execute("""
                CREATE TABLE IF NOT EXISTS workflow_runs (
                    run_id INTEGER PRIMARY KEY AUTOINCREMENT,
                    started_at TEXT NOT NULL,
                    ended_at TEXT NOT NULL DEFAULT '',
                    final_state TEXT NOT NULL DEFAULT 'RUNNING',
                    failed_items_count INTEGER NOT NULL DEFAULT 0
                )""")  # Create workflow_runs audit table
            connection.execute("""
                CREATE TABLE IF NOT EXISTS item_status (
                    stage_name TEXT NOT NULL,
                    item_label TEXT NOT NULL,
                    item_status TEXT NOT NULL,
                    attempt_count INTEGER NOT NULL DEFAULT 0,
                    error_message TEXT NOT NULL DEFAULT '',
                    updated_at TEXT NOT NULL,
                    PRIMARY KEY (stage_name, item_label)
                )""")  # Create item_status table tracking completion per stage and item
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS exported_files (
                    file_path TEXT PRIMARY KEY,
                    format_label TEXT NOT NULL,
                    file_status TEXT NOT NULL,
                    file_size_bytes INTEGER NOT NULL DEFAULT 0,
                    error_message TEXT NOT NULL DEFAULT '',
                    updated_at TEXT NOT NULL
                )"""
            )  # Create exported_files table tracking file validation status and byte size
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS attempt_history (
                    attempt_id INTEGER PRIMARY KEY AUTOINCREMENT,
                    run_id INTEGER,
                    stage_name TEXT NOT NULL,
                    item_label TEXT NOT NULL,
                    attempt_number INTEGER NOT NULL,
                    outcome TEXT NOT NULL,
                    duration_seconds REAL NOT NULL DEFAULT 0.0,
                    error_message TEXT NOT NULL DEFAULT '',
                    recorded_at TEXT NOT NULL
                )"""
            )  # Create attempt_history table logging individual execution attempts
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS cage_qpl_options (
                    cage_code TEXT NOT NULL,
                    qpl_label TEXT NOT NULL,
                    updated_at TEXT NOT NULL,
                    PRIMARY KEY (cage_code, qpl_label)
                )"""
            )  # Create cage_qpl_options table caching QPL dropdown choices per CAGE code
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS extracted_qpl_records (
                    source_file_path TEXT NOT NULL,
                    qpl_number TEXT NOT NULL,
                    file_size_bytes INTEGER NOT NULL DEFAULT 0,
                    file_mtime REAL NOT NULL DEFAULT 0.0,
                    updated_at TEXT NOT NULL,
                    PRIMARY KEY (source_file_path, qpl_number)
                )"""
            )  # Create extracted_qpl_records table caching parsed QPL numbers per Published QPL .xlsx
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS extracted_cage_records (
                    source_file_path TEXT NOT NULL,
                    cage_code TEXT NOT NULL,
                    file_size_bytes INTEGER NOT NULL DEFAULT 0,
                    file_mtime REAL NOT NULL DEFAULT 0.0,
                    updated_at TEXT NOT NULL,
                    PRIMARY KEY (source_file_path, cage_code)
                )"""
            )  # Create extracted_cage_records table caching parsed CAGE codes per Supplier .xlsx
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS xlsx_file_contents (
                    file_path TEXT PRIMARY KEY,
                    sheet_names_delimited TEXT NOT NULL DEFAULT '',
                    extracted_text_summary TEXT NOT NULL DEFAULT '',
                    file_size_bytes INTEGER NOT NULL DEFAULT 0,
                    file_mtime REAL NOT NULL DEFAULT 0.0,
                    updated_at TEXT NOT NULL
                )"""
            )  # Create xlsx_file_contents table storing sheet names and parsed text of local .xlsx files
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS xlsx_row_index (
                    file_path TEXT PRIMARY KEY,
                    sheet_count INTEGER NOT NULL DEFAULT 0,
                    row_count INTEGER NOT NULL DEFAULT 0,
                    file_size_bytes INTEGER NOT NULL DEFAULT 0,
                    file_mtime REAL NOT NULL DEFAULT 0.0,
                    updated_at TEXT NOT NULL
                )"""
            )  # Create xlsx_row_index marking workbooks whose rows are fully stored in the DB
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS xlsx_rows (
                    file_path TEXT NOT NULL,
                    sheet_index INTEGER NOT NULL,
                    sheet_name TEXT NOT NULL,
                    row_number INTEGER NOT NULL,
                    row_json TEXT NOT NULL,
                    PRIMARY KEY (file_path, sheet_index, row_number)
                )"""
            )  # Create xlsx_rows holding every row of every indexed workbook as JSON cell text
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS cage_lookup_status (
                    cage_code TEXT PRIMARY KEY,
                    option_count INTEGER NOT NULL DEFAULT 0,
                    updated_at TEXT NOT NULL
                )"""
            )  # Create cage_lookup_status remembering CAGE codes whose QPL dropdown was already read
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS qpl_numbers (
                    qpl_number TEXT PRIMARY KEY,
                    source_file_path TEXT NOT NULL DEFAULT '',
                    updated_at TEXT NOT NULL
                )"""
            )  # Create qpl_numbers holding every QPL number from the Published QPL report
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS cage_codes (
                    cage_code TEXT PRIMARY KEY,
                    updated_at TEXT NOT NULL
                )"""
            )  # Create cage_codes holding every valid CAGE code found in supplier reports
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS qpl_cage_links (
                    qpl_number TEXT NOT NULL,
                    cage_code TEXT NOT NULL,
                    source_file_path TEXT NOT NULL DEFAULT '',
                    updated_at TEXT NOT NULL,
                    PRIMARY KEY (qpl_number, cage_code)
                )"""
            )  # Create qpl_cage_links relating each QPL number to its supplier CAGE codes
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS qpl_supplier_status (
                    qpl_number TEXT PRIMARY KEY,
                    source_file_path TEXT NOT NULL DEFAULT '',
                    cage_count INTEGER NOT NULL DEFAULT 0,
                    updated_at TEXT NOT NULL
                )"""
            )  # Create qpl_supplier_status remembering which supplier reports were parsed (even with zero CAGE codes)
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS data_source_log (
                    log_id INTEGER PRIMARY KEY AUTOINCREMENT,
                    run_id INTEGER,
                    stage_name TEXT NOT NULL,
                    item_label TEXT NOT NULL,
                    data_source TEXT NOT NULL,
                    detail TEXT NOT NULL DEFAULT '',
                    recorded_at TEXT NOT NULL
                )"""
            )  # Create data_source_log recording whether each item came from the DB, a local file, or the server
            lock_columns = [
                row[1]
                for row in connection.execute("PRAGMA table_info(run_lock)").fetchall()
            ]  # Existing run_lock columns (empty when the table does not exist)
            if (
                lock_columns and "heartbeat_epoch" not in lock_columns
            ):  # Table created by an older script version
                connection.execute(
                    "DROP TABLE run_lock"
                )  # Recreate it with the heartbeat column
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS run_lock (
                    lock_name TEXT PRIMARY KEY,
                    process_id INTEGER NOT NULL,
                    host_name TEXT NOT NULL,
                    locked_at TEXT NOT NULL,
                    heartbeat_epoch REAL NOT NULL DEFAULT 0
                )"""
            )  # Create run_lock: the only run lock (a row exists only while a run holds it; heartbeat_epoch proves the holder is alive)
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS designation_nsn_records (
                    designation_key TEXT NOT NULL,
                    nsn_key TEXT NOT NULL,
                    government_designation TEXT NOT NULL,
                    nsn TEXT NOT NULL DEFAULT '',
                    first_seen_file TEXT NOT NULL,
                    updated_at TEXT NOT NULL,
                    PRIMARY KEY (designation_key, nsn_key)
                )"""
            )  # Create designation_nsn_records: one row per distinct Government Designation + NSN pair, original text preserved
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS designation_nsn_sources (
                    designation_key TEXT NOT NULL,
                    nsn_key TEXT NOT NULL,
                    cage_code TEXT NOT NULL DEFAULT '',
                    qpl_label TEXT NOT NULL DEFAULT '',
                    source_file_path TEXT NOT NULL,
                    sheet_name TEXT NOT NULL,
                    row_number INTEGER NOT NULL,
                    designation_cell_original TEXT NOT NULL,
                    nsn_cell_original TEXT NOT NULL DEFAULT '',
                    PRIMARY KEY (designation_key, nsn_key, source_file_path, sheet_name, row_number)
                )"""
            )  # Create designation_nsn_sources: every file and row each pair came from, with the untouched cell text
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS designation_file_status (
                    source_file_path TEXT PRIMARY KEY,
                    file_size_bytes INTEGER NOT NULL,
                    file_mtime REAL NOT NULL,
                    status TEXT NOT NULL,
                    record_count INTEGER NOT NULL DEFAULT 0,
                    detail TEXT NOT NULL DEFAULT '',
                    updated_at TEXT NOT NULL
                )"""
            )  # Create designation_file_status marking which CAGE report files were already parsed
            connection.execute(  # Index the sources table by file for fast re-parse cleanup
                "CREATE INDEX IF NOT EXISTS idx_designation_sources_file ON designation_nsn_sources (source_file_path);"  # Index DDL
            )  # End of sources index
            connection.execute(  # Index CAGE code lookups on the link table
                "CREATE INDEX IF NOT EXISTS idx_qpl_cage_links_cage ON qpl_cage_links (cage_code);"  # Index DDL
            )  # End of link index
            connection.execute(  # Create composite index on item_status for fast stage queries
                "CREATE INDEX IF NOT EXISTS idx_item_status_state ON item_status (stage_name, item_status);"  # Index DDL
            )  # End of index creation

    @staticmethod  # Static helper returning current ISO-8601 timestamp
    def _now() -> str:  # Format local timestamp to second precision
        return datetime.now().isoformat(
            timespec="seconds"
        )  # Return ISO timestamp string

    @synchronized("state_lock")  # Synchronize run insertion under state_lock
    def start_run(self) -> int:  # Record the start of a new workflow execution
        """Insert a new workflow_runs record and return its run_id."""  # Method docstring
        with self.database_connection:  # Commit transaction automatically
            cursor = self.database_connection.execute(  # Insert RUNNING row
                "INSERT INTO workflow_runs (started_at, final_state) VALUES (?, 'RUNNING')",  # SQL insert statement
                (self._now(),),  # Bind current timestamp
            )  # End of execute
        self.current_run_id = int(
            cursor.lastrowid or 0
        )  # Capture auto-incremented run_id
        return self.current_run_id  # Return new run_id

    @synchronized("state_lock")  # Synchronize run completion update under state_lock
    def finish_run(
        self, final_state: str, failed_items_count: int
    ) -> None:  # Finalize active workflow_runs row
        """Update the active workflow_runs record with completion state and failure count."""  # Method docstring
        if (
            self._closed or self.current_run_id is None
        ):  # Do nothing if DB is closed or no run was started
            return  # Exit early
        try:  # The audit row must never crash the run
            with self.database_connection:  # Commit update transaction
                self.database_connection.execute(  # Update ended_at, final_state, and failed_items_count
                    "UPDATE workflow_runs SET ended_at = ?, final_state = ?, failed_items_count = ? WHERE run_id = ?",  # SQL update
                    (
                        self._now(),
                        final_state,
                        failed_items_count,
                        self.current_run_id,
                    ),  # Bind parameters
                )  # End of execute
        except sqlite3.Error as finish_error:  # Log and continue
            application_logger.error(
                "Could not update workflow_runs: %s", finish_error
            )  # Report the failure

    @synchronized("state_lock")  # Synchronize item_status upsert under state_lock
    def record_item_status(  # Insert or update an item's stage processing state
        self,  # Self reference
        stage_name: str,  # Stage name identifier
        item_label: str,  # Item identifier (report name, QPL number, or CAGE code)
        item_status: str,  # Status string ('ongoing', 'completed', 'skipped', or 'failed')
        attempt_count: int = 0,  # Number of attempts taken
        error_message: str = "",  # Error text if failed
    ) -> None:  # Returns None
        """Upsert an item's status in item_status."""  # Method docstring
        application_logger.debug(
            "DB write item_status: [%s] %s -> %s", stage_name, item_label, item_status
        )  # Log the write
        if self._closed:  # Skip if database is already closed
            return  # Exit early
        with self.database_connection:  # Commit upsert transaction
            self.database_connection.execute(  # Execute UPSERT on (stage_name, item_label)
                """
                INSERT INTO item_status (stage_name, item_label, item_status, attempt_count, error_message, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(stage_name, item_label) DO UPDATE SET
                    item_status = excluded.item_status,
                    attempt_count = CASE WHEN excluded.attempt_count > 0
                                         THEN excluded.attempt_count ELSE item_status.attempt_count END,
                    error_message = excluded.error_message,
                    updated_at = excluded.updated_at
                """,  # End of UPSERT SQL
                (  # Bind tuple of parameter values
                    stage_name,  # Stage name
                    item_label,  # Item label
                    item_status,  # Status value
                    attempt_count,  # Attempt count
                    error_message,  # Error description
                    self._now(),  # Current timestamp
                ),  # End of bound parameters
            )  # End of execute

    @synchronized("state_lock")  # Synchronize DB completion check under state_lock
    def is_item_completed_in_db(
        self, stage_name: str, item_label: str
    ) -> bool:  # Check if item already succeeded in DB
        """Return True if item_label in stage_name is already recorded as completed or skipped in SQLite."""  # Method docstring
        if self._closed or not item_label:  # Return False if closed or empty label
            return False  # Not completed in DB
        row = self.database_connection.execute(  # Query item_status for matching stage and item
            "SELECT item_status FROM item_status WHERE stage_name = ? AND item_label = ?",  # SQL select
            (stage_name, item_label),  # Bind stage_name and item_label
        ).fetchone()  # Fetch single matching row
        if row is None:  # Item has never been recorded
            return False  # Not completed in DB
        return str(row["item_status"]) in (
            "completed",
            "skipped",
        )  # Return True only for terminal success states

    @synchronized("state_lock")  # Synchronize attempt audit insert under state_lock
    def record_attempt_result(  # Append an attempt outcome row to attempt_history
        self,  # Self reference
        stage_name: str,  # Stage name
        item_label: str,  # Item label
        attempt_number: int,  # 1-based attempt number
        outcome: str,  # Outcome ('success' or 'failed')
        duration_seconds: float,  # Elapsed seconds for this attempt
        error_message: str = "",  # Error message on failure
    ) -> None:  # Returns None
        """Insert a row into attempt_history for auditing retries and timeouts."""  # Method docstring
        application_logger.debug(
            "DB write attempt_history: [%s] %s attempt %d -> %s (%.1fs)",
            stage_name,
            item_label,
            attempt_number,
            outcome,
            duration_seconds,
        )  # Log the write
        if self._closed:  # Skip if database is closed
            return  # Exit early
        with self.database_connection:  # Commit insert transaction
            self.database_connection.execute(  # Insert attempt row
                """
                INSERT INTO attempt_history (
                    run_id, stage_name, item_label, attempt_number, outcome, duration_seconds, error_message, recorded_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,  # End of INSERT SQL
                (  # Bind parameters
                    self.current_run_id,  # Current run ID
                    stage_name,  # Stage name
                    item_label,  # Item label
                    attempt_number,  # Attempt index
                    outcome,  # Outcome string
                    round(duration_seconds, 3),  # Rounded elapsed seconds
                    error_message,  # Error text
                    self._now(),  # Timestamp
                ),  # End of bound parameters
            )  # End of execute

    @synchronized("state_lock")  # Synchronize exported_files upsert under state_lock
    def record_exported_file(  # Record file validation status and size in SQLite
        self,  # Self reference
        file_path: Path,  # Path to local .xlsx or .pdf file
        format_label: str,  # Human format label ('Excel' or 'PDF')
        file_status: str,  # Status ('valid', 'failed', or 'missing')
        error_message: str = "",  # Validation error text if invalid
    ) -> None:  # Returns None
        """Upsert file validation status and byte size into exported_files."""  # Method docstring
        application_logger.debug(
            "DB write exported_files: %s -> %s", file_path.name, file_status
        )  # Log the write
        if self._closed:  # Skip if DB is closed
            return  # Exit early
        file_size_bytes = 0  # Default byte size when file is missing
        try:  # Safely stat file on disk
            if file_path.exists():  # Check file existence
                file_size_bytes = int(file_path.stat().st_size)  # Read actual byte size
        except OSError:  # Ignore transient stat errors
            file_size_bytes = 0  # Fallback to 0 bytes
        with self.database_connection:  # Commit upsert transaction
            self.database_connection.execute(  # Upsert row in exported_files
                """
                INSERT INTO exported_files (file_path, format_label, file_status, file_size_bytes, error_message, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(file_path) DO UPDATE SET
                    format_label = excluded.format_label,
                    file_status = excluded.file_status,
                    file_size_bytes = excluded.file_size_bytes,
                    error_message = excluded.error_message,
                    updated_at = excluded.updated_at
                """,  # End of UPSERT SQL
                (  # Bind parameter values
                    str(file_path.resolve()),  # Canonical resolved path string
                    format_label,  # Format label
                    file_status,  # Validation status
                    file_size_bytes,  # Byte size on disk
                    error_message,  # Error message if any
                    self._now(),  # Current timestamp
                ),  # End of bound parameters
            )  # End of execute

    @synchronized("state_lock")  # Synchronize DB file validity check under state_lock
    def is_file_recorded_valid_in_db(
        self, file_path: Path
    ) -> bool:  # Check DB first before re-validating a file on disk
        """Return True if file_path is marked 'valid' in exported_files with matching size on disk."""  # Method docstring
        if self._closed:  # Return False if DB is closed
            return False  # Cannot verify from DB
        try:  # Stat local file to confirm existence and current size
            stat_result = file_path.stat()  # Read file metadata
        except OSError:  # File does not exist or cannot be stated
            return False  # Not valid
        row = self.database_connection.execute(  # Query exported_files by canonical path
            "SELECT file_status, file_size_bytes FROM exported_files WHERE file_path = ?",  # SQL select
            (str(file_path.resolve()),),  # Bind resolved path
        ).fetchone()  # Fetch matching record
        if row is None:  # Not recorded in DB yet
            return False  # Caller must validate local file and save to DB
        return str(
            row["file_status"]
        ) == "valid" and int(  # Confirm status is valid and byte count matches disk
            row["file_size_bytes"]  # Recorded byte size
        ) == int(
            stat_result.st_size
        )  # Current byte size on disk

    @synchronized(
        "state_lock"
    )  # Synchronize CAGE QPL option persistence under state_lock
    def save_cage_qpl_labels(
        self, cage_code: str, qpl_labels: list[str]
    ) -> None:  # Persist QPL dropdown labels (possibly none) for a CAGE code
        """Store QPL option labels for cage_code and remember the lookup even when the list is empty."""  # Method docstring
        if self._closed:  # Skip if DB is closed
            return  # Exit early
        now_ts = self._now()  # Capture timestamp once for batch insert
        with self.database_connection:  # Commit atomic replacement transaction
            self.database_connection.execute(  # Delete stale options for this CAGE code
                "DELETE FROM cage_qpl_options WHERE cage_code = ?",
                (cage_code,),  # SQL delete
            )  # End of delete
            self.database_connection.executemany(  # Insert every dropdown label in one batch
                "INSERT OR REPLACE INTO cage_qpl_options (cage_code, qpl_label, updated_at) VALUES (?, ?, ?)",  # SQL insert
                [
                    (cage_code, str(label), now_ts) for label in qpl_labels
                ],  # One parameter tuple per label
            )  # End of batch insert
            self.database_connection.execute(  # Record that this CAGE code's dropdown was read, even if it had no QPLs
                "INSERT OR REPLACE INTO cage_lookup_status (cage_code, option_count, updated_at) VALUES (?, ?, ?)",  # SQL upsert
                (
                    cage_code,
                    len(qpl_labels),
                    now_ts,
                ),  # Bind CAGE code, option count, and timestamp
            )  # End of status upsert
        application_logger.debug(
            "DB write cage_qpl_options: CAGE %s has %d QPL option(s).",
            cage_code,
            len(qpl_labels),
        )  # Log the write

    @synchronized("state_lock")  # Synchronize CAGE QPL option lookup under state_lock
    def get_cage_qpl_labels(
        self, cage_code: str
    ) -> list[str] | None:  # Retrieve cached QPL labels for a CAGE code from DB
        """Return cached QPL labels for cage_code ([] if it has none), or None if never looked up."""  # Method docstring
        if self._closed:  # Return None if DB is closed
            return None  # Cache miss
        rows = self.database_connection.execute(  # Query cached dropdown labels in insertion order
            "SELECT qpl_label FROM cage_qpl_options WHERE cage_code = ? ORDER BY rowid",  # SQL select
            (cage_code,),  # Bind target CAGE code
        ).fetchall()  # Fetch all rows
        if (
            rows
        ):  # Labels are cached (this also covers databases created before cage_lookup_status existed)
            return [
                str(row["qpl_label"]) for row in rows
            ]  # Return list of cached QPL labels
        status_row = self.database_connection.execute(  # Check whether the dropdown was already read and found empty
            "SELECT option_count FROM cage_lookup_status WHERE cage_code = ?",  # SQL select
            (cage_code,),  # Bind target CAGE code
        ).fetchone()  # Fetch the status row
        if status_row is None:  # This CAGE code was never looked up on the server
            return None  # Cache miss
        return []  # Looked up before and the CAGE code has no QPL options

    @synchronized("state_lock")  # Synchronize cached QPL list lookup under state_lock
    def get_cached_qpl_numbers(
        self, excel_file_path: Path
    ) -> list[str] | None:  # Retrieve parsed QPL list from DB if file unchanged
        """Return cached QPL numbers for excel_file_path if file size and mtime match."""  # Method docstring
        if self._closed:  # Return None if DB is closed
            return None  # Cache miss
        try:  # Stat the source Excel file
            stat_result = excel_file_path.stat()  # Read size and mtime
        except OSError:  # Source file missing
            return None  # Cache miss
        resolved = str(excel_file_path.resolve())  # Canonical path key
        rows = self.database_connection.execute(  # Query cached QPL numbers for this file
            """
            SELECT qpl_number, file_size_bytes, file_mtime
            FROM extracted_qpl_records
            WHERE source_file_path = ?
            ORDER BY rowid
            """,  # End of SELECT SQL
            (resolved,),  # Bind canonical path
        ).fetchall()  # Fetch all cached rows
        if not rows:  # No cached rows found
            return None  # Cache miss
        first_row = rows[0]  # Inspect metadata from first row
        if (  # Verify file size and modification timestamp still match disk
            int(first_row["file_size_bytes"])
            != int(stat_result.st_size)  # Compare byte sizes
            or abs(
                float(first_row["file_mtime"]) - float(stat_result.st_mtime)
            )  # Compare mtimes within 1ms
            >= 0.001  # Tolerance threshold
        ):  # File changed on disk since caching
            return None  # Invalidate cache
        return [
            str(row["qpl_number"]) for row in rows
        ]  # Return cached ordered list of QPL numbers

    @synchronized(
        "state_lock"
    )  # Synchronize saving parsed QPL numbers under state_lock
    def save_cached_qpl_numbers(  # Persist parsed QPL numbers from Published QPL Excel into DB
        self,
        excel_file_path: Path,
        qpl_numbers: list[str],  # Accept source file path and extracted QPL list
    ) -> None:  # Returns None
        """Persist extracted QPL numbers for excel_file_path into SQLite."""  # Method docstring
        if self._closed:  # Skip if DB is closed
            return  # Exit early
        stat_result = excel_file_path.stat()  # Read current size and mtime
        resolved = str(excel_file_path.resolve())  # Canonical path string
        now_ts = self._now()  # Timestamp for batch insert
        with self.database_connection:  # Commit atomic update
            self.database_connection.execute(  # Remove previous records for this source file
                "DELETE FROM extracted_qpl_records WHERE source_file_path = ?",  # SQL delete
                (resolved,),  # Bind canonical path
            )  # End of delete
            for qpl_num in qpl_numbers:  # Insert every distinct QPL number
                self.database_connection.execute(  # Insert row into extracted_qpl_records
                    """
                    INSERT OR REPLACE INTO extracted_qpl_records (
                        source_file_path, qpl_number, file_size_bytes, file_mtime, updated_at
                    ) VALUES (?, ?, ?, ?, ?)
                    """,  # End of INSERT SQL
                    (  # Bind parameters
                        resolved,  # Source file path
                        str(qpl_num),  # QPL number string
                        int(stat_result.st_size),  # Source file byte size
                        float(stat_result.st_mtime),  # Source file mtime
                        now_ts,  # Timestamp
                    ),  # End of bound parameters
                )  # End of insert

    @synchronized("state_lock")  # Synchronize XLSX content indexing under state_lock
    def upsert_xlsx_file_contents(  # Save sheet names, text summary, and every row of an .xlsx file into DB
        self,  # Self reference
        xlsx_file_path: Path,  # Path to local .xlsx workbook
        sheet_names_list: list[str],  # List of worksheet titles
        extracted_text_summary: str,  # Extracted pipe-delimited cell summary
        sheet_rows: list[
            tuple[str, list[list[str]]]
        ],  # (sheet name, rows of cell text) for every worksheet
    ) -> None:  # Returns None
        """Store sheet names, a text summary, and every row of an .xlsx file in SQLite."""  # Method docstring
        if self._closed:  # Skip if DB is closed
            return  # Exit early
        stat_result = xlsx_file_path.stat()  # Read file size and mtime
        resolved_path = str(
            xlsx_file_path.resolve()
        )  # Canonical path used as the key in every table
        total_row_count = sum(
            len(rows) for _, rows in sheet_rows
        )  # Count stored rows for the index record
        with self.database_connection:  # Commit everything for this file in one transaction
            self.database_connection.execute(  # Upsert row in xlsx_file_contents
                """
                INSERT INTO xlsx_file_contents (
                    file_path, sheet_names_delimited, extracted_text_summary, file_size_bytes, file_mtime, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(file_path) DO UPDATE SET
                    sheet_names_delimited = excluded.sheet_names_delimited,
                    extracted_text_summary = excluded.extracted_text_summary,
                    file_size_bytes = excluded.file_size_bytes,
                    file_mtime = excluded.file_mtime,
                    updated_at = excluded.updated_at
                """,  # End of UPSERT SQL
                (  # Bind parameters
                    resolved_path,  # Canonical path
                    " | ".join(sheet_names_list),  # Pipe-joined sheet names
                    extracted_text_summary,  # Extracted text summary
                    int(stat_result.st_size),  # File byte size
                    float(stat_result.st_mtime),  # File mtime
                    self._now(),  # Timestamp
                ),  # End of bound parameters
            )  # End of summary upsert
            self.database_connection.execute(  # Drop previously stored rows of this file
                "DELETE FROM xlsx_rows WHERE file_path = ?",
                (resolved_path,),  # SQL delete
            )  # End of delete
            self.database_connection.executemany(  # Insert every row of every worksheet in one batch
                "INSERT INTO xlsx_rows (file_path, sheet_index, sheet_name, row_number, row_json) VALUES (?, ?, ?, ?, ?)",  # SQL insert
                [  # Build one parameter tuple per stored row
                    (
                        resolved_path,
                        sheet_index,
                        sheet_name,
                        row_number,
                        json.dumps(row_values, ensure_ascii=False),
                    )  # Path, sheet position, sheet name, row number, JSON cells
                    for sheet_index, (sheet_name, rows) in enumerate(
                        sheet_rows
                    )  # Iterate worksheets in order
                    for row_number, row_values in enumerate(
                        rows, start=1
                    )  # Iterate rows in order
                ],  # End of parameter list
            )  # End of batch insert
            self.database_connection.execute(  # Mark the file as fully stored for its current size and mtime
                """
                INSERT INTO xlsx_row_index (file_path, sheet_count, row_count, file_size_bytes, file_mtime, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(file_path) DO UPDATE SET
                    sheet_count = excluded.sheet_count,
                    row_count = excluded.row_count,
                    file_size_bytes = excluded.file_size_bytes,
                    file_mtime = excluded.file_mtime,
                    updated_at = excluded.updated_at
                """,  # End of UPSERT SQL
                (  # Bind parameters
                    resolved_path,  # Canonical path
                    len(sheet_rows),  # Number of worksheets
                    total_row_count,  # Number of stored rows
                    int(stat_result.st_size),  # File byte size
                    float(stat_result.st_mtime),  # File mtime
                    self._now(),  # Timestamp
                ),  # End of bound parameters
            )  # End of row index upsert
        application_logger.debug(
            "DB write xlsx_rows: %d row(s) stored for %s.",
            total_row_count,
            xlsx_file_path.name,
        )  # Log the write

    @synchronized("state_lock")  # Synchronize XLSX index lookup under state_lock
    def is_xlsx_already_indexed(
        self, xlsx_file_path: Path
    ) -> bool:  # Check if .xlsx is already indexed in SQLite
        """Return True if the file is indexed with matching size and mtime."""  # Method docstring
        if self._closed:  # Return False if DB is closed
            return False  # Not indexed
        try:  # Stat file on disk
            stat_result = xlsx_file_path.stat()  # Read size and mtime
        except OSError:  # File missing
            return False  # Not indexed
        row = self.database_connection.execute(  # Query xlsx_file_contents by resolved path
            "SELECT file_size_bytes, file_mtime FROM xlsx_row_index WHERE file_path = ?",  # SQL select (rows fully stored)
            (str(xlsx_file_path.resolve()),),  # Bind resolved path
        ).fetchone()  # Fetch row
        if row is None:  # Not found in table
            return False  # Not indexed
        return (  # Verify byte size and mtime match disk
            int(row["file_size_bytes"]) == int(stat_result.st_size)  # Match size
            and abs(float(row["file_mtime"]) - float(stat_result.st_mtime))
            < 0.001  # Match mtime
        )  # End of boolean expression

    @synchronized("state_lock")  # Synchronize DB row reads under state_lock
    def get_indexed_xlsx_rows(
        self, xlsx_file_path: Path
    ) -> (
        list[list[tuple[str, ...]]] | None
    ):  # Return stored rows per worksheet for an unchanged indexed file
        """Return stored rows (one list per worksheet) for an unchanged indexed .xlsx file, else None."""  # Method docstring
        if self._closed or not self.is_xlsx_already_indexed(
            xlsx_file_path
        ):  # Require an open DB and a row index matching size and mtime
            return None  # Cache miss; the caller falls back to the workbook
        resolved_path = str(xlsx_file_path.resolve())  # Canonical path used as DB key
        index_row = self.database_connection.execute(  # Read the worksheet count recorded at indexing time
            "SELECT sheet_count FROM xlsx_row_index WHERE file_path = ?",  # SQL select
            (resolved_path,),  # Bind resolved path
        ).fetchone()  # Fetch index row
        if index_row is None:  # Index record vanished
            return None  # Cache miss
        stored_rows = self.database_connection.execute(  # Read all stored rows in worksheet and row order
            "SELECT sheet_index, row_json FROM xlsx_rows WHERE file_path = ? ORDER BY sheet_index, row_number",  # SQL select
            (resolved_path,),  # Bind resolved path
        ).fetchall()  # Fetch all rows
        sheets: list[list[tuple[str, ...]]] = [
            [] for _ in range(int(index_row["sheet_count"]))
        ]  # One list per worksheet, including empty ones
        for stored_row in stored_rows:  # Iterate stored rows in order
            sheets[
                int(stored_row["sheet_index"])
            ].append(  # Append the row to its worksheet list
                tuple(
                    json.loads(str(stored_row["row_json"]))
                )  # Rebuild the row tuple of cell text
            )  # End of append
        return sheets  # Return rows grouped per worksheet

    @synchronized("state_lock")  # Synchronize bulk DB read under state_lock
    def load_valid_export_token_index(
        self,
    ) -> dict[
        str, list[Path]
    ]:  # Build a filename-token index of every valid export recorded in the DB
        """Return {upper-case filename token: [valid export paths]} from one scan of exported_files."""  # Method docstring
        token_index: dict[str, list[Path]] = {}  # Result map from stem token to paths
        if self._closed:  # Return an empty index if the DB is closed
            return token_index  # Nothing to index
        for (
            row
        ) in self.database_connection.execute(  # One pass over every valid file record
            "SELECT file_path FROM exported_files WHERE file_status = 'valid'"  # SQL select
        ):  # Iterate rows lazily
            candidate_path = Path(str(row["file_path"]))  # Convert stored text to Path
            for stem_token in {
                token for token in candidate_path.stem.upper().split("_") if token
            }:  # Distinct tokens of the stem
                token_index.setdefault(stem_token, []).append(
                    candidate_path
                )  # Register the path under each token
        return token_index  # Return the finished index

    @synchronized("state_lock")  # Synchronize QPL number persistence under state_lock
    def save_qpl_numbers(
        self, qpl_numbers: list[str], source_file_path: Path
    ) -> None:  # Store every QPL number parsed from the Published QPL report
        """Replace the qpl_numbers table with the authoritative list parsed from source_file_path."""  # Method docstring
        if self._closed:  # Skip if DB is closed
            return  # Exit early
        now_ts = self._now()  # Capture timestamp once for the batch
        with self.database_connection:  # Commit atomically
            self.database_connection.execute(
                "DELETE FROM qpl_numbers"
            )  # Drop the previous list so removed QPLs disappear
            self.database_connection.executemany(  # Insert every QPL number in one batch
                "INSERT OR REPLACE INTO qpl_numbers (qpl_number, source_file_path, updated_at) VALUES (?, ?, ?)",  # SQL insert
                [
                    (qpl_number, str(source_file_path), now_ts)
                    for qpl_number in qpl_numbers
                ],  # One tuple per QPL number
            )  # End of batch insert
        application_logger.debug(
            "DB write qpl_numbers: %d QPL number(s) from %s.",
            len(qpl_numbers),
            source_file_path.name,
        )  # Log the write

    @synchronized("state_lock")  # Synchronize QPL number lookup under state_lock
    def get_all_qpl_numbers(self) -> list[str]:  # Read every stored QPL number
        """Return all QPL numbers stored in SQLite in insertion order ([] when none)."""  # Method docstring
        if self._closed:  # Return nothing if DB is closed
            return []  # Empty list
        rows = self.database_connection.execute(
            "SELECT qpl_number FROM qpl_numbers ORDER BY rowid"
        ).fetchall()  # Read all QPL numbers
        application_logger.debug(
            "DB read qpl_numbers: %d QPL number(s) found.", len(rows)
        )  # Log the read
        return [str(row["qpl_number"]) for row in rows]  # Plain list of QPL numbers

    @synchronized(
        "state_lock"
    )  # Synchronize supplier CAGE persistence under state_lock
    def save_supplier_cage_codes(
        self, qpl_number: str, cage_codes: list[str], source_file_path: Path
    ) -> None:  # Store the CAGE codes of one supplier report
        """Store cage_codes for qpl_number in cage_codes and qpl_cage_links, and mark the supplier report as parsed."""  # Method docstring
        if self._closed:  # Skip if DB is closed
            return  # Exit early
        now_ts = self._now()  # Capture timestamp once for the batch
        with self.database_connection:  # Commit atomically
            self.database_connection.execute(
                "DELETE FROM qpl_cage_links WHERE qpl_number = ?", (qpl_number,)
            )  # Drop stale links for this QPL
            self.database_connection.executemany(  # Insert every distinct CAGE code
                "INSERT OR IGNORE INTO cage_codes (cage_code, updated_at) VALUES (?, ?)",  # SQL insert
                [
                    (cage_code, now_ts) for cage_code in cage_codes
                ],  # One tuple per CAGE code
            )  # End of CAGE insert
            self.database_connection.executemany(  # Insert every QPL-to-CAGE link
                "INSERT OR REPLACE INTO qpl_cage_links (qpl_number, cage_code, source_file_path, updated_at) VALUES (?, ?, ?, ?)",  # SQL insert
                [
                    (qpl_number, cage_code, str(source_file_path), now_ts)
                    for cage_code in cage_codes
                ],  # One tuple per link
            )  # End of link insert
            self.database_connection.execute(  # Remember that this supplier report was parsed, even if it had no CAGE codes
                "INSERT OR REPLACE INTO qpl_supplier_status (qpl_number, source_file_path, cage_count, updated_at) VALUES (?, ?, ?, ?)",  # SQL upsert
                (
                    qpl_number,
                    str(source_file_path),
                    len(cage_codes),
                    now_ts,
                ),  # Bind QPL, path, count, timestamp
            )  # End of status upsert
        application_logger.debug(
            "DB write qpl_cage_links: QPL %s has %d CAGE code(s) (from %s).",
            qpl_number,
            len(cage_codes),
            source_file_path.name,
        )  # Log the write

    @synchronized("state_lock")  # Synchronize supplier CAGE lookup under state_lock
    def get_cage_codes_for_qpl(
        self, qpl_number: str
    ) -> list[str] | None:  # Read the CAGE codes stored for one QPL number
        """Return the stored CAGE codes for qpl_number ([] if parsed with none), or None if never parsed."""  # Method docstring
        if self._closed:  # Return None if DB is closed
            return None  # Cache miss
        status_row = self.database_connection.execute(  # Check whether this supplier report was parsed
            "SELECT cage_count FROM qpl_supplier_status WHERE qpl_number = ?",
            (qpl_number,),  # SQL select
        ).fetchone()  # Fetch the status row
        if status_row is None:  # Never parsed
            application_logger.debug(
                "DB miss qpl_cage_links: no supplier data stored for QPL %s.",
                qpl_number,
            )  # Log the miss
            return None  # Cache miss
        rows = self.database_connection.execute(  # Read the linked CAGE codes
            "SELECT cage_code FROM qpl_cage_links WHERE qpl_number = ? ORDER BY rowid",
            (qpl_number,),  # SQL select
        ).fetchall()  # Fetch all rows
        application_logger.debug(
            "DB hit qpl_cage_links: QPL %s has %d CAGE code(s).", qpl_number, len(rows)
        )  # Log the hit
        return [str(row["cage_code"]) for row in rows]  # Plain list of CAGE codes

    @synchronized("state_lock")  # Synchronize supplier status lookup under state_lock
    def is_supplier_parsed(
        self, qpl_number: str
    ) -> bool:  # Check whether a supplier report was already parsed into the DB
        """Return True when qpl_number has a qpl_supplier_status record."""  # Method docstring
        if self._closed:  # Return False if DB is closed
            return False  # Not parsed
        return (
            self.database_connection.execute(  # Look up the status row
                "SELECT 1 FROM qpl_supplier_status WHERE qpl_number = ?",
                (qpl_number,),  # SQL select
            ).fetchone()
            is not None
        )  # True when a record exists

    @synchronized("state_lock")  # Synchronize data-source logging under state_lock
    def record_data_source(
        self, stage_name: str, item_label: str, data_source: str, detail: str = ""
    ) -> None:  # Record where an item's data came from
        """Record in data_source_log whether an item came from the 'db', a 'local_file', or the 'server'."""  # Method docstring
        application_logger.debug(
            "DATA SOURCE [%s] %s -> %s %s", stage_name, item_label, data_source, detail
        )  # Always log the decision
        if self._closed:  # Skip DB write if closed
            return  # Exit early
        try:  # This is an audit log only, so a database problem must not stop a worker
            with self.database_connection:  # Commit the insert
                self.database_connection.execute(  # Insert one log row
                    "INSERT INTO data_source_log (run_id, stage_name, item_label, data_source, detail, recorded_at) VALUES (?, ?, ?, ?, ?, ?)",  # SQL insert
                    (
                        self.current_run_id,
                        stage_name,
                        item_label,
                        data_source,
                        detail,
                        self._now(),
                    ),  # Bind values
                )  # End of insert
        except sqlite3.Error as source_log_error:  # Log and continue
            application_logger.error(
                "Could not write data_source_log: %s", source_log_error
            )  # Report the failure

    @staticmethod  # Pure helper without instance state
    def _lock_holder_is_alive(
        process_id: int, host_name: str, heartbeat_epoch: float
    ) -> bool:  # Decide whether a lock row belongs to a live run
        """Return True when the lock holder looks alive: fresh heartbeat and (on this host) an existing process."""  # Method docstring
        if (
            time.time() - heartbeat_epoch > RUN_LOCK_STALE_SECONDS
        ):  # Heartbeat stopped: the holder died
            return False  # Stale
        if (
            host_name == socket.gethostname()
            and sys.platform != "win32"
            and process_id != os.getpid()
        ):  # Same machine: ask the OS whether the process exists
            try:  # Signal 0 only checks existence
                os.kill(process_id, 0)  # Raises when the process is gone
            except ProcessLookupError:  # No such process
                return False  # Holder crashed or was killed
            except OSError:  # Exists but belongs to another user, or cannot be checked
                return True  # Assume alive
        return True  # Fresh heartbeat and no evidence of death

    @synchronized("state_lock")  # Synchronize run lock acquisition under state_lock
    def acquire_db_run_lock(
        self, lock_name: str
    ) -> None:  # Take the DB run lock atomically before the run starts
        """Write the 'locked' row, or raise PreflightError when a live run already holds the lock."""  # Method docstring
        if self._closed:  # Skip if DB is closed
            return  # Exit early
        connection = self.database_connection  # Local alias
        connection.commit()  # Make sure no implicit transaction is open
        connection.execute(
            "BEGIN IMMEDIATE"
        )  # Take SQLite's write lock so check-and-set is atomic across processes
        try:  # Roll back on any failure
            existing_row = connection.execute(  # Look for the current lock row
                "SELECT process_id, host_name, locked_at, heartbeat_epoch FROM run_lock WHERE lock_name = ?",
                (lock_name,),  # SQL select
            ).fetchone()  # Fetch the row
            if existing_row is not None:  # Someone locked before
                holder_description = f"pid {existing_row['process_id']} on {existing_row['host_name']}, locked at {existing_row['locked_at']}"  # Human-readable holder
                if self._lock_holder_is_alive(  # Is that run still alive?
                    int(existing_row["process_id"]),
                    str(existing_row["host_name"]),
                    float(existing_row["heartbeat_epoch"]),  # Holder details
                ):  # Alive: refuse to start
                    raise PreflightError(
                        f"Another instance is running ({holder_description}); lock row {lock_name!r} in table run_lock."
                    )  # Abort startup
                application_logger.warning(
                    "Stale run_lock row replaced: %s never released it (killed or crashed).",
                    holder_description,
                )  # Report the takeover
            connection.execute(  # Write the locked row
                "INSERT OR REPLACE INTO run_lock (lock_name, process_id, host_name, locked_at, heartbeat_epoch) VALUES (?, ?, ?, ?, ?)",  # SQL upsert
                (
                    lock_name,
                    os.getpid(),
                    socket.gethostname(),
                    self._now(),
                    time.time(),
                ),  # Bind lock name, pid, host, time, heartbeat
            )  # End of upsert
            connection.commit()  # Publish the lock to other processes
        except BaseException:  # Includes PreflightError and Ctrl+C
            connection.rollback()  # Leave the DB unchanged
            raise  # Propagate
        self.run_lock_name = lock_name  # Remember that this process holds the lock
        self.lock_stop_event = (
            threading.Event()
        )  # Event that stops the heartbeat thread
        self.lock_heartbeat_thread = threading.Thread(  # Daemon thread refreshing the lock row while the run lives
            target=self._lock_heartbeat_loop,
            args=(lock_name, self.lock_stop_event),
            name="db-lock-heartbeat",
            daemon=True,  # Thread settings
        )  # End of Thread
        self.lock_heartbeat_thread.start()  # Start refreshing
        application_logger.debug(
            "DB write run_lock: LOCKED %s by pid %d.", lock_name, os.getpid()
        )  # Log the write

    def _lock_heartbeat_loop(
        self, lock_name: str, stop_event: threading.Event
    ) -> None:  # Refresh the lock row until stopped
        """Update the lock heartbeat every RUN_LOCK_HEARTBEAT_SECONDS until stop_event is set."""  # Method docstring
        while not stop_event.wait(
            RUN_LOCK_HEARTBEAT_SECONDS
        ):  # Sleep, wake early when stopped
            try:  # Never let the heartbeat thread die
                self.touch_db_run_lock(lock_name)  # Refresh the row
            except sqlite3.Error as heartbeat_error:  # Log and keep trying
                application_logger.warning(
                    "Could not refresh the DB lock heartbeat: %s", heartbeat_error
                )  # Report the failure

    @synchronized("state_lock")  # Synchronize heartbeat writes under state_lock
    def touch_db_run_lock(
        self, lock_name: str
    ) -> None:  # Refresh this process's lock row
        """Set heartbeat_epoch to now for our own lock row, recreating the row if the DB was replaced."""  # Method docstring
        if self._closed:  # Nothing to do when closed
            return  # Exit early
        with self.database_connection:  # Commit atomically
            cursor = self.database_connection.execute(  # Refresh only our own row
                "UPDATE run_lock SET heartbeat_epoch = ? WHERE lock_name = ? AND process_id = ?",
                (time.time(), lock_name, os.getpid()),  # SQL update
            )  # End of update
            if cursor.rowcount == 0:  # The row vanished (database replaced)
                self.database_connection.execute(  # Recreate it unless somebody else now owns the lock
                    "INSERT OR IGNORE INTO run_lock (lock_name, process_id, host_name, locked_at, heartbeat_epoch) VALUES (?, ?, ?, ?, ?)",  # SQL insert
                    (
                        lock_name,
                        os.getpid(),
                        socket.gethostname(),
                        self._now(),
                        time.time(),
                    ),  # Bind values
                )  # End of insert

    def release_db_run_lock(
        self, lock_name: str
    ) -> None:  # Stop the heartbeat and remove the "locked" row when the run ends
        """Stop the heartbeat thread, then delete our run_lock row; failures are logged, never raised."""  # Method docstring
        if (
            self.lock_stop_event is not None
        ):  # Stop refreshing first (outside state_lock to avoid a join deadlock)
            self.lock_stop_event.set()  # Wake the heartbeat thread
            if self.lock_heartbeat_thread is not None:  # Wait for it briefly
                self.lock_heartbeat_thread.join(timeout=5.0)  # Join with a cap
            self.lock_stop_event = None  # Forget the event
            self.lock_heartbeat_thread = None  # Forget the thread
        self._delete_run_lock_row(lock_name)  # Remove the row
        self.run_lock_name = None  # This process no longer holds the lock

    @synchronized("state_lock")  # Synchronize run lock row removal under state_lock
    def _delete_run_lock_row(self, lock_name: str) -> None:  # Delete our own lock row
        """Delete the run_lock row for lock_name if it belongs to this process."""  # Method docstring
        if self._closed:  # Nothing to do if DB is closed
            return  # Exit early
        try:  # Removal problems must not mask the real outcome of the run
            with self.database_connection:  # Commit atomically
                self.database_connection.execute(  # Delete only our own row
                    "DELETE FROM run_lock WHERE lock_name = ? AND process_id = ?",
                    (lock_name, os.getpid()),  # SQL delete
                )  # End of delete
            application_logger.debug(
                "DB write run_lock: UNLOCKED %s (row removed).", lock_name
            )  # Log the removal
        except sqlite3.Error as delete_error:  # Log and continue
            application_logger.error(
                "Could not remove the run_lock row: %s", delete_error
            )  # Report the failure

    @synchronized("state_lock")  # Synchronize named worksheet reads under state_lock
    def get_indexed_xlsx_named_sheets(
        self, xlsx_file_path: Path
    ) -> (
        list[tuple[str, list[tuple[str, ...]]]] | None
    ):  # Return (sheet name, rows) for an unchanged indexed workbook
        """Return stored (sheet name, rows) pairs for an unchanged indexed .xlsx file, else None."""  # Method docstring
        if self._closed or not self.is_xlsx_already_indexed(
            xlsx_file_path
        ):  # Require an open DB and a matching row index
            return None  # Cache miss
        resolved_path = str(xlsx_file_path.resolve())  # Canonical path used as DB key
        stored_rows = self.database_connection.execute(  # Read all stored rows in worksheet and row order
            "SELECT sheet_index, sheet_name, row_json FROM xlsx_rows WHERE file_path = ? ORDER BY sheet_index, row_number",
            (resolved_path,),  # SQL select
        ).fetchall()  # Fetch all rows
        sheets: dict[int, tuple[str, list[tuple[str, ...]]]] = (
            {}
        )  # Worksheet position -> (name, rows)
        for stored_row in stored_rows:  # Group rows per worksheet
            sheet_position = int(stored_row["sheet_index"])  # Worksheet position
            sheets.setdefault(sheet_position, (str(stored_row["sheet_name"]), []))[
                1
            ].append(
                tuple(json.loads(str(stored_row["row_json"])))
            )  # Append the rebuilt row
        return [sheets[position] for position in sorted(sheets)]  # Worksheets in order

    @synchronized("state_lock")  # Synchronize designation status reads under state_lock
    def is_designation_file_parsed(
        self, xlsx_file_path: Path
    ) -> bool:  # Check whether a CAGE report was already parsed for designations
        """Return True when designation_file_status matches the file's current size and mtime."""  # Method docstring
        if self._closed:  # Closed DB cannot answer
            return False  # Not parsed
        row = self.database_connection.execute(  # Look up the file's status row
            "SELECT file_size_bytes, file_mtime FROM designation_file_status WHERE source_file_path = ?",
            (str(xlsx_file_path.resolve()),),  # SQL select
        ).fetchone()  # Fetch the row
        if row is None:  # Never parsed
            return False  # Parse it
        try:  # The file may have disappeared
            stat_result = xlsx_file_path.stat()  # Current size and mtime
        except OSError:  # Missing file
            return False  # Parse (and fail) later
        return (
            int(row["file_size_bytes"]) == int(stat_result.st_size)
            and abs(float(row["file_mtime"]) - float(stat_result.st_mtime)) < 1e-6
        )  # Unchanged since parsing

    @synchronized("state_lock")  # Synchronize designation writes under state_lock
    def save_designation_entries(  # Store every designation/NSN entry of one CAGE report file
        self,  # Self reference
        xlsx_file_path: Path,  # The parsed workbook
        file_status: str,  # 'parsed', 'no_rows', or 'no_headers'
        status_detail: str,  # Human-readable detail
        cage_code: str,  # CAGE code from the file name
        qpl_label: str,  # QPL label from the file name
        file_entries: list[tuple[str, "DesignationEntry"]],  # (sheet name, entry) pairs
    ) -> None:  # Returns None
        """Replace this file's sources, insert new distinct designation/NSN records, drop orphans, and mark the file parsed."""  # Method docstring
        if self._closed:  # Skip if DB is closed
            return  # Exit early
        resolved_path = str(xlsx_file_path.resolve())  # Canonical path used as DB key
        stat_result = xlsx_file_path.stat()  # Size and mtime recorded with the status
        now_ts = self._now()  # Timestamp for all rows
        with self.database_connection:  # One transaction per file
            self.database_connection.execute(
                "DELETE FROM designation_nsn_sources WHERE source_file_path = ?",
                (resolved_path,),
            )  # Forget this file's old rows
            for sheet_name, entry in file_entries:  # Store each entry
                designation_key = normalize_designation_key(
                    entry.designation
                )  # Duplicate key for the designation
                nsn_key = normalize_nsn_key(entry.nsn)  # Duplicate key for the NSN
                self.database_connection.execute(  # Insert the pair once; the first-seen original text is kept
                    "INSERT OR IGNORE INTO designation_nsn_records (designation_key, nsn_key, government_designation, nsn, first_seen_file, updated_at) VALUES (?, ?, ?, ?, ?, ?)",  # SQL insert
                    (
                        designation_key,
                        nsn_key,
                        entry.designation,
                        entry.nsn,
                        resolved_path,
                        now_ts,
                    ),  # Bind values
                )  # End of record insert
                self.database_connection.execute(  # Record where this occurrence came from
                    "INSERT OR IGNORE INTO designation_nsn_sources (designation_key, nsn_key, cage_code, qpl_label, source_file_path, sheet_name, row_number, designation_cell_original, nsn_cell_original) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",  # SQL insert
                    (
                        designation_key,
                        nsn_key,
                        cage_code,
                        qpl_label,
                        resolved_path,
                        sheet_name,
                        entry.row_number,
                        entry.designation_cell,
                        entry.nsn_cell,
                    ),  # Bind values
                )  # End of source insert
            self.database_connection.execute(  # Remove pairs that no file supports any more (a changed file no longer lists them)
                "DELETE FROM designation_nsn_records WHERE NOT EXISTS (SELECT 1 FROM designation_nsn_sources s WHERE s.designation_key = designation_nsn_records.designation_key AND s.nsn_key = designation_nsn_records.nsn_key)"  # SQL delete
            )  # End of orphan cleanup
            self.database_connection.execute(  # Mark the file as parsed for its current size and mtime
                "INSERT OR REPLACE INTO designation_file_status (source_file_path, file_size_bytes, file_mtime, status, record_count, detail, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?)",  # SQL upsert
                (
                    resolved_path,
                    int(stat_result.st_size),
                    float(stat_result.st_mtime),
                    file_status,
                    len(file_entries),
                    status_detail,
                    now_ts,
                ),  # Bind values
            )  # End of status upsert
        application_logger.debug(
            "DB write designation_nsn: %s -> %s (%d entries).",
            xlsx_file_path.name,
            file_status,
            len(file_entries),
        )  # Log the write

    @synchronized("state_lock")  # Synchronize designation totals under state_lock
    def get_designation_summary(
        self,
    ) -> dict[str, Any]:  # Totals of the compiled designation/NSN data
        """Return counts of distinct designations, distinct NSNs, pairs, and files per status."""  # Method docstring
        if self._closed:  # Closed DB cannot answer
            return {
                "designations": 0,
                "nsns": 0,
                "pairs": 0,
                "files_by_status": {},
            }  # Empty summary
        totals = self.database_connection.execute(  # Count distinct values in one query
            "SELECT COUNT(DISTINCT designation_key) AS designations, COUNT(DISTINCT CASE WHEN nsn_key <> '' THEN nsn_key END) AS nsns, COUNT(*) AS pairs FROM designation_nsn_records"  # SQL select
        ).fetchone()  # Fetch the totals
        status_rows = self.database_connection.execute(  # Count files per parse status
            "SELECT status, COUNT(*) AS file_count FROM designation_file_status GROUP BY status ORDER BY status"  # SQL select
        ).fetchall()  # Fetch the rows
        return {  # Assemble the summary
            "designations": int(totals["designations"]),  # Distinct designations
            "nsns": int(totals["nsns"]),  # Distinct NSNs
            "pairs": int(totals["pairs"]),  # Distinct designation+NSN pairs
            "files_by_status": {
                str(row["status"]): int(row["file_count"]) for row in status_rows
            },  # Files per status
        }  # End of summary

    @synchronized("state_lock")  # Synchronize CAGE+QPL DB check under state_lock
    def has_cage_qpl_in_db(
        self, target_cage_code: str, qpl_option_label: str
    ) -> bool:  # Check DB for valid CAGE+QPL exports
        """Return True if a valid file for EVERY export format exists for this exact CAGE code and QPL."""  # Method docstring
        if self._closed:  # Return False if DB is closed
            return False  # Not found
        clean_cage = sanitize_filename_segment(
            target_cage_code
        ).upper()  # Sanitize CAGE token
        if not clean_cage or not sanitize_filename_segment(
            qpl_option_label
        ):  # Reject blank identifiers
            return False  # Invalid inputs
        cursor = self.database_connection.execute(  # Query valid files containing the CAGE code
            "SELECT file_path FROM exported_files WHERE file_status = 'valid' AND UPPER(file_path) LIKE ?",  # SQL select
            (f"%{clean_cage}%",),  # Wildcard filter on CAGE token
        )  # End of execute
        found_extensions: set[str] = (
            set()
        )  # Track matched file extensions (.xlsx, .pdf)
        for row in cursor.fetchall():  # Iterate candidate DB file paths
            candidate_path = Path(str(row["file_path"]))  # Convert string path to Path
            if candidate_path.exists() and is_cage_report_stem_match(  # Confirm file exists and stem matches exact CAGE+QPL
                candidate_path.stem,
                target_cage_code,
                qpl_option_label,  # Pass stem, CAGE code, and QPL label
            ):  # Match confirmed
                found_extensions.add(
                    candidate_path.suffix.lower()
                )  # Record normalized extension
        return all(  # Require every configured export format (.xlsx and .pdf) to be present
            export_format.file_extension in found_extensions  # Check extension presence
            for export_format in REQUIRED_FORMATS_TO_SKIP_SERVER  # Iterate the formats that make a server call unnecessary
        )  # End of all() check

    @synchronized("state_lock")  # Synchronize DB shutdown under state_lock
    def close_connection(
        self, compact: bool = True
    ) -> None:  # Compact (optionally) and close the single SQLite database file cleanly
        """Run VACUUM to compact the single database file and close cleanly."""  # Method docstring
        if self._closed:  # Guard against duplicate close calls
            return  # Exit early
        self._closed = True  # Mark store as closed
        try:  # Compact database in-place so everything stays in one clean file (skipped when another run owns the DB)
            if compact:  # Only compact when this process held the run lock
                self.database_connection.execute(
                    "VACUUM;"
                )  # Rebuild and compact SQLite file
        except sqlite3.Error as vacuum_err:  # Log but do not fail on VACUUM error
            application_logger.debug(  # Emit debug log
                "Ignored error during SQLite VACUUM: %s", vacuum_err  # Log error detail
            )  # End of debug log
        try:  # Close SQLite connection
            self.database_connection.close()  # Close handle
        except sqlite3.Error as close_err:  # Ignore close errors during teardown
            application_logger.debug(  # Emit debug log
                "Ignored error closing SQLite connection: %s",
                close_err,  # Log error detail
            )  # End of debug log


sqlite_state_store: SqliteStateStore | None = (
    None  # Global reference to active SqliteStateStore
)


# ------------------------------------------------------------------------------ # Section divider: progress tracking
# In-memory progress tracking # Section title: progress reporting
# ------------------------------------------------------------------------------ # Section divider: progress tracking
@dataclass  # Dataclass holding counters for one workflow stage
class StageProgress:  # Tracks total, completed, skipped, failed, and ongoing items per stage
    """Track item counts and active item state for a single workflow stage."""  # Class docstring

    stage_name: str  # Human-readable stage title
    total_items: int | None = None  # Total items in stage once known
    completed_count: int = 0  # Count of items newly exported in this run
    skipped_count: int = 0  # Count of items satisfied from DB or local disk
    failed_count: int = 0  # Count of items that failed after retries
    ongoing_item_labels: set[str] = field(
        default_factory=set
    )  # Set of currently executing item labels
    failed_item_labels: list[str] = field(
        default_factory=list
    )  # Ordered list of failed item labels

    @property  # Computed property for active worker item count
    def ongoing_count(self) -> int:  # Return count of currently running items
        return len(self.ongoing_item_labels)  # Length of ongoing set

    @property  # Computed property for total resolved items
    def successful_count(
        self,
    ) -> int:  # Return sum of newly completed and cached/skipped items
        return self.completed_count + self.skipped_count  # Sum completed and skipped

    @property  # Computed property for remaining unstarted items
    def pending_count(self) -> int | None:  # Return number of items not yet started
        if self.total_items is None:  # Total unknown until prior stage finishes
            return None  # Unknown pending count
        accounted_items = (
            self.successful_count + self.failed_count + self.ongoing_count
        )  # Sum all accounted items
        return max(self.total_items - accounted_items, 0)  # Clamp pending count at zero

    @property  # Computed property for human-readable stage status label
    def stage_status_label(self) -> str:  # Return status banner for progress table
        if self.total_items is None:  # Stage not yet initialized
            return "NOT STARTED"  # Status label
        if (
            self.ongoing_item_labels
        ):  # At least one worker is actively processing an item
            return "IN PROGRESS"  # Status label
        if (
            self.successful_count + self.failed_count >= self.total_items
        ):  # All items accounted for
            return (
                "DONE WITH FAILURES" if self.failed_count else "DONE"
            )  # Status label reflecting any failures
        if (
            self.successful_count + self.failed_count == 0
        ):  # Total known but zero processed yet
            return "PENDING"  # Status label
        return "IN PROGRESS"  # Otherwise stage is underway


class ProgressTracker:  # Thread-safe progress aggregator and console summary printer
    """Maintain progress across all workflow stages and print summaries to the console."""  # Class docstring

    def __init__(self) -> None:  # Initialize stage progress map and start timer
        self.progress_lock = (
            threading.RLock()
        )  # Reentrant lock protecting progress counters
        self.stage_progress_map = (
            {  # Dictionary mapping stage name to StageProgress instance
                name: StageProgress(stage_name=name)
                for name in PROGRESS_STAGE_NAMES  # Create entry per stage
            }
        )  # End of stage_progress_map
        self.workflow_start_time = (
            time.monotonic()
        )  # Monotonic start timestamp for ETA calculation
        self.workflow_state = "STARTING"  # Current high-level workflow state string

    @synchronized("progress_lock")  # Synchronize state string update
    def set_workflow_state(
        self, workflow_state: str
    ) -> None:  # Update overall workflow state banner
        self.workflow_state = workflow_state  # Assign new state label

    @synchronized("progress_lock")  # Synchronize stage total assignment
    def set_stage_total(
        self, stage_name: str, total_items: int
    ) -> None:  # Set expected item count for a stage
        self.stage_progress_map[stage_name].total_items = (
            total_items  # Store total_items on StageProgress
        )

    @synchronized("progress_lock")  # Synchronize item start recording
    def begin_stage_item(
        self, stage_name: str, item_label: str
    ) -> None:  # Mark item as ongoing in memory and DB
        self.stage_progress_map[stage_name].ongoing_item_labels.add(
            item_label
        )  # Add to ongoing set
        if sqlite_state_store is not None:  # Persist ongoing status in SQLite
            sqlite_state_store.record_item_status(
                stage_name, item_label, "ongoing"
            )  # Update DB row

    @synchronized("progress_lock")  # Synchronize item completion recording
    def finish_stage_item(  # Mark item as completed, skipped, or failed in memory and SQLite
        self,  # Self reference
        stage_name: str,  # Stage name
        outcome_label: str,  # Outcome ('completed', 'skipped', or 'failed')
        item_label: str,  # Item identifier
        attempt_count: int = 0,  # Attempts used
        error_message: str = "",  # Failure detail if failed
    ) -> None:  # Returns None
        stage_entry = self.stage_progress_map[
            stage_name
        ]  # Look up StageProgress record
        stage_entry.ongoing_item_labels.discard(item_label)  # Remove from ongoing set
        if outcome_label == "completed":  # Item newly exported from server
            stage_entry.completed_count += 1  # Increment completed counter
        elif outcome_label == "skipped":  # Item served from DB or local disk
            stage_entry.skipped_count += 1  # Increment skipped counter
        else:  # Item failed after retries
            stage_entry.failed_count += 1  # Increment failed counter
            stage_entry.failed_item_labels.append(
                item_label
            )  # Record failed item label
        if (
            sqlite_state_store is not None and item_label
        ):  # Persist final item state in SQLite
            normalized_status = (  # Normalize status string for DB
                outcome_label
                if outcome_label in ("completed", "skipped")
                else "failed"  # Map unknown labels to failed
            )  # End of normalized_status
            sqlite_state_store.record_item_status(  # Upsert status in SQLite
                stage_name,  # Stage name
                item_label,  # Item label
                normalized_status,  # Normalized status
                attempt_count=attempt_count,  # Attempt count
                error_message=error_message,  # Error message
            )  # End of record_item_status

    @synchronized("progress_lock")  # Synchronize failure sum calculation
    def total_failed_count(self) -> int:  # Return total failed items across all stages
        return sum(  # Sum failed_count across every stage
            stage_entry.failed_count
            for stage_entry in self.stage_progress_map.values()  # Iterate stage entries
        )  # End of sum

    @synchronized("progress_lock")  # Synchronize percentage calculation
    def compute_overall_percent(
        self,
    ) -> float:  # Compute percentage of known work completed
        known_total_items = sum(  # Sum totals of stages whose total is known
            stage_entry.total_items  # Stage total
            for stage_entry in self.stage_progress_map.values()  # Iterate stages
            if stage_entry.total_items is not None  # Include only initialized stages
        )  # End of sum
        if known_total_items == 0:  # Avoid division by zero
            return 0.0  # Return 0%
        done_items = sum(  # Sum completed + skipped items across all stages
            stage_entry.successful_count  # Stage successful count
            for stage_entry in self.stage_progress_map.values()  # Iterate stages
        )  # End of sum
        return 100.0 * done_items / known_total_items  # Return percentage

    @synchronized("progress_lock")  # Synchronize ETA estimation
    def estimate_remaining_seconds(
        self,
    ) -> float | None:  # Estimate remaining wall-clock seconds from throughput
        newly_exported_count = sum(  # Sum items actually downloaded in this session
            stage_entry.completed_count  # Stage newly completed count
            for stage_entry in self.stage_progress_map.values()  # Iterate stages
        )  # End of sum
        if (
            newly_exported_count == 0
        ):  # Cannot estimate rate before first download finishes
            return None  # Unknown ETA
        remaining_items_count = sum(  # Sum pending and ongoing items across stages
            (stage_entry.pending_count or 0)
            + stage_entry.ongoing_count  # Pending + active items
            for stage_entry in self.stage_progress_map.values()  # Iterate stages
        )  # End of sum
        elapsed_seconds = (
            time.monotonic() - self.workflow_start_time
        )  # Compute elapsed runtime
        return (
            elapsed_seconds / newly_exported_count
        ) * remaining_items_count  # Extrapolate remaining time

    @synchronized("progress_lock")  # Synchronize progress table formatting
    def render_progress_lines(
        self,
    ) -> list[str]:  # Render formatted console lines summarizing progress
        report_lines = [  # Initialize header lines
            f"PROGRESS REPORT ({datetime.now().strftime('%Y-%m-%d %H:%M:%S')}) - state: {self.workflow_state}",  # Timestamped banner
            f"{'Stage':<26}{'Status':<20}{'Done':>6}{'Skipped':>9}{'Failed':>8}{'Ongoing':>9}{'Pending':>9}{'Total':>7}",  # Column headers
        ]  # End of report_lines init
        for stage_entry in self.stage_progress_map.values():  # Append one row per stage
            total_display = (  # Format total items or '?' if unknown
                "?"
                if stage_entry.total_items is None
                else str(stage_entry.total_items)  # Total string
            )  # End of total_display
            pending_display = (  # Format pending items or '?' if unknown
                "?"  # Placeholder when total unknown
                if stage_entry.pending_count is None  # Check None
                else str(stage_entry.pending_count)  # Pending count string
            )  # End of pending_display
            report_lines.append(  # Format aligned stage row
                f"{stage_entry.stage_name:<26}{stage_entry.stage_status_label:<20}"  # Stage name and status
                f"{stage_entry.completed_count:>6}{stage_entry.skipped_count:>9}{stage_entry.failed_count:>8}"  # Done/Skipped/Failed
                f"{stage_entry.ongoing_count:>9}{pending_display:>9}{total_display:>7}"  # Ongoing/Pending/Total
            )  # End of append
        total_successful = sum(  # Sum all completed and skipped items
            stage_entry.successful_count  # Successful count
            for stage_entry in self.stage_progress_map.values()  # Iterate stages
        )  # End of sum
        total_known = sum(  # Sum all known stage totals
            stage_entry.total_items  # Stage total
            for stage_entry in self.stage_progress_map.values()  # Iterate stages
            if stage_entry.total_items is not None  # Filter unknown totals
        )  # End of sum
        remaining_seconds = self.estimate_remaining_seconds()  # Compute ETA in seconds
        remaining_display = (  # Format ETA string
            "n/a"  # Fallback when ETA unavailable
            if remaining_seconds is None  # Check None
            else format_duration_hms(remaining_seconds)  # Format HH:MM:SS
        )  # End of remaining_display
        report_lines.append(  # Append overall summary line
            f"Overall: {total_successful}/{total_known} done ({self.compute_overall_percent():.1f}% of known work), "  # Progress fraction
            f"{self.total_failed_count()} failed, elapsed {format_duration_hms(time.monotonic() - self.workflow_start_time)}, "  # Failures & elapsed
            f"est. remaining {remaining_display}"  # Estimated remaining duration
        )  # End of overall line
        for (
            stage_entry
        ) in (
            self.stage_progress_map.values()
        ):  # Append active and failed item lists if non-empty
            if stage_entry.ongoing_item_labels:  # List ongoing items for visibility
                report_lines.append(  # Append ongoing line
                    f"Ongoing: {stage_entry.stage_name} -> {', '.join(sorted(stage_entry.ongoing_item_labels))}"  # Sorted active labels
                )  # End of ongoing line
            if stage_entry.failed_item_labels:  # List failed items for visibility
                report_lines.append(  # Append failed line
                    f"Failed in {stage_entry.stage_name}: {', '.join(stage_entry.failed_item_labels)}"  # Failed labels
                )  # End of failed line
        return report_lines  # Return rendered lines

    def publish_progress(
        self, full_report: bool = True
    ) -> None:  # Log either full table or single Overall summary line
        report_lines = self.render_progress_lines()  # Render current lines
        if full_report:  # Log full multi-line report
            for line_text in report_lines:  # Iterate lines
                application_logger.info(line_text)  # Emit info log per line
        else:  # Log compact one-line progress update
            application_logger.info(  # Emit Overall summary line
                next(
                    line for line in report_lines if line.startswith("Overall:")
                )  # Extract Overall line
            )  # End of info log


progress_tracker = ProgressTracker()  # Global ProgressTracker instance


# ------------------------------------------------------------------------------ # Section divider: configuration
# Script-defined settings # Section title: configuration dataclass
# ------------------------------------------------------------------------------ # Section divider: configuration
@dataclass(frozen=True)  # Immutable dataclass storing all runtime parameters
class AutomationSettings:  # Central configuration object passed across workflow functions
    """Immutable container holding all script-defined configuration values."""  # Class docstring

    home_page_url: str  # Root URL of the DLA QPL portal
    published_report_option_value: str  # Option value for Published QPL report
    supplier_report_option_value: str  # Option value for Suppliers by QPL Number report
    qpl_header_pattern: str  # Regex matching the QPL number column header in Excel
    cage_report_option_value: (
        str  # Option value for Manufacturer Designation by CAGE Code report
    )
    cage_label_pattern: str  # Regex matching CAGE code label cells in Excel
    record_count_label_pattern: (
        str  # Regex matching Total Record Count label cells in Excel
    )
    cage_code_pattern: str  # Regex validating 5-character alphanumeric CAGE codes
    max_qpl_choices_per_cage_code: int  # Cap on QPL options processed per CAGE code
    output_directory: Path  # Directory storing .xlsx, .pdf, and qpl_exporter.sqlite
    date_stamp: str  # Optional date suffix appended to export filenames
    navigation_timeout_milliseconds: int  # Playwright page navigation timeout in ms
    element_timeout_milliseconds: int  # Playwright element visibility timeout in ms
    report_render_timeout_milliseconds: int  # ReportViewer rendering timeout in ms
    export_timeout_milliseconds: int  # Export HTTP request/download timeout in ms
    export_menu_attempts: int  # Max clicks to open the ReportViewer Export dropdown
    export_menu_attempt_timeout_milliseconds: (
        int  # Wait per attempt for export menu link visibility
    )
    headless: bool  # Whether Chromium runs in headless mode
    browser_launch_timeout_milliseconds: int  # Chromium launch timeout in ms
    proxy_server: str  # Optional HTTP/HTTPS proxy URL
    connectivity_probe_timeout_seconds: int  # Timeout for HTTP/TCP connectivity checks
    max_item_attempts: int  # Max retries per item before marking failed
    retry_backoff_base_seconds: float  # Initial exponential backoff delay in seconds
    retry_backoff_cap_seconds: float  # Maximum backoff delay between retries in seconds
    max_item_seconds: int  # Per-item time budget in seconds for Stage 1 & 2
    cage_code_max_seconds: int  # Per-CAGE-code time budget in seconds for Stage 3
    delay_between_items_min_seconds: (
        float  # Minimum polite pause between items per worker
    )
    delay_between_items_max_seconds: (
        float  # Maximum polite pause between items per worker
    )
    outage_poll_initial_seconds: int  # Initial polling interval during network outage
    outage_poll_cap_seconds: int  # Maximum polling interval during network outage
    max_outage_wait_seconds: int  # Maximum total time to wait for network recovery
    outage_recovery_confirmations: (
        int  # Consecutive healthy probes required to resume after outage
    )
    circuit_breaker_failure_threshold: (
        int  # Consecutive failures before tripping circuit breaker cooldown
    )
    circuit_breaker_cooldown_seconds: (
        int  # Cooldown pause duration when circuit breaker trips
    )
    circuit_breaker_max_trips: int  # Max cooldown trips before aborting run
    min_free_disk_megabytes: int  # Minimum required free disk space in MB
    max_consecutive_browser_restarts: (
        int  # Max consecutive browser crash restarts before aborting
    )

    console_log_level: str  # Logging verbosity level for stdout
    check_pdf_end_marker: bool  # Whether to verify trailing %%EOF marker in PDFs
    file_load_timeout_seconds: (
        float  # Timeout in seconds for local file read/validation operations
    )
    file_load_max_attempts: int  # Max retries for local file read/validation operations
    file_load_retry_delay_seconds: float  # Pause between local file retry attempts
    max_concurrent_workers: int  # Maximum parallel worker threads (default 2, up to 10)
    worker_start_stagger_seconds: float  # Stagger delay between starting worker threads


def build_automation_settings() -> (
    AutomationSettings
):  # Construct default AutomationSettings
    """Return script-defined settings."""  # Function docstring
    return AutomationSettings(  # Instantiate immutable AutomationSettings
        home_page_url="https://qpldocs.dla.mil/",  # DLA QPL portal URL
        published_report_option_value="ReportPublishedQDS.rdlc",  # RDLC value for Published QPL
        supplier_report_option_value="ReportManufacturersByQpl.rdlc",  # RDLC value for Suppliers by QPL
        qpl_header_pattern=r"QPL\s*(number|no\.?|num|#)?\s*:?",  # Header regex for QPL column
        cage_report_option_value="ReportMfgPartsByCageCode.rdlc",  # RDLC value for CAGE report
        cage_label_pattern=r"(CAGE|Cage)\s*code\s*:?",  # Cell label regex for CAGE code
        record_count_label_pattern=r"Total\s+Record\s+Count\s*:?",  # Cell label regex for record count
        cage_code_pattern=r"[A-Z0-9]{5}",  # 5-character alphanumeric CAGE format
        max_qpl_choices_per_cage_code=200,  # Max QPL options per CAGE code
        output_directory=Path(__file__).resolve().parent
        / "downloads",  # Downloads folder alongside script
        date_stamp="",  # Empty date stamp for deterministic resume filenames
        navigation_timeout_milliseconds=30_000,  # 30s navigation timeout
        element_timeout_milliseconds=30_000,  # 30s element visibility timeout
        report_render_timeout_milliseconds=30_000,  # 30s ReportViewer render timeout
        export_timeout_milliseconds=30_000,  # 30s export download timeout
        export_menu_attempts=3,  # 3 attempts to open Export menu
        export_menu_attempt_timeout_milliseconds=5_000,  # 5s wait per Export menu click
        headless=RUN_CHROME_HEADLESS,  # Headless setting (edit RUN_CHROME_HEADLESS at the top of the file)
        browser_launch_timeout_milliseconds=30_000,  # 30s Chromium launch timeout
        proxy_server="",  # No proxy by default
        connectivity_probe_timeout_seconds=15,  # 15s connectivity probe timeout
        max_item_attempts=3,  # Up to 3 attempts per item
        retry_backoff_base_seconds=2.0,  # 2s initial retry backoff
        retry_backoff_cap_seconds=10.0,  # 10s max retry backoff
        max_item_seconds=90,  # 90s cap per QPL item
        cage_code_max_seconds=1800,  # 30m cap per CAGE code (may span multiple QPLs)
        delay_between_items_min_seconds=0.5,  # 0.5s min inter-item delay
        delay_between_items_max_seconds=2.0,  # 2.0s max inter-item delay
        outage_poll_initial_seconds=15,  # 15s initial outage poll interval
        outage_poll_cap_seconds=300,  # 5m max outage poll interval
        max_outage_wait_seconds=6 * 3600,  # 6h max outage wait
        outage_recovery_confirmations=2,  # 2 consecutive healthy checks required
        circuit_breaker_failure_threshold=8,  # Trip breaker after 8 consecutive failures
        circuit_breaker_cooldown_seconds=600,  # 10m cooldown per trip
        circuit_breaker_max_trips=3,  # Abort after 3 breaker trips
        min_free_disk_megabytes=500,  # Require at least 500 MB free space
        max_consecutive_browser_restarts=10,  # Abort after 10 consecutive browser crashes
        console_log_level="DEBUG",  # Verbose console logging level
        check_pdf_end_marker=True,  # Verify %%EOF marker on PDFs
        file_load_timeout_seconds=FILE_LOAD_TIMEOUT_SECONDS,  # 30s local file load timeout
        file_load_max_attempts=FILE_LOAD_MAX_ATTEMPTS,  # 3 local file load attempts
        file_load_retry_delay_seconds=2.0,  # 2s retry delay on local file I/O
        max_concurrent_workers=max(
            1, min(MAX_CONCURRENT_WORKERS, 10)
        ),  # Parallel browsers (edit MAX_CONCURRENT_WORKERS at the top of the file)
        worker_start_stagger_seconds=0.5,  # 0.5s stagger between worker launches
    )  # End of AutomationSettings instantiation


def configure_console_logging(
    settings: AutomationSettings,
) -> None:  # Set up stdout-only logging (no log files written)
    """Configure console-only logging to stdout, honoring settings.console_log_level, with thread names."""  # Function docstring
    logging.raiseExceptions = (
        False  # Prevent logging handler errors from crashing workers
    )
    log_level = getattr(
        logging, settings.console_log_level.upper(), logging.DEBUG
    )  # Resolve numeric log level
    log_formatter = logging.Formatter(  # Create timestamp + level + thread formatter
        "%(asctime)s - %(levelname)s - [%(threadName)s] - %(message)s",  # Format template
        "%Y-%m-%d %H:%M:%S",  # Timestamp format
    )  # End of Formatter
    stdout_handler = logging.StreamHandler(
        sys.stdout
    )  # Stream logs exclusively to stdout
    stdout_handler.setFormatter(log_formatter)  # Attach formatter to handler
    stdout_handler.setLevel(log_level)  # Set handler level
    application_logger.setLevel(log_level)  # Set logger level
    application_logger.handlers.clear()  # Remove any pre-existing handlers
    application_logger.addHandler(stdout_handler)  # Attach stdout handler
    application_logger.propagate = False  # Do not duplicate messages to root logger
    root_logger = (
        logging.getLogger()
    )  # Third-party libraries (Playwright, openpyxl, ...) log through the root logger
    root_logger.handlers.clear()  # Remove any pre-existing root handlers
    root_logger.addHandler(
        stdout_handler
    )  # Send third-party logs to the same stdout handler
    root_logger.setLevel(log_level)  # Show everything at DEBUG level
    application_logger.debug(  # Confirm logging initialization
        "Console logging initialized (level=%s).",
        settings.console_log_level,  # Log configured level
    )  # End of debug log


# ------------------------------------------------------------------------------ # Section divider: file validation
# File validation & .xlsx indexing (DB first -> local file -> save to DB) # Section title: validation and DB indexing
# ------------------------------------------------------------------------------ # Section divider: file validation
def run_file_loader_with_retry(  # Execute a local file operation with per-attempt timeout and retries
    operation_description: str,  # Description used in warning/error messages
    loader_callable: Callable[
        [], object
    ],  # Zero-argument callable performing the file operation
    timeout_seconds: float = FILE_LOAD_TIMEOUT_SECONDS,  # Per-attempt timeout in seconds
    max_attempts: int = FILE_LOAD_MAX_ATTEMPTS,  # Maximum retry count
    retry_delay_seconds: float = 2.0,  # Delay between attempts
) -> object:  # Return whatever loader_callable returns
    """Run loader_callable up to max_attempts times, giving each attempt timeout_seconds."""  # Function docstring
    most_recent_error: Exception | None = (
        None  # Track last exception for final error reporting
    )
    for attempt_index in range(
        1, max_attempts + 1
    ):  # Loop over attempt numbers 1..max_attempts
        single_worker_executor = (
            ThreadPoolExecutor(  # Create single-thread executor to enforce timeout
                max_workers=1, thread_name_prefix="file-loader"  # Name helper thread
            )
        )  # End of ThreadPoolExecutor
        try:  # Submit callable and wait up to timeout_seconds
            return single_worker_executor.submit(
                loader_callable
            ).result(  # Execute and await result
                timeout=timeout_seconds  # Enforce timeout
            )  # End of result()
        except FutureTimeoutError as timeout_exception:  # Handle hung local disk read
            most_recent_error = ReportAutomationError(  # Wrap timeout into ReportAutomationError
                f"Timed out after {timeout_seconds:.0f}s loading {operation_description} "  # Error prefix
                f"(attempt {attempt_index}/{max_attempts})."  # Attempt detail
            )  # End of ReportAutomationError
            most_recent_error.__cause__ = timeout_exception  # Preserve exception chain
            application_logger.warning("%s", most_recent_error)  # Log timeout warning
        except FILE_ERRORS as file_error:  # Handle corrupt or unreadable local file
            most_recent_error = file_error  # Record latest file error
            application_logger.warning(  # Log failure warning
                "Failed loading %s (attempt %d/%d): %s",  # Warning format
                operation_description,  # Operation label
                attempt_index,  # Current attempt
                max_attempts,  # Total attempts
                file_error,  # Error detail
            )  # End of warning log
        finally:  # Always tear down temporary executor without blocking
            single_worker_executor.shutdown(
                wait=False, cancel_futures=True
            )  # Release executor resources
        if attempt_index < max_attempts:  # Pause before next attempt if retries remain
            time.sleep(retry_delay_seconds)  # Wait retry_delay_seconds
    raise ReportAutomationError(  # Raise final error after exhausting all attempts
        f"Failed loading {operation_description} after {max_attempts} attempt(s): {most_recent_error}"  # Summary message
    ) from most_recent_error  # Chain last error


def validate_pdf_document(
    pdf_file_path: Path, check_eof_marker: bool = True
) -> None:  # Verify structural integrity of a local PDF
    """Validate that a PDF exists, is non-empty, starts with %PDF, and optionally ends with %%EOF."""  # Function docstring
    if not pdf_file_path.exists():  # Ensure file exists on disk
        raise ReportAutomationError(
            f"PDF file not found: {pdf_file_path}"
        )  # Raise missing file error
    file_byte_size = pdf_file_path.stat().st_size  # Query file size in bytes
    if file_byte_size <= 0:  # Reject empty 0-byte files
        raise ReportAutomationError(
            f"PDF file is empty (0 bytes): {pdf_file_path}"
        )  # Raise empty file error
    with pdf_file_path.open("rb") as binary_pdf_stream:  # Open PDF in binary read mode
        leading_header = binary_pdf_stream.read(
            len(PDF_EXPORT_FORMAT.file_signature)
        )  # Read first 4 bytes
        if (
            leading_header != PDF_EXPORT_FORMAT.file_signature
        ):  # Verify '%PDF' magic signature
            raise ReportAutomationError(  # Raise invalid header error
                f"PDF file has unexpected header {leading_header!r}: {pdf_file_path}"  # Header detail
            )  # End of raise
        if check_eof_marker:  # Optionally check trailer for %%EOF marker
            binary_pdf_stream.seek(
                max(file_byte_size - 2048, 0)
            )  # Seek to final 2 KB of PDF
            if (
                b"%%EOF" not in binary_pdf_stream.read()
            ):  # Confirm %%EOF exists near end of file
                raise ReportAutomationError(  # Raise truncated PDF error
                    f"PDF file missing %%EOF marker: {pdf_file_path}"  # EOF missing detail
                )  # End of raise


def find_export_file_problem(  # Check DB first; if absent, validate local file and persist status into DB
    export_file_path: Path,
    export_format: ExportFormat,
    settings: AutomationSettings,  # Accept file path, format, and settings
) -> (
    str | None
):  # Return None when valid, or an error description string when missing/invalid
    """Check DB first; if not already marked valid in DB, validate local file and save result to DB."""  # Function docstring
    if (  # Step 1: Query SQLite DB first for valid status matching current file size
        sqlite_state_store is not None  # Confirm DB store is active
        and sqlite_state_store.is_file_recorded_valid_in_db(
            export_file_path
        )  # Check exported_files table
    ):  # Valid record found in DB
        return None  # File is already verified in DB

    if not export_file_path.exists():  # Step 2a: Check if file exists on local disk
        problem_message = (  # Build missing-file diagnostic message
            f"{export_format.menu_label} file was not saved: {export_file_path}"  # Diagnostic text  # End of message
        )
        if sqlite_state_store is not None:  # Record missing status in DB
            sqlite_state_store.record_exported_file(  # Upsert missing status
                export_file_path,
                export_format.menu_label,
                "missing",
                problem_message,  # Pass path, format, status, message
            )  # End of record_exported_file
        return problem_message  # Signal caller that file must be fetched from server

    def verify_file_integrity() -> (
        None
    ):  # Step 2b: Validate local file contents and structure
        if export_file_path.stat().st_size <= 0:  # Reject zero-byte local file
            raise ReportAutomationError(  # Raise empty error
                f"{export_format.menu_label} file is empty (0 bytes): {export_file_path}"  # Error message
            )  # End of raise
        with export_file_path.open(
            "rb"
        ) as binary_file_handle:  # Open file to inspect magic bytes
            actual_header_bytes = (
                binary_file_handle.read(  # Read leading signature bytes
                    len(export_format.file_signature)  # Signature length
                )
            )  # End of read
        if actual_header_bytes != export_format.file_signature:  # Compare magic bytes
            raise ReportAutomationError(  # Raise header mismatch error
                f"{export_format.menu_label} file has unexpected header {actual_header_bytes!r}: {export_file_path}"  # Error detail
            )  # End of raise
        if (
            export_format.file_extension == ".xlsx"
        ):  # Perform Excel-specific archive & sheet validation
            if not is_zipfile(export_file_path):  # Verify OOXML ZIP container
                raise ReportAutomationError(  # Raise invalid ZIP error
                    f"XLSX file is not a valid ZIP archive: {export_file_path}"  # Error detail
                )  # End of raise
            workbook = load_workbook(
                export_file_path, read_only=True, data_only=True
            )  # Open workbook read-only
            try:  # Access sheetnames to ensure workbook XML parses cleanly
                _ = workbook.sheetnames  # Force sheet metadata load
            finally:  # Always close workbook handle
                workbook.close()  # Release file descriptor
        elif export_format.file_extension == ".pdf":  # Perform PDF-specific validation
            validate_pdf_document(  # Check PDF header and %%EOF marker
                export_file_path,
                check_eof_marker=settings.check_pdf_end_marker,  # Pass EOF flag
            )  # End of validate_pdf_document

    try:  # Execute file integrity check with timeout and retries
        run_file_loader_with_retry(  # Run bounded validation
            f"{export_format.menu_label} file {export_file_path.name}",  # Operation description
            verify_file_integrity,  # Validation callable
            timeout_seconds=settings.file_load_timeout_seconds,  # Timeout
            max_attempts=settings.file_load_max_attempts,  # Max retries
            retry_delay_seconds=settings.file_load_retry_delay_seconds,  # Retry delay
        )  # End of run_file_loader_with_retry
    except FILE_ERRORS as validation_error:  # Handle corrupt local file
        error_text = str(validation_error)  # Convert exception to string
        application_logger.debug(  # Log local validation failure
            "Local %s file invalid (%s): %s",  # Debug template
            export_format.menu_label,  # Format label
            error_text,  # Error text
            export_file_path.name,  # Filename
        )  # End of debug log
        if sqlite_state_store is not None:  # Persist failed validation status in DB
            sqlite_state_store.record_exported_file(  # Upsert failed record
                export_file_path,  # Path
                export_format.menu_label,  # Format label
                "failed",  # Status
                error_message=error_text,  # Error message
            )  # End of record_exported_file
        return error_text  # Return problem string so caller re-downloads from server
    if (
        sqlite_state_store is not None
    ):  # Persist valid status into SQLite DB so future checks hit DB directly
        sqlite_state_store.record_exported_file(  # Upsert valid record
            export_file_path,
            export_format.menu_label,
            "valid",  # Path, format, valid status
        )  # End of record_exported_file
    return None  # File is valid


def validate_downloaded_export(  # Validate a freshly downloaded file or raise ReportAutomationError
    export_file_path: Path,
    export_format: ExportFormat,
    settings: AutomationSettings,  # Accept file path, format, and settings
) -> None:  # Returns None on success, raises on failure
    """Validate a newly downloaded export file or raise ReportAutomationError."""  # Function docstring
    detected_problem = (
        find_export_file_problem(  # Run validation and record result in SQLite
            export_file_path, export_format, settings  # Pass path, format, settings
        )
    )  # End of find_export_file_problem
    if detected_problem is not None:  # Raise if validation detected any defect
        raise ReportAutomationError(detected_problem)  # Raise automation error


def build_export_file_path(  # Construct full Path for a report base name and ExportFormat
    settings: AutomationSettings,
    file_base_name: str,
    export_format: ExportFormat,  # Accept settings, stem, and format
) -> Path:  # Return resolved output Path
    """Return the full destination path for file_base_name and export_format."""  # Function docstring
    return (
        settings.output_directory / f"{file_base_name}{export_format.file_extension}"
    )  # Combine directory, stem, and extension


def are_all_formats_saved(  # Check DB/disk for the given export formats
    settings: AutomationSettings,  # Automation settings
    file_base_name: str,  # File name stem without extension
    required_formats: tuple[
        ExportFormat, ...
    ] = EXPORT_FORMATS,  # Formats that must be valid
) -> bool:  # True when every required format is valid
    """Return True when every required format of file_base_name is valid (DB first, then local disk parse)."""  # Function docstring
    return all(  # Require every format to pass validation
        find_export_file_problem(  # DB-first validation that records results in SQLite
            build_export_file_path(settings, file_base_name, export_format),
            export_format,
            settings,  # Path, format, settings
        )
        is None  # None means valid
        for export_format in required_formats  # Check each required format
    )  # End of all() check


def are_all_formats_recorded_in_db(  # DB-only check that the given formats are recorded valid
    settings: AutomationSettings,  # Automation settings
    file_base_name: str,  # File name stem without extension
    required_formats: tuple[
        ExportFormat, ...
    ] = EXPORT_FORMATS,  # Formats that must be recorded
) -> bool:  # True when the DB confirms every required format
    """Return True when the DB alone confirms every required format for file_base_name (no parsing, no browser)."""  # Function docstring
    if sqlite_state_store is None:  # Without a DB nothing can be confirmed
        return False  # Treat as not recorded
    return all(  # Require every format to be recorded valid with matching size
        sqlite_state_store.is_file_recorded_valid_in_db(  # DB lookup plus a cheap stat
            build_export_file_path(
                settings, file_base_name, export_format
            )  # Target file path
        )  # End of DB lookup
        for export_format in required_formats  # Check each required format
    )  # End of all() check


def are_cage_exports_complete_in_index(  # DB-index check that every QPL of a CAGE code has all export formats
    token_index: dict[str, list[Path]],
    target_cage_code: str,
    qpl_labels: list[str],  # Token index, CAGE code, QPL labels
) -> bool:  # Return True when nothing is missing
    """Return True when every label in qpl_labels has a valid file for every export format in token_index."""  # Function docstring
    cage_token = sanitize_filename_segment(
        target_cage_code
    ).upper()  # Sanitized CAGE token as used in file names
    candidate_paths = [  # Existing valid files whose name contains the CAGE token
        candidate_path
        for candidate_path in token_index.get(cage_token, [])
        if candidate_path.exists()  # Keep only files still on disk
    ]  # End of candidate list
    for qpl_label in qpl_labels:  # Check each QPL option of this CAGE code
        found_extensions = {  # Extensions found for this exact CAGE code and QPL
            candidate_path.suffix.lower()  # Normalized extension
            for candidate_path in candidate_paths  # Iterate candidate files
            if is_cage_report_stem_match(
                candidate_path.stem, target_cage_code, qpl_label
            )  # Exact CAGE+QPL match
        }  # End of extension set
        if not all(  # Every configured format must be present
            export_format.file_extension in found_extensions
            for export_format in REQUIRED_FORMATS_TO_SKIP_SERVER  # Check each required format
        ):  # Something is missing
            return False  # Needs a server fetch
    return True  # Everything is already in the DB (also true when there are no QPL options)


def register_local_exports_in_db(
    settings: AutomationSettings,
) -> (
    int
):  # Validate local exports once and record them in SQLite so later decisions are DB-only
    """Validate local .xlsx/.pdf files the DB does not yet record as valid; return how many are now recorded valid."""  # Function docstring
    if (
        sqlite_state_store is None or not settings.output_directory.exists()
    ):  # Need both the DB and the output folder
        return 0  # Nothing to register
    unrecorded_files: list[tuple[Path, ExportFormat]] = (
        [  # Local files the DB cannot yet confirm
            (file_path, export_format)  # File and its export format
            for export_format in EXPORT_FORMATS  # Iterate Excel and PDF formats
            for file_path in sorted(
                settings.output_directory.glob(f"*{export_format.file_extension}")
            )  # Local files of this format
            if not sqlite_state_store.is_file_recorded_valid_in_db(
                file_path
            )  # Skip files already recorded valid
        ]
    )  # End of unrecorded_files
    if not unrecorded_files:  # Everything local is already known to the DB
        return 0  # No validation needed
    application_logger.info(  # Tell the user why startup validation runs
        "Validating %d local export file(s) not yet recorded in SQLite.",
        len(unrecorded_files),  # File count
    )  # End of info log
    newly_valid_count = 0  # Files that passed validation and were recorded
    with ThreadPoolExecutor(  # Validate files in parallel; every result is written to SQLite by find_export_file_problem
        max_workers=max(
            1, min(settings.max_concurrent_workers, len(unrecorded_files))
        ),  # Never more threads than files
        thread_name_prefix="file-check",  # Readable thread names in logs
    ) as validation_pool:  # Pool is shut down automatically
        validation_futures = [  # One validation job per file
            validation_pool.submit(
                find_export_file_problem, file_path, export_format, settings
            )  # Validate and record
            for file_path, export_format in unrecorded_files  # Iterate unrecorded files
        ]  # End of futures list
        for (
            validation_future
        ) in validation_futures:  # Collect results in submission order
            send_run_heartbeat()  # Honor aborts
            try:  # A single odd file must not stop the whole run
                if (
                    validation_future.result() is None
                ):  # None means the file is valid and now recorded
                    newly_valid_count += 1  # Count it
            except Exception as validation_error:  # Log and keep going
                application_logger.warning(
                    "Could not validate a local export: %s", validation_error
                )  # Error detail
    return newly_valid_count  # Number of files newly recorded as valid


# ------------------------------------------------------------------------------ # Section divider: designations and NSNs
# Government Designation and NSN extraction from Manufacturer_Designation_by_CAGE_Code_*.xlsx # Section title: designation parsing
# ------------------------------------------------------------------------------ # Section divider: designations and NSNs
DESIGNATION_HEADER_REGEX = re.compile(
    r"^\s*(?:govt|gov't|gov|government)\b[\s.]*(?:part\s*)?desig(?:nation)?\b\.?",
    re.IGNORECASE,
)  # Header or label such as "Govt Designation" or "Government Part Designation"
NSN_HEADER_REGEX = re.compile(
    r"^\s*(?:nsn|national\s+stock\s+n(?:umber|o)\b)", re.IGNORECASE
)  # Header or label such as "NSN" or "National Stock Number"
NSN_VALUE_REGEX = re.compile(
    r"(?<!\d)\d{4}-?\d{2}-?\d{3}-?\d{4}(?!\d)"
)  # A 13-digit NSN with or without dashes
CAGE_CONTEXT_REGEX = re.compile(
    r"^\s*CAGE\s*Code\s*:\s*(\S+)", re.IGNORECASE
)  # Sheet line such as "CAGE Code: 01884"
QPL_CONTEXT_REGEX = re.compile(
    r"^\s*QPL\s*:\s*(\S+)", re.IGNORECASE
)  # Sheet line such as "QPL: QPL-11693"
RECORD_COUNT_REGEX = re.compile(
    r"^\s*Total\s+Record\s+Count\s*:?\s*(\d+)?\s*$", re.IGNORECASE
)  # Sheet line such as "Total Record Count:" (the number sits in a cell to the right)
FOOTER_ROW_REGEX = re.compile(
    r"^\s*(?:total|record\s+count|page\s+\d|report\s+(?:generated|run))", re.IGNORECASE
)  # Footer text that is not a designation


class DesignationEntry(
    NamedTuple
):  # One Government Designation (and optionally one NSN) found in a worksheet
    """A designation/NSN pair exactly as written in the workbook, with its location."""  # Class docstring

    designation: str  # Original designation text (trimmed only)
    nsn: str  # Original NSN text, or '' when the row has none
    row_number: int  # 1-based worksheet row the pair was read from
    designation_cell: str  # Untouched designation cell text ('' when carried forward from an earlier row)
    nsn_cell: str  # Untouched NSN cell text


def read_label_value(
    cell_text: str, header_regex: re.Pattern[str]
) -> str | None:  # Recognize a header or "Label: value" cell
    """Return None if cell_text is not this header/label, '' for a bare header, or the text after the colon."""  # Function docstring
    if not cell_text or len(cell_text) > 120:  # Empty or too long to be a label
        return None  # Not a label
    header_match = header_regex.match(
        cell_text
    )  # Does the cell start with the header words?
    if header_match is None:  # No
        return None  # Not a label
    remainder = cell_text[header_match.end() :].strip()  # Text after the header words
    if re.fullmatch(
        r"\(?s\)?", remainder, re.IGNORECASE
    ):  # "Designation(s)" still counts as a bare header
        return ""  # Bare header
    if remainder.startswith(":"):  # "Label: value"
        return remainder[1:].strip()  # Return the value after the colon
    return "" if not remainder else None  # Extra words mean it is a different column


def is_bare_header(
    cell_text: str, header_regex: re.Pattern[str]
) -> bool:  # Recognize a table column header (no colon, no value)
    """Return True when cell_text is just the column header, e.g. 'Govt Designation' (a 'Label:' cell is not a header)."""  # Function docstring
    return (
        read_label_value(cell_text, header_regex) == "" and ":" not in cell_text
    )  # Header words only


def split_nsn_cell(
    nsn_cell: str,
) -> list[str]:  # Turn an NSN cell into its original NSN strings
    """Return every NSN written in nsn_cell as it appears, or the whole trimmed text when it has no NSN pattern."""  # Function docstring
    found_values = [
        match.group(0) for match in NSN_VALUE_REGEX.finditer(nsn_cell)
    ]  # NSNs exactly as written
    if found_values:  # At least one real NSN
        return found_values  # Return them in order
    stripped_cell = nsn_cell.strip()  # Fallback: keep the original text
    return (
        [stripped_cell] if stripped_cell else [""]
    )  # Keep odd values instead of losing them


def first_value_to_the_right(
    row_values: tuple[str, ...], start_column: int
) -> str:  # Find the value next to a label cell
    """Return the first non-empty cell at or after start_column that is not itself a designation/NSN label."""  # Function docstring
    for cell_text in row_values[start_column:]:  # Walk the cells to the right
        if (
            cell_text
            and read_label_value(cell_text, DESIGNATION_HEADER_REGEX) is None
            and read_label_value(cell_text, NSN_HEADER_REGEX) is None
        ):  # A real value
            return cell_text  # Found it
    return ""  # Nothing to the right


def extract_designation_nsn_entries(  # Parse one worksheet into designation/NSN entries
    sheet_rows: list[tuple[str, ...]],  # Rows of cell text (row 1 first)
) -> tuple[
    list[DesignationEntry], bool
]:  # (entries, whether any designation header or label was found)
    """Read Government Designation and NSN pairs from a table layout, or from 'Label: value' cells as a fallback."""  # Function docstring
    entries: list[DesignationEntry] = []  # Collected entries
    header_rows: list[tuple[int, list[int], list[int]]] = (
        []
    )  # (row index, designation columns, NSN columns)
    for row_index, row_values in enumerate(sheet_rows):  # Look for header rows
        designation_columns = [  # Columns whose cell is a bare designation header
            column_index
            for column_index, cell_text in enumerate(row_values)
            if is_bare_header(cell_text, DESIGNATION_HEADER_REGEX)  # Bare header
        ]  # End of designation_columns
        if not designation_columns:  # Not a header row
            continue  # Next row
        nsn_columns: list[int] = []  # NSN header columns for this block
        for nearby_index in (
            row_index,
            row_index - 1,
            row_index + 1,
        ):  # Same row first, then the rows around it
            if 0 <= nearby_index < len(sheet_rows):  # Stay inside the sheet
                nsn_columns = [
                    column_index
                    for column_index, cell_text in enumerate(sheet_rows[nearby_index])
                    if is_bare_header(cell_text, NSN_HEADER_REGEX)
                ]  # Bare NSN headers
            if nsn_columns:  # Found them
                break  # Stop looking
        header_rows.append(
            (row_index, designation_columns, nsn_columns)
        )  # Remember this header block
    if header_rows:  # Table layout: data rows sit under each header row
        for block_number, (header_index, designation_columns, nsn_columns) in enumerate(
            header_rows
        ):  # Process each block
            block_end = (
                header_rows[block_number + 1][0]
                if block_number + 1 < len(header_rows)
                else len(sheet_rows)
            )  # Next header (or end) closes the block
            current_designation = (
                ""  # Designation carried forward for continuation rows
            )
            for row_index in range(
                header_index + 1, block_end
            ):  # Data rows of this block
                row_values = sheet_rows[row_index]  # Cells of this row
                designation_cell = next(
                    (
                        row_values[c]
                        for c in designation_columns
                        if c < len(row_values) and row_values[c].strip()
                    ),
                    "",
                )  # First non-empty designation cell
                nsn_cell = next(
                    (
                        row_values[c]
                        for c in nsn_columns
                        if c < len(row_values) and row_values[c].strip()
                    ),
                    "",
                )  # First non-empty NSN cell
                if nsn_cell and is_bare_header(
                    nsn_cell, NSN_HEADER_REGEX
                ):  # A repeated NSN header line is not data
                    continue  # Skip it
                if designation_cell and FOOTER_ROW_REGEX.match(
                    designation_cell
                ):  # Footer or total line
                    continue  # Skip it
                if designation_cell:  # A designation starts (or restarts) the group
                    current_designation = (
                        designation_cell.strip()
                    )  # Preserve the original text, trimmed
                elif not (
                    nsn_cell and current_designation
                ):  # Neither a designation nor an NSN that can attach to one
                    continue  # Nothing to record
                for nsn_value in split_nsn_cell(
                    nsn_cell
                ):  # One entry per NSN (or one with '' when none)
                    entries.append(
                        DesignationEntry(
                            current_designation,
                            nsn_value,
                            row_index + 1,
                            designation_cell,
                            nsn_cell,
                        )
                    )  # Record the pair
        return entries, True  # Header layout handled
    pending_designation: tuple[str, int, str] | None = (
        None  # (designation, row number, cell text) awaiting its NSNs
    )
    pending_nsns: list[tuple[str, str]] = (
        []
    )  # (NSN, NSN cell text) found after that designation

    def flush_pending() -> None:  # Turn the pending designation into entries
        if pending_designation is None:  # Nothing pending
            return  # Done
        designation_text, designation_row, designation_cell_text = (
            pending_designation  # Unpack
        )
        if pending_nsns:  # One entry per NSN
            for nsn_value, nsn_cell_text in pending_nsns:  # Each NSN
                entries.append(
                    DesignationEntry(
                        designation_text,
                        nsn_value,
                        designation_row,
                        designation_cell_text,
                        nsn_cell_text,
                    )
                )  # Record the pair
        else:  # Designation without NSN
            entries.append(
                DesignationEntry(
                    designation_text, "", designation_row, designation_cell_text, ""
                )
            )  # Record it alone

    found_label = False  # Whether any label was seen
    for row_index, row_values in enumerate(
        sheet_rows
    ):  # Label layout: "Government Designation: X" / "NSN: Y"
        for column_index, cell_text in enumerate(row_values):  # Each cell
            designation_value = read_label_value(
                cell_text, DESIGNATION_HEADER_REGEX
            )  # Designation label?
            if designation_value is not None:  # Yes
                found_label = True  # Remember it
                flush_pending()  # Close the previous designation
                value_text = designation_value or first_value_to_the_right(
                    row_values, column_index + 1
                )  # Value after the colon or in the next cell
                pending_designation = (
                    (value_text.strip(), row_index + 1, cell_text)
                    if value_text.strip()
                    else None
                )  # Start a new designation
                pending_nsns = []  # Reset its NSN list
                continue  # Next cell
            nsn_label_value = read_label_value(
                cell_text, NSN_HEADER_REGEX
            )  # NSN label?
            if (
                nsn_label_value is not None and pending_designation is not None
            ):  # An NSN for the current designation
                nsn_text = nsn_label_value or first_value_to_the_right(
                    row_values, column_index + 1
                )  # Value after the colon or in the next cell
                for nsn_value in split_nsn_cell(nsn_text):  # Each NSN written there
                    if nsn_value:  # Skip empties
                        pending_nsns.append(
                            (nsn_value, nsn_text)
                        )  # Attach to the designation
    flush_pending()  # Close the last designation
    return entries, found_label  # Entries and whether labels existed


def read_report_context(
    sheet_rows: list[tuple[str, ...]],
) -> tuple[
    str, str, int | None
]:  # Read CAGE code, QPL, and the reported record count from the top of a report
    """Return (CAGE code, QPL, Total Record Count) written in the first rows of a CAGE report worksheet."""  # Function docstring
    cage_code = ""  # CAGE code found in the sheet
    qpl_number = ""  # QPL found in the sheet
    reported_count: int | None = None  # Total Record Count printed by the report
    for row_values in sheet_rows[:30]:  # The report header block sits at the top
        for column_index, cell_text in enumerate(row_values):  # Each cell of the row
            cage_match = CAGE_CONTEXT_REGEX.match(cell_text)  # "CAGE Code: xxxxx"?
            if cage_match and not cage_code:  # First one wins
                cage_code = cage_match.group(1)  # Keep the CAGE code as written
            qpl_match = QPL_CONTEXT_REGEX.match(cell_text)  # "QPL: xxxxx"?
            if qpl_match and not qpl_number:  # First one wins
                qpl_number = qpl_match.group(1)  # Keep the QPL as written
            count_match = RECORD_COUNT_REGEX.match(
                cell_text
            )  # "Total Record Count: n"?
            if count_match and reported_count is None:  # First one wins
                number_text = count_match.group(1) or next(
                    (
                        cell
                        for cell in row_values[column_index + 1 :]
                        if re.fullmatch(r"\d+", cell)
                    ),
                    "",
                )  # Number in the same cell or the next numeric cell
                if number_text:  # A number was found
                    reported_count = int(
                        number_text
                    )  # Keep it for the completeness check
    return cage_code, qpl_number, reported_count  # Everything the header block says


def normalize_designation_key(
    designation_text: str,
) -> str:  # Duplicate-detection key for designations
    """Collapse whitespace and ignore case so spelling-identical designations count once (the original text is still stored)."""  # Function docstring
    return " ".join(
        designation_text.split()
    ).casefold()  # Whitespace-collapsed, case-folded key


def normalize_nsn_key(nsn_text: str) -> str:  # Duplicate-detection key for NSNs
    """Ignore dashes and spaces so 5935-00-123-4567 and 5935001234567 count once (the original text is still stored)."""  # Function docstring
    return re.sub(r"[^0-9A-Za-z]", "", nsn_text).upper()  # Letters and digits only


def parse_cage_report_file_name(
    file_stem: str,
) -> tuple[str, str]:  # Read CAGE code and QPL label from a report file name
    """Return (CAGE code, QPL label) from Manufacturer_Designation_by_CAGE_Code_<CAGE>_<QPL...>."""  # Function docstring
    prefix = sanitize_filename_segment(CAGE_REPORT_LABEL) + "_"  # File name prefix
    remainder = (
        file_stem[len(prefix) :] if file_stem.startswith(prefix) else file_stem
    )  # Part after the prefix
    cage_code, _separator, qpl_label = remainder.partition(
        "_"
    )  # First token is the CAGE code
    return cage_code, qpl_label  # Return both parts


def extract_designations_and_nsns(
    settings: AutomationSettings,
) -> tuple[int, int]:  # Parse every unparsed local CAGE report into the DB
    """Parse each Manufacturer_Designation_by_CAGE_Code_*.xlsx (rows read from SQLite) and store designation/NSN records."""  # Function docstring
    if (
        sqlite_state_store is None or not settings.output_directory.exists()
    ):  # Need the DB and the folder
        return 0, 0  # Nothing to do
    file_prefix = (
        sanitize_filename_segment(CAGE_REPORT_LABEL) + "_"
    )  # Same prefix the exporter uses for file names
    report_files = sorted(
        settings.output_directory.glob(f"{file_prefix}*.xlsx")
    )  # Every CAGE report workbook on disk
    files_to_parse = [
        report_file
        for report_file in report_files
        if not sqlite_state_store.is_designation_file_parsed(report_file)
    ]  # DB says which are new or changed
    application_logger.info(  # Report the work
        "Designation/NSN extraction: %d CAGE report file(s) found, %d to parse (the rest are already in SQLite).",
        len(report_files),
        len(files_to_parse),  # Counts
    )  # End of info log
    total_entries = 0  # Entries stored in this call
    for report_file in files_to_parse:  # Parse each new file
        send_run_heartbeat()  # Honor aborts
        named_sheets = sqlite_state_store.get_indexed_xlsx_named_sheets(
            report_file
        )  # Rows come from SQLite, not from Excel
        if (
            named_sheets is None
        ):  # The workbook could not be indexed (corrupt or unreadable)
            application_logger.warning(
                "No stored rows for %s; it will be retried after it is indexed.",
                report_file.name,
            )  # Cannot parse yet
            continue  # Try again on a later run
        file_entries: list[tuple[str, DesignationEntry]] = (
            []
        )  # (sheet name, entry) pairs of this file
        headers_found = False  # Whether any sheet had designation headers or labels
        for sheet_name, sheet_rows in named_sheets:  # Every worksheet
            sheet_entries, sheet_has_headers = extract_designation_nsn_entries(
                sheet_rows
            )  # Parse the worksheet
            headers_found = headers_found or sheet_has_headers  # Combine
            file_entries.extend(
                (sheet_name, entry) for entry in sheet_entries
            )  # Keep the entries
        name_cage_code, name_qpl_label = parse_cage_report_file_name(
            report_file.stem
        )  # Fallback provenance from the file name
        sheet_cage_code, sheet_qpl_number, reported_count = (
            "",
            "",
            None,
        )  # Values printed inside the report
        for (
            _sheet_name,
            sheet_rows,
        ) in named_sheets:  # Look through the worksheets for the header block
            sheet_cage_code, sheet_qpl_number, reported_count = read_report_context(
                sheet_rows
            )  # Read this sheet's header block
            if (
                sheet_cage_code or sheet_qpl_number or reported_count is not None
            ):  # Found it
                break  # Stop at the first sheet that has it
        cage_code = (
            sheet_cage_code or name_cage_code
        )  # Prefer what the report itself says
        qpl_label = (
            sheet_qpl_number or name_qpl_label
        )  # Prefer what the report itself says
        designation_row_count = len(
            {
                entry.row_number
                for _sheet, entry in file_entries
                if entry.designation_cell
            }
        )  # Rows that carried a designation
        if file_entries:  # Something was found
            file_status, status_detail = (
                "parsed",
                f"{len(file_entries)} entr{'y' if len(file_entries) == 1 else 'ies'}",
            )  # Success
        elif headers_found:  # Headers existed but no data rows
            file_status, status_detail = (
                "no_rows",
                "designation header found but no data rows",
            )  # Empty report
        else:  # No headers at all
            file_status, status_detail = (
                "no_headers",
                "no 'Govt/Government Designation' header or label found",
            )  # Layout not recognized
            application_logger.warning(
                "%s: %s.", report_file.name, status_detail
            )  # Tell the user
        if (
            reported_count is not None and designation_row_count != reported_count
        ):  # The report says it has a different number of records
            status_detail += f"; report says {reported_count} record(s) but {designation_row_count} were read"  # Keep the discrepancy in the DB
            application_logger.warning(
                "%s: Total Record Count is %d but %d designation row(s) were read.",
                report_file.name,
                reported_count,
                designation_row_count,
            )  # Tell the user
        elif reported_count is not None:  # Counts agree
            status_detail += f"; matches the report's Total Record Count ({reported_count})"  # Record the confirmation
        sqlite_state_store.save_designation_entries(
            report_file, file_status, status_detail, cage_code, qpl_label, file_entries
        )  # Store everything in one transaction
        total_entries += len(file_entries)  # Count them
    if files_to_parse:  # Show the totals after real work
        summary = sqlite_state_store.get_designation_summary()  # Read the DB totals
        application_logger.info(  # Log the compiled totals
            "Designation/NSN totals in SQLite: %d distinct designation(s), %d distinct NSN(s), %d designation+NSN pair(s); files by status: %s.",  # Message format
            summary["designations"],
            summary["nsns"],
            summary["pairs"],
            summary["files_by_status"],  # Values
        )  # End of info log
    return len(files_to_parse), total_entries  # Files parsed and entries stored


# ------------------------------------------------------------------------------ # Section divider: Excel parsing & indexing
# Excel parsing, .xlsx DB indexing, and CAGE code collection # Section title: workbook parsing and caching
# ------------------------------------------------------------------------------ # Section divider: Excel parsing & indexing
def normalize_cell_value(
    cell_value: object,
) -> str:  # Convert raw openpyxl cell value into clean trimmed string
    """Convert an openpyxl cell value into trimmed text, formatting whole floats as integers."""  # Function docstring
    if cell_value is None:  # Convert None cells to empty string
        return ""  # Empty string
    if (
        isinstance(cell_value, float) and cell_value.is_integer()
    ):  # Format whole numbers like 12345.0 as '12345'
        return str(int(cell_value))  # Integer string representation
    return str(cell_value).strip()  # Convert to string and strip surrounding whitespace


def iterate_worksheet_rows(
    worksheet: object,
) -> Iterable[tuple[object, ...]]:  # Yield worksheet rows safely
    """Iterate worksheet rows as value tuples, ignoring a wrong <dimension> tag in the file."""  # Function docstring
    reset_dimensions = getattr(
        worksheet, "reset_dimensions", None
    )  # Look up reset_dimensions method if available
    if callable(
        reset_dimensions
    ):  # Call reset_dimensions so openpyxl scans all rows regardless of XML dimension tag
        reset_dimensions()  # Reset cached sheet bounds
    return worksheet.iter_rows(values_only=True)  # type: ignore[attr-defined] # Stream row tuples of cell values


def open_excel_workbook_with_retry(  # Open an .xlsx file read-only with bounded timeout and retries
    excel_file_path: Path, settings: AutomationSettings  # Accept file path and settings
) -> Workbook:  # Return open openpyxl Workbook instance
    """Open an XLSX workbook read-only with timeout and retry."""  # Function docstring

    def open_read_only_workbook() -> Workbook:  # Inner callable opening workbook
        try:  # Attempt openpyxl load_workbook
            return load_workbook(
                excel_file_path, read_only=True, data_only=True
            )  # Open read-only with evaluated values
        except (
            FILE_ERRORS
        ) as workbook_error:  # Wrap file errors into ReportAutomationError
            raise ReportAutomationError(  # Raise standardized error
                f"Could not open Excel file {excel_file_path}: {workbook_error}"  # Error detail
            ) from workbook_error  # Chain original error

    loaded_object = run_file_loader_with_retry(  # Execute open_read_only_workbook with retry wrapper
        f"workbook {excel_file_path.name}",  # Description
        open_read_only_workbook,  # Callable
        timeout_seconds=settings.file_load_timeout_seconds,  # Timeout
        max_attempts=settings.file_load_max_attempts,  # Max attempts
        retry_delay_seconds=settings.file_load_retry_delay_seconds,  # Retry delay
    )  # End of run_file_loader_with_retry
    assert isinstance(loaded_object, Workbook)  # Narrow return type to Workbook
    return loaded_object  # Return open Workbook


def index_all_xlsx_files_to_sqlite(
    settings: AutomationSettings,
) -> int:  # Store every row of each not-yet-indexed .xlsx file in SQLite
    """Check DB first; read and save every row of only the .xlsx files not yet indexed in SQLite."""  # Function docstring
    if (
        sqlite_state_store is None or not settings.output_directory.exists()
    ):  # Need both the DB and the output folder
        return 0  # Nothing to index
    indexed_file_count = 0  # Count of indexed (new or already known) workbooks
    for xlsx_file_path in sorted(
        settings.output_directory.glob("*.xlsx")
    ):  # Visit local workbooks in stable order
        send_run_heartbeat()  # Honor aborts
        if sqlite_state_store.is_xlsx_already_indexed(
            xlsx_file_path
        ):  # DB already holds every row of this file
            indexed_file_count += 1  # Count it
            continue  # Skip re-reading the workbook
        try:  # Read the workbook once and store everything
            workbook_instance = open_excel_workbook_with_retry(
                xlsx_file_path, settings
            )  # Open read-only with timeout and retry
            try:  # Always close the workbook
                sheet_names_list = list(
                    workbook_instance.sheetnames
                )  # Worksheet titles in order
                stored_sheets: list[tuple[str, list[list[str]]]] = (
                    []
                )  # (sheet name, rows) for every worksheet
                row_snippets: list[str] = (
                    []
                )  # Pipe-joined text of non-empty rows for the summary
                summary_length = 0  # Characters collected for the summary so far
                for sheet_name in sheet_names_list:  # Iterate worksheets
                    sheet_rows: list[list[str]] = (
                        []
                    )  # Normalized cell text per row of this worksheet
                    for row_tuple in iterate_worksheet_rows(
                        workbook_instance[sheet_name]
                    ):  # Iterate every row
                        row_values = [
                            normalize_cell_value(cell_value) for cell_value in row_tuple
                        ]  # Convert cells to trimmed text
                        while (
                            row_values and not row_values[-1]
                        ):  # Trim trailing empty cells
                            row_values.pop()  # Remove one empty cell
                        sheet_rows.append(
                            row_values
                        )  # Keep the row (even if empty) so row adjacency is preserved
                        non_empty_cells = [
                            text for text in row_values if text
                        ]  # Non-empty cells of this row
                        if (
                            non_empty_cells and summary_length <= 50_000
                        ):  # Build the capped text summary
                            row_text = " | ".join(
                                non_empty_cells
                            )  # Join cells of this row
                            row_snippets.append(row_text)  # Append to summary lines
                            summary_length += len(row_text) + 1  # Track summary size
                    while sheet_rows and not sheet_rows[-1]:  # Trim trailing empty rows
                        sheet_rows.pop()  # Remove one empty row
                    stored_sheets.append(
                        (sheet_name, sheet_rows)
                    )  # Remember this worksheet
                extracted_summary = "\n".join(row_snippets)[
                    :50_000
                ]  # Capped summary text
                sqlite_state_store.upsert_xlsx_file_contents(  # Save summary and every row in one transaction
                    xlsx_file_path,
                    sheet_names_list,
                    extracted_summary,
                    stored_sheets,  # Path, sheet names, summary, rows
                )  # End of upsert
                indexed_file_count += 1  # Count the newly indexed file
            finally:  # Close workbook handle
                workbook_instance.close()  # Release file handle
        except FILE_ERRORS as xlsx_index_error:  # Corrupt or unreadable workbook
            application_logger.warning(  # Warn and continue with other files
                "Skipping .xlsx indexing for %s: %s",  # Message format
                xlsx_file_path.name,  # File name
                xlsx_index_error,  # Error detail
            )  # End of warning
    return indexed_file_count  # Return the number of indexed workbooks


def collect_distinct_column_values(  # Extract unique ordered values beneath a matching column header
    worksheet_rows: Iterable[tuple[object, ...]],
    compiled_header_regex: re.Pattern[str],  # Accept row iterable and header regex
) -> list[str]:  # Return list of unique values in appearance order
    """Return distinct non-empty values under a matching column header in appearance order."""  # Function docstring
    matched_column_index: int | None = (
        None  # Index of matched header column once located
    )
    extracted_values: dict[str, None] = (
        {}
    )  # Insertion-ordered dict acting as an ordered set
    for row_tuple in worksheet_rows:  # Scan rows top to bottom
        if matched_column_index is None:  # Search for header row until matched
            for column_index, cell_value in enumerate(
                row_tuple
            ):  # Check each cell in current row
                if compiled_header_regex.fullmatch(
                    normalize_cell_value(cell_value)
                ):  # Match header pattern
                    matched_column_index = column_index  # Record column index
                    break  # Stop scanning header row
            continue  # Move to first data row after header
        if matched_column_index >= len(
            row_tuple
        ):  # Skip short rows lacking the target column
            continue  # Next row
        normalized_text = normalize_cell_value(
            row_tuple[matched_column_index]
        )  # Extract and normalize cell value
        if not normalized_text or compiled_header_regex.fullmatch(
            normalized_text
        ):  # Skip empty cells and repeated page headers
            continue  # Next row
        extracted_values[normalized_text] = (
            None  # Record distinct value preserving first-seen order
        )
    return list(extracted_values)  # Return ordered list of unique values


def collect_distinct_labelled_values(  # Extract distinct values adjacent to or above matching label cells
    worksheet_rows: Iterable[tuple[object, ...]],
    compiled_label_regex: re.Pattern[str],  # Accept row iterable and label regex
) -> list[str]:  # Return ordered list of unique labelled values
    """Return distinct non-empty values associated with cells matching compiled_label_regex."""  # Function docstring
    ordered_unique_values: dict[str, None] = {}  # Ordered deduplication map
    previous_row_values: tuple[object, ...] | None = (
        None  # Store previous row for SSRS stacked-layout fallback
    )
    field_label_pattern = re.compile(
        r"^[A-Za-z0-9 ]+:\s*$"
    )  # Pattern identifying another field label ending with ':'
    for row_tuple in worksheet_rows:  # Iterate over worksheet rows
        for column_index, cell_value in enumerate(
            row_tuple
        ):  # Inspect each cell in row
            normalized_label_text = normalize_cell_value(
                cell_value
            )  # Normalize cell text
            if not compiled_label_regex.fullmatch(
                normalized_label_text
            ):  # Check if cell matches target label
                continue  # Not a target label cell
            resolved_value_text = ""  # Placeholder for matched value
            for right_cell_value in row_tuple[
                column_index + 1 :
            ]:  # Scan cells to the right on the same row
                right_cell_text = normalize_cell_value(
                    right_cell_value
                )  # Normalize candidate cell
                if not right_cell_text:  # Skip merged/blank spacer cells
                    continue  # Continue scanning right
                if field_label_pattern.fullmatch(
                    right_cell_text
                ):  # Stop if another 'Field:' label is encountered
                    break  # Value was not to the right
                resolved_value_text = right_cell_text  # Found value cell to the right
                break  # Stop scanning right
            if (  # Fallback: check same column in previous row (common in some RDLC layouts)
                not resolved_value_text  # Only when right-scan found nothing
                and previous_row_values is not None  # Ensure previous row exists
                and column_index
                < len(previous_row_values)  # Ensure column index is in bounds
            ):  # Evaluate fallback cell
                fallback_cell_text = (
                    normalize_cell_value(  # Read cell directly above label
                        previous_row_values[column_index]  # Same column in previous row
                    )
                )  # End of normalize_cell_value
                if (
                    fallback_cell_text
                    and not compiled_label_regex.fullmatch(  # Ensure non-empty and not the label itself
                        fallback_cell_text  # Candidate fallback text
                    )
                ):  # Valid fallback value
                    resolved_value_text = fallback_cell_text  # Use fallback value
            if resolved_value_text:  # Record non-empty resolved value
                ordered_unique_values[resolved_value_text] = None  # Add to ordered set
        previous_row_values = row_tuple  # Remember current row for next iteration
    return list(ordered_unique_values)  # Return unique values in discovery order


def load_stored_sheet_rows(
    excel_file_path: Path,
) -> (
    list[list[tuple[str, ...]]] | None
):  # Read a workbook's rows from SQLite instead of the file
    """Return the workbook rows stored in SQLite for an unchanged file, or None when not indexed."""  # Function docstring
    if sqlite_state_store is None:  # Without a DB there is nothing stored
        return None  # Caller falls back to the workbook
    return sqlite_state_store.get_indexed_xlsx_rows(
        excel_file_path
    )  # Rows per worksheet from the DB, or None


def extract_distinct_column_values(  # Check DB cache first; otherwise parse Excel column and save to SQLite DB
    excel_file_path: Path,  # Path to source Excel file
    header_pattern: str,  # Regex matching target column header
    field_description: str,  # Human description for logs/errors
    settings: AutomationSettings,  # Runtime settings
) -> list[str]:  # Return list of unique column values
    """Check DB cache first; otherwise parse Excel file and persist extracted values to DB."""  # Function docstring
    if sqlite_state_store is not None:  # Step 1: Query SQLite DB cache first
        cached_qpls = sqlite_state_store.get_cached_qpl_numbers(
            excel_file_path
        )  # Look up cached QPL list
        if cached_qpls is not None:  # Cache hit in SQLite
            application_logger.debug(  # Log cache hit
                "Using cached %s list from SQLite for %s.",  # Debug format
                field_description,  # Field description
                excel_file_path.name,  # Filename
            )  # End of debug log
            return cached_qpls  # Return cached list without re-parsing Excel

    compiled_header_regex = re.compile(
        header_pattern, re.IGNORECASE
    )  # Step 2: Compile header pattern for local parse
    stored_sheet_rows = load_stored_sheet_rows(
        excel_file_path
    )  # Step 2a: Prefer rows already stored in SQLite (no workbook read)
    if stored_sheet_rows is not None:  # The DB holds every row of this file
        for stored_rows_of_sheet in stored_sheet_rows:  # Iterate worksheets in order
            db_sheet_values = collect_distinct_column_values(  # Collect values under the matched header
                stored_rows_of_sheet, compiled_header_regex  # DB rows and header regex
            )  # End of collection
            if db_sheet_values:  # First worksheet with matches wins
                if sqlite_state_store is not None:  # Persist the parsed list as before
                    sqlite_state_store.save_cached_qpl_numbers(
                        excel_file_path, db_sheet_values
                    )  # Save to cache table
                return db_sheet_values  # Return values parsed from DB rows

    def extract_from_worksheets() -> (
        list[str]
    ):  # Inner callable parsing local Excel file
        workbook_instance = open_excel_workbook_with_retry(
            excel_file_path, settings
        )  # Open workbook read-only
        try:  # Ensure workbook closes after parsing
            for worksheet_item in workbook_instance.worksheets:  # Iterate worksheets
                sheet_values = collect_distinct_column_values(  # Collect values under matched header
                    iterate_worksheet_rows(worksheet_item),
                    compiled_header_regex,  # Pass rows and regex
                )  # End of collect_distinct_column_values
                if sheet_values:  # Return first worksheet yielding values
                    return sheet_values  # Return extracted values
            raise ReportAutomationError(  # Raise if no worksheet contained matching header/values
                f"No {field_description} values found in {excel_file_path} (pattern {header_pattern!r})."  # Error detail
            )  # End of raise
        finally:  # Always close workbook
            workbook_instance.close()  # Release file handle

    extracted_result = (
        run_file_loader_with_retry(  # Execute local parse with timeout and retries
            f"{field_description} column from {excel_file_path.name}",  # Description
            extract_from_worksheets,  # Parsing callable
            timeout_seconds=settings.file_load_timeout_seconds,  # Timeout
            max_attempts=settings.file_load_max_attempts,  # Max retries
            retry_delay_seconds=settings.file_load_retry_delay_seconds,  # Retry delay
        )
    )  # End of run_file_loader_with_retry
    assert isinstance(extracted_result, list)  # Confirm list return type
    if sqlite_state_store is not None:  # Step 3: Save extracted list into SQLite DB
        sqlite_state_store.save_cached_qpl_numbers(
            excel_file_path, extracted_result
        )  # Persist in extracted_qpl_records
    return extracted_result  # Return extracted values


def extract_distinct_labelled_values(  # Extract unique labelled values across all worksheets in a local Excel file
    excel_file_path: Path,  # Path to Excel file
    label_pattern: str,  # Regex matching label cells
    field_description: str,  # Description for logs
    settings: AutomationSettings,  # Runtime settings
) -> list[str]:  # Return list of unique matched values
    """Extract distinct labelled values across all worksheets (timeout + retry)."""  # Function docstring
    compiled_label_regex = re.compile(
        label_pattern, re.IGNORECASE
    )  # Compile case-insensitive label regex
    stored_sheet_rows = load_stored_sheet_rows(
        excel_file_path
    )  # Prefer rows already stored in SQLite (no workbook read)
    if stored_sheet_rows is not None:  # The DB holds every row of this file
        db_collected_map: dict[str, None] = (
            {}
        )  # Ordered deduplication map across worksheets
        for stored_rows_of_sheet in stored_sheet_rows:  # Iterate worksheets in order
            for (
                matched_value
            ) in collect_distinct_labelled_values(  # Collect labelled values from DB rows
                stored_rows_of_sheet, compiled_label_regex  # DB rows and label regex
            ):  # Iterate matches
                db_collected_map[matched_value] = None  # Add to ordered set
        return list(db_collected_map)  # Return values parsed from DB rows

    def extract_labels_across_sheets() -> (
        list[str]
    ):  # Inner callable scanning all sheets
        workbook_instance = open_excel_workbook_with_retry(
            excel_file_path, settings
        )  # Open workbook read-only
        try:  # Ensure workbook closes cleanly
            collected_map: dict[str, None] = (
                {}
            )  # Ordered deduplication map across sheets
            for (
                worksheet_item
            ) in workbook_instance.worksheets:  # Iterate over all worksheets
                for (
                    matched_value
                ) in collect_distinct_labelled_values(  # Extract values from current sheet
                    iterate_worksheet_rows(worksheet_item),
                    compiled_label_regex,  # Pass rows and regex
                ):  # Loop through matched values
                    collected_map[matched_value] = None  # Record distinct value
            return list(collected_map)  # Return ordered list of unique values
        finally:  # Close workbook
            workbook_instance.close()  # Release file descriptor

    extracted_result = run_file_loader_with_retry(  # Run extraction with timeout and retries
        f"{field_description} labels from {excel_file_path.name}",  # Operation description
        extract_labels_across_sheets,  # Callable
        timeout_seconds=settings.file_load_timeout_seconds,  # Timeout
        max_attempts=settings.file_load_max_attempts,  # Max attempts
        retry_delay_seconds=settings.file_load_retry_delay_seconds,  # Retry delay
    )  # End of run_file_loader_with_retry
    assert isinstance(extracted_result, list)  # Narrow type to list[str]
    return extracted_result  # Return extracted list


def verify_reported_record_count(  # Cross-check workbook's 'Total Record Count:' cell against parsed count
    excel_file_path: Path,
    settings: AutomationSettings,
    parsed_item_count: int,  # Accept file path, settings, and parsed count
) -> None:  # Logs warning on mismatch, returns None
    """Warn if the workbook reports a record count different from parsed_item_count."""  # Function docstring
    try:  # Attempt to read record count label from workbook
        reported_counts = (
            extract_distinct_labelled_values(  # Extract labelled count value
                excel_file_path,  # Workbook path
                settings.record_count_label_pattern,  # Regex for 'Total Record Count:'
                "record count",  # Field description
                settings,  # Settings
            )
        )  # End of extract_distinct_labelled_values
    except (
        ReportAutomationError
    ):  # Ignore if workbook cannot be read for optional count check
        application_logger.debug(  # Log debug note
            "Could not read a record count from %s.", excel_file_path.name  # Filename
        )  # End of debug log
        return  # Exit helper
    if not reported_counts:  # Ignore if report template omits record count footer
        application_logger.debug(  # Log debug note
            "No record count label found in %s.", excel_file_path.name  # Filename
        )  # End of debug log
        return  # Exit helper
    reported_text = (
        reported_counts[0].replace(",", "").strip()
    )  # Strip thousands commas and whitespace
    if reported_text != str(
        parsed_item_count
    ):  # Compare reported count against parsed item count
        application_logger.warning(  # Emit warning on discrepancy
            "Record count mismatch in %s: reported=%s, parsed=%d.",  # Warning template
            excel_file_path.name,  # Filename
            reported_text,  # Reported count string
            parsed_item_count,  # Actual parsed count
        )  # End of warning log
    else:  # Counts match
        application_logger.debug(  # Log confirmation
            "Record count verified in %s: count=%d.",  # Debug template
            excel_file_path.name,  # Filename
            parsed_item_count,  # Verified count
        )  # End of debug log


def collect_cage_codes_for_qpls(
    qpl_numbers: list[str], settings: AutomationSettings
) -> list[
    str
]:  # Gather CAGE codes per QPL: DB first, then local supplier file, saved to DB
    """For each QPL use stored CAGE codes; else parse its local supplier Excel and store the result; return distinct codes."""  # Function docstring
    compiled_cage_regex = re.compile(
        settings.cage_code_pattern
    )  # Compile 5-char alphanumeric CAGE regex
    distinct_cage_codes: dict[str, None] = (
        {}
    )  # Ordered deduplication map across all QPLs
    for qpl_number in qpl_numbers:  # Visit every QPL number
        send_run_heartbeat()  # Honor aborts
        stored_cages = (
            sqlite_state_store.get_cage_codes_for_qpl(qpl_number)
            if sqlite_state_store is not None
            else None
        )  # Step 1: DB lookup
        if (
            stored_cages is not None
        ):  # DB already holds this supplier report's CAGE codes
            for stored_code in stored_cages:  # Merge stored codes into the overall set
                distinct_cage_codes[stored_code] = None  # Add CAGE code
            continue  # No local parsing needed
        supplier_excel_path = (
            build_export_file_path(  # Step 2: Expected local supplier Excel path
                settings,
                build_export_base_name(
                    SUPPLIER_REPORT_LABEL, settings.date_stamp, qpl_number
                ),
                EXCEL_EXPORT_FORMAT,  # Settings, stem, format
            )
        )  # End of build_export_file_path
        if (
            find_export_file_problem(supplier_excel_path, EXCEL_EXPORT_FORMAT, settings)
            is not None
        ):  # No valid local file either
            application_logger.warning(
                "No stored data and no valid local supplier file for QPL %s; skipping.",
                qpl_number,
            )  # Nothing to parse
            continue  # Move to the next QPL
        try:  # Parse the local supplier Excel file (rows come from SQLite when already indexed)
            raw_cage_values = (
                extract_distinct_labelled_values(  # Extract raw CAGE code strings
                    supplier_excel_path,
                    settings.cage_label_pattern,
                    "CAGE code",
                    settings,  # Pass path, regex, description, settings
                )
            )  # End of extract_distinct_labelled_values
        except (
            ReportAutomationError
        ) as extraction_error:  # Handle unreadable or corrupt supplier file
            application_logger.warning(
                "Skipping supplier file %s: %s",
                supplier_excel_path.name,
                extraction_error,
            )  # Log and continue
            if sqlite_state_store is not None:  # Record file failure in SQLite
                sqlite_state_store.record_exported_file(  # Upsert failed file status
                    supplier_excel_path,
                    EXCEL_EXPORT_FORMAT.menu_label,
                    "failed",
                    error_message=str(extraction_error),  # Path, label, status, error
                )  # End of record_exported_file
            continue  # Move to next QPL
        file_valid_cages: list[str] = []  # Valid CAGE codes of this supplier report
        for raw_cage_value in raw_cage_values:  # Validate each extracted CAGE string
            normalized_cage_code = (
                raw_cage_value.strip().upper()
            )  # Normalize to uppercase
            if not compiled_cage_regex.fullmatch(
                normalized_cage_code
            ):  # Validate against the CAGE pattern
                application_logger.warning(
                    "Ignored invalid CAGE code %r from %s.",
                    raw_cage_value,
                    supplier_excel_path.name,
                )  # Warn on malformed token
                continue  # Skip invalid token
            file_valid_cages.append(normalized_cage_code)  # Keep for the DB record
            distinct_cage_codes[normalized_cage_code] = (
                None  # Add to the global ordered set
            )
        if (
            sqlite_state_store is not None
        ):  # Step 3: Persist the parsed CAGE codes (also when empty)
            sqlite_state_store.save_supplier_cage_codes(
                qpl_number, file_valid_cages, supplier_excel_path
            )  # Save codes, links, and status
            sqlite_state_store.record_data_source(
                SUPPLIER_STAGE,
                qpl_number,
                "local_file",
                f"parsed {len(file_valid_cages)} CAGE code(s) into SQLite",
            )  # Source = local file
        if (
            not file_valid_cages
        ):  # Warn if the supplier report contained zero CAGE codes
            application_logger.warning(
                "No valid CAGE code values found in %s; skipping.",
                supplier_excel_path.name,
            )  # Emit warning
    return list(distinct_cage_codes)  # Return ordered list of unique valid CAGE codes


# ------------------------------------------------------------------------------ # Section divider: Playwright setup
# Playwright browser launch, tab guard, and export interception # Section title: browser automation setup
# ------------------------------------------------------------------------------ # Section divider: Playwright setup
def is_report_viewer_export_url(  # Check whether a URL is an SSRS ReportViewer export request
    request_url: str,
    target_format: (
        ExportFormat | None
    ) = None,  # Accept URL string and optional ExportFormat filter
) -> bool:  # Return True if URL matches ReportViewer export criteria
    """Return True if request_url is a ReportViewer export URL (optionally matching target_format)."""  # Function docstring
    if not EXPORT_REQUEST_URL_PATTERN.search(
        request_url
    ):  # Require Reserved.ReportViewerWebControl.axd path
        return False  # Not a ReportViewer handler URL
    lowercased_query_map = {  # Parse query string keys case-insensitively
        param_key.lower(): param_values  # Lowercase query key mapped to value list
        for param_key, param_values in parse_qs(
            urlparse(request_url).query
        ).items()  # Parse URL query parameters
    }  # End of query map
    optype_values = [
        value.lower() for value in lowercased_query_map.get("optype", [])
    ]  # Extract OpType parameter values
    if (  # Verify OpType=Export is present
        "export" not in optype_values  # Check parsed OpType list
        and EXPORT_OPERATION_MARKER
        not in request_url.lower()  # Fallback substring check
    ):  # Not an export operation
        return (
            False  # Ignore non-export ReportViewer requests (images, keepalive, etc.)
        )
    if target_format is None:  # When no specific format requested, match any export URL
        return True  # Valid export URL
    requested_format_values = [  # Extract Format parameter values in uppercase
        value.upper()
        for value in lowercased_query_map.get("format", [])  # Normalize Format values
    ]  # End of requested_format_values
    return (
        target_format.url_format_value.upper() in requested_format_values
    )  # Match target format (EXCELOPENXML or PDF)


def intercept_export_route(
    route_handler: Route,
) -> None:  # Intercept browser export navigation with HTTP 204
    """Fulfill ReportViewer export requests with HTTP 204 so the script can download them itself."""  # Function docstring
    if not is_report_viewer_export_url(
        route_handler.request.url
    ):  # Let normal page assets and postbacks proceed
        route_handler.continue_()  # Continue non-export request
        return  # Exit handler
    try:  # Fulfill export request with empty 204 so Playwright request.get() can fetch the payload cleanly
        route_handler.fulfill(status=204, body="")  # Return HTTP 204 No Content
    except (
        PlaywrightError
    ) as route_err:  # Ignore race errors if page navigated or closed
        application_logger.debug(
            "Ignored route fulfill error: %s", route_err
        )  # Log debug detail


class SingleTabGuard:  # Enforces single-tab browser hygiene by closing stray popups/tabs
    """Ensure only the primary browser tab remains open in the browser context."""  # Class docstring

    def __init__(
        self, browser_context: BrowserContext, primary_page: Page
    ) -> None:  # Attach event listeners to context and page
        self.browser_context = browser_context  # Store BrowserContext reference
        self.primary_page = primary_page  # Store primary Page reference
        self.suspended = False  # Flag temporarily suspending guard during intentional tab replacement
        browser_context.on(
            "page", self.handle_unexpected_tab
        )  # Close any new page opened in context
        primary_page.on(
            "popup", self.handle_unexpected_tab
        )  # Close any popup spawned by primary page

    def _resolve_primary_tab(
        self,
    ) -> Page:  # Return the active primary tab or fallback to first open page
        if (
            not self.primary_page.is_closed()
        ):  # Prefer tracked primary_page if still open
            return self.primary_page  # Return primary_page
        open_pages_list = [  # Collect remaining open pages in context
            page
            for page in self.browser_context.pages
            if not page.is_closed()  # Filter closed pages
        ]  # End of open_pages_list
        return (
            open_pages_list[0] if open_pages_list else self.primary_page
        )  # Return first open page or primary_page

    def adopt_primary_page(
        self, new_primary_page: Page
    ) -> None:  # Switch primary tab reference to a replacement page
        self.primary_page = new_primary_page  # Update primary_page attribute
        new_primary_page.on(
            "popup", self.handle_unexpected_tab
        )  # Bind popup guard to new primary page

    def handle_unexpected_tab(
        self, opened_page: Page
    ) -> None:  # Event callback closing unexpected tabs immediately
        if (  # Ignore when guard is suspended, page is closed, or page is the primary tab
            self.suspended  # Check suspension flag
            or opened_page.is_closed()  # Check if already closed
            or opened_page
            is self._resolve_primary_tab()  # Check identity against primary tab
        ):  # Do not close primary tab
            return  # Exit callback
        try:  # Close stray tab
            opened_page.close()  # Close unexpected page
        except PlaywrightError as close_err:  # Ignore if page closed concurrently
            application_logger.debug(  # Emit debug log
                "Ignored error closing unexpected tab: %s", close_err  # Error text
            )  # End of debug log

    def close_all_extra_tabs(
        self,
    ) -> None:  # Sweep context and close any non-primary tabs
        primary_tab = self._resolve_primary_tab()  # Identify current primary tab
        for open_page in list(
            self.browser_context.pages
        ):  # Iterate snapshot of all pages in context
            if (
                open_page is primary_tab or open_page.is_closed()
            ):  # Skip primary tab and closed pages
                continue  # Next page
            try:  # Close extra tab
                open_page.close()  # Close tab
            except PlaywrightError as close_err:  # Ignore close errors
                application_logger.debug(  # Emit debug log
                    "Ignored error closing extra tab: %s", close_err  # Error text
                )  # End of debug log


def close_browser_resource_quietly(  # Safely close a Browser or BrowserContext without propagating errors
    closable_resource: Browser | BrowserContext | None,
    resource_label: str,  # Accept resource and label for debug log
) -> None:  # Returns None
    """Close a Playwright Browser or BrowserContext without raising on shutdown errors."""  # Function docstring
    if closable_resource is None:  # Nothing to close
        return  # Exit early
    try:  # Attempt close
        closable_resource.close()  # Close browser or context
    except PlaywrightError as close_error:  # Swallow teardown errors
        application_logger.debug(
            "Failed to close %s: %s", resource_label, close_error
        )  # Log debug note


def minimize_browser_window(
    browser_context: BrowserContext, browser_page: Page
) -> None:  # Minimize the Chromium window through the DevTools protocol
    """Minimize the Chromium window of browser_page; failures are logged and ignored."""  # Function docstring
    try:  # Use a short-lived DevTools session
        cdp_session = browser_context.new_cdp_session(
            browser_page
        )  # Open DevTools session for the page
        try:  # Always detach the session
            window_info = cdp_session.send(
                "Browser.getWindowForTarget"
            )  # Look up the window id
            cdp_session.send(  # Ask Chromium to minimize that window
                "Browser.setWindowBounds",  # DevTools method
                {
                    "windowId": window_info["windowId"],
                    "bounds": {"windowState": "minimized"},
                },  # Target window state
            )  # End of setWindowBounds
        finally:  # Detach even when minimizing failed
            cdp_session.detach()  # Close the DevTools session
        application_logger.debug("Chromium window minimized.")  # Log success
    except (
        PlaywrightError
    ) as minimize_error:  # Not fatal: the browser still works unminimized
        application_logger.debug(
            "Could not minimize Chromium window: %s", minimize_error
        )  # Log debug note


def build_regular_chrome_user_agent(
    browser_version: str,
) -> str:  # Build the user agent a normal (non-headless) Chrome would send
    """Return a normal Chrome user agent string, because headless Chromium announces itself as 'HeadlessChrome'."""  # Function docstring
    if sys.platform == "win32":  # Windows
        platform_token = "Windows NT 10.0; Win64; x64"  # Windows platform part
    elif sys.platform == "darwin":  # macOS
        platform_token = "Macintosh; Intel Mac OS X 10_15_7"  # macOS platform part
    else:  # Linux and everything else
        platform_token = "X11; Linux x86_64"  # Linux platform part
    return f"Mozilla/5.0 ({platform_token}) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/{browser_version} Safari/537.36"  # Full user agent


def launch_chromium_session(  # Launch Chromium browser, configure context, route, and single-tab guard
    playwright_driver: Playwright,
    settings: AutomationSettings,  # Accept Playwright instance and settings
) -> tuple[
    Browser, BrowserContext, Page, SingleTabGuard
]:  # Return tuple of (browser, context, page, tab_guard)
    """Launch Chromium, a context, the primary page, export interception, and the tab guard."""  # Function docstring
    chromium_launch_args = [
        "--disable-dev-shm-usage"
    ]  # Prevent /dev/shm exhaustion in containers/multi-worker runs
    if not settings.headless:  # Window flags only matter when a window exists
        chromium_launch_args.extend(
            [  # Start minimized and stop Chromium from freezing a minimized or hidden window
                "--start-minimized",  # Ask Chromium to open its window minimized
                "--disable-backgrounding-occluded-windows",  # Keep a covered or minimized window running at full speed
                "--disable-renderer-backgrounding",  # Keep renderer processes at normal priority
                "--disable-background-timer-throttling",  # Keep timers firing in a minimized window
            ]
        )  # End of window flags
    chromium_launch_args.extend(
        [  # Flags that cut Chromium's RAM and background work
            "--disable-gpu",  # No GPU process
            "--disable-extensions",  # No extension processes
            "--disable-background-networking",  # No background update or telemetry traffic
            "--disable-component-update",  # No component updater
            "--disable-sync",  # No account sync
            "--disable-default-apps",  # No default apps
            "--no-first-run",  # Skip first-run work
            "--mute-audio",  # No audio pipeline
            "--renderer-process-limit=1",  # Share one renderer process
            "--disable-features=Translate,MediaRouter,OptimizationHints",  # Turn off unused features
        ]
    )  # End of memory flags
    if (
        hasattr(os, "geteuid") and os.geteuid() == 0
    ):  # Add --no-sandbox when running as root on Linux
        chromium_launch_args.append("--no-sandbox")  # Append sandbox flag
    chromium_launch_options: dict[str, Any] = (
        {  # Build keyword arguments for chromium.launch()
            "headless": settings.headless,  # Headless mode boolean
            "timeout": settings.browser_launch_timeout_milliseconds,  # Launch timeout
            "args": chromium_launch_args,  # CLI flags
        }
    )  # End of chromium_launch_options
    if settings.proxy_server:  # Configure proxy if provided in settings
        parsed_proxy = urlparse(settings.proxy_server)  # Parse proxy URL components
        proxy_configuration: dict[str, str] = {  # Build Playwright proxy dict
            "server": f"{parsed_proxy.scheme or 'http'}://{parsed_proxy.hostname}:{parsed_proxy.port or 80}"  # Host:port
        }  # End of proxy_configuration
        if parsed_proxy.username:  # Include proxy credentials if present
            proxy_configuration["username"] = parsed_proxy.username  # Proxy username
            proxy_configuration["password"] = (
                parsed_proxy.password or ""
            )  # Proxy password
        chromium_launch_options["proxy"] = proxy_configuration  # Attach proxy config
    browser_instance = playwright_driver.chromium.launch(
        **chromium_launch_options
    )  # Launch Chromium process
    try:  # Configure context and primary page, closing browser on any setup error
        context_options: dict[str, Any] = {
            "accept_downloads": True
        }  # Context settings: allow report downloads
        if (
            settings.headless
        ):  # Headless Chromium would otherwise send a user agent containing 'HeadlessChrome'
            context_options["user_agent"] = build_regular_chrome_user_agent(
                browser_instance.version
            )  # Look like a normal Chrome
        browser_context = browser_instance.new_context(
            **context_options
        )  # Create isolated browser context
        browser_context.set_default_timeout(
            settings.element_timeout_milliseconds
        )  # Set default locator timeout
        browser_context.set_default_navigation_timeout(  # Set default navigation timeout
            settings.navigation_timeout_milliseconds  # Navigation timeout in ms
        )  # End of set_default_navigation_timeout
        browser_context.add_init_script(
            PREVENT_POPUP_SCRIPT
        )  # Inject popup-to-iframe script
        browser_context.route(  # Skip media and fonts: the report pages do not need them and they cost RAM
            "**/*",  # Match every request
            lambda route: (
                route.abort()
                if route.request.resource_type in ("media", "font")
                else route.fallback()
            ),  # Abort media/fonts, pass the rest on
        )  # End of resource route
        browser_context.route(
            EXPORT_REQUEST_URL_PATTERN, intercept_export_route
        )  # Intercept ReportViewer export URLs
        primary_page = browser_context.new_page()  # Open single primary page
        single_tab_guard = SingleTabGuard(
            browser_context, primary_page
        )  # Attach single-tab guard
        single_tab_guard.close_all_extra_tabs()  # Ensure no extra tabs exist
        if (
            not settings.headless
        ):  # Minimize the real window (the flag alone is ignored by some window managers)
            minimize_browser_window(
                browser_context, primary_page
            )  # Best-effort minimize
    except BaseException:  # Clean up launched browser if context/page setup fails
        close_browser_resource_quietly(browser_instance, "browser")  # Close browser
        raise  # Re-raise setup exception
    return (
        browser_instance,
        browser_context,
        primary_page,
        single_tab_guard,
    )  # Return initialized session objects


# ------------------------------------------------------------------------------ # Section divider: resilience & network
# Resilience: heartbeat, lock guard, connectivity diagnostics # Section title: resilience and connectivity
# ------------------------------------------------------------------------------ # Section divider: resilience & network
active_circuit_breaker: "FailureCircuitBreaker | None" = (
    None  # Global reference to active FailureCircuitBreaker
)


def send_run_heartbeat() -> None:  # Check the global abort flag
    """Stop this thread if the run was aborted by another worker or a signal."""  # Function docstring
    if (
        abort_event.is_set()
    ):  # Abort immediately if another thread or signal halted the run
        raise WorkerAbortedError(
            "Run aborted by another worker or signal."
        )  # Raise WorkerAbortedError


def sleep_with_heartbeat(
    sleep_seconds: float,
) -> None:  # Interruptible sleep that periodically checks abort_event
    """Sleep in short slices while sending heartbeats and checking abort status."""  # Function docstring
    sleep_deadline = time.monotonic() + max(
        sleep_seconds, 0.0
    )  # Compute target wake-up timestamp
    while True:  # Loop in <=5-second slices until deadline
        seconds_remaining = (
            sleep_deadline - time.monotonic()
        )  # Compute remaining sleep time
        if seconds_remaining <= 0:  # Deadline reached
            return  # Exit sleep
        time.sleep(min(seconds_remaining, 5.0))  # Sleep at most 5 seconds per slice
        send_run_heartbeat()  # Check abort flag


def compute_jittered_backoff_seconds(  # Calculate exponential backoff delay with random jitter
    attempt_number: int,
    base_seconds: float,
    cap_seconds: float,  # Accept 1-based attempt, base delay, and cap
) -> float:  # Return jittered sleep duration in seconds
    """Compute exponential backoff with +/-25% jitter capped at cap_seconds."""  # Function docstring
    exponential_delay = min(  # Compute capped exponential delay
        cap_seconds,
        base_seconds
        * (2 ** max(attempt_number - 1, 0)),  # Double delay per attempt up to cap
    )  # End of min()
    return exponential_delay * random.uniform(0.75, 1.25)  # Apply +/-25% random jitter


def pause_between_items(
    settings: AutomationSettings,
) -> None:  # Pause briefly between consecutive server requests
    """Pause briefly between exported items (per worker) when configured."""  # Function docstring
    if settings.delay_between_items_max_seconds <= 0:  # Skip pause when disabled
        return  # Exit immediately
    sleep_with_heartbeat(  # Sleep random duration within configured window
        random.uniform(  # Draw uniform random delay
            settings.delay_between_items_min_seconds,  # Minimum delay
            settings.delay_between_items_max_seconds,  # Maximum delay
        )  # End of uniform()
    )  # End of sleep_with_heartbeat


def probe_dla_website(
    settings: AutomationSettings,
) -> tuple[bool, str]:  # Test HTTP(S) reachability of DLA portal
    """Probe the DLA QPL home page over HTTP(S) and return (is_reachable, status_detail)."""  # Function docstring
    probe_tls_context = (
        ssl.create_default_context()
    )  # Create TLS context for HTTPS probe
    probe_tls_context.check_hostname = (
        False  # Allow probe even if government root cert isn't in local bundle
    )
    probe_tls_context.verify_mode = (
        ssl.CERT_NONE
    )  # Skip certificate verification for reachability probe
    proxy_mapping = (  # Build proxy handler dictionary when proxy_server is configured
        {
            "http": settings.proxy_server,
            "https": settings.proxy_server,
        }  # Proxy endpoints
        if settings.proxy_server  # Check if proxy configured
        else {}  # Direct connection
    )  # End of proxy_mapping
    url_opener = urllib.request.build_opener(  # Construct urllib opener with proxy and TLS handlers
        urllib.request.ProxyHandler(proxy_mapping),  # Proxy handler
        urllib.request.HTTPSHandler(context=probe_tls_context),  # Custom TLS handler
    )  # End of build_opener
    probe_request = urllib.request.Request(  # Create HTTP GET request to home_page_url
        settings.home_page_url,
        headers={"User-Agent": PROBE_USER_AGENT},  # Set User-Agent header
    )  # End of Request
    try:  # Perform HTTP request with timeout
        with url_opener.open(  # Open connection to DLA home page
            probe_request,
            timeout=settings.connectivity_probe_timeout_seconds,  # Apply probe timeout
        ) as probe_response:  # Context manager closing response
            probe_response.read(
                1024
            )  # Read first 1 KB to confirm response body streams
            return True, f"HTTP {probe_response.status}"  # Site is reachable
    except urllib.error.HTTPError as http_error:  # Handle HTTP error status codes
        if http_error.code >= 500:  # Treat 5xx server errors as site outage
            return False, f"HTTP {http_error.code}"  # Server unavailable
        return (
            True,
            f"HTTP {http_error.code} (server reachable)",
        )  # 4xx means server responded
    except (  # Catch network, DNS, TLS, and socket errors
        urllib.error.URLError,  # URL/connection failure
        http.client.HTTPException,  # Malformed HTTP response
        OSError,  # Socket timeout/reset
        ValueError,  # Invalid URL
    ) as network_error:  # Reachability check failed
        return (
            False,
            f"{type(network_error).__name__}: {network_error}",
        )  # Return failure reason


def test_tcp_endpoint(  # Attempt raw TCP handshake to host:port within timeout
    target_host: str,
    target_port: int,
    timeout_seconds: float,  # Accept IP/host, port, and timeout
) -> bool:  # Return True if TCP connection succeeds
    """Return True if a TCP connection to target_host:target_port succeeds within timeout_seconds."""  # Function docstring
    try:  # Open TCP socket
        with socket.create_connection(  # Attempt TCP connect
            (target_host, target_port),
            timeout=timeout_seconds,  # Target address and timeout
        ):  # Connection succeeded
            return True  # Endpoint reachable
    except OSError:  # Connection refused, timed out, or unreachable
        return False  # Endpoint unreachable


def diagnose_network_state(
    settings: AutomationSettings,
) -> tuple[str, str]:  # Classify outage as ok, internet_down, dns_down, or site_down
    """Classify connectivity as 'ok', 'internet_down', 'dns_down', or 'site_down'."""  # Function docstring
    website_reachable, status_detail = probe_dla_website(
        settings
    )  # Probe DLA website first
    if website_reachable:  # Site responded normally
        return "ok", status_detail  # Healthy connectivity
    short_probe_timeout = min(
        5.0, float(settings.connectivity_probe_timeout_seconds)
    )  # Cap raw TCP probe timeout at 5s
    if not any(  # Test raw TCP connectivity to public DNS IP addresses
        test_tcp_endpoint(host, port, short_probe_timeout)  # Probe IP:443
        for host, port in INTERNET_PROBE_TARGETS  # Check 1.1.1.1, 8.8.8.8, 9.9.9.9
    ):  # None of the public IP endpoints responded
        return "internet_down", status_detail  # Local internet link is down
    try:  # Test DNS resolution of DLA portal hostname
        socket.getaddrinfo(
            urlparse(settings.home_page_url).hostname or "", 443
        )  # Resolve hostname
    except OSError:  # DNS resolution failed
        return "dns_down", status_detail  # DNS service is down
    return "site_down", status_detail  # Internet and DNS work, but DLA server is down


def wait_for_network_recovery_unlocked(
    settings: AutomationSettings,
) -> float:  # Poll until connectivity recovers or max wait expires
    """Wait until connectivity recovers across consecutive checks; return seconds waited."""  # Function docstring
    send_run_heartbeat()  # Check abort status before probing
    connectivity_state, status_detail = diagnose_network_state(
        settings
    )  # Run initial connectivity diagnosis
    if connectivity_state == "ok":  # Return immediately if healthy
        return 0.0  # Zero seconds waited
    outage_start_time = time.monotonic()  # Record outage start timestamp
    application_logger.warning(  # Log initial outage warning
        "Connectivity issue: %s (%s). Waiting up to %s to recover.",  # Warning format
        CONNECTIVITY_DESCRIPTIONS[connectivity_state],  # Human outage cause
        status_detail,  # Probe diagnostic detail
        format_duration_hms(settings.max_outage_wait_seconds),  # Max wait duration
    )  # End of warning log
    progress_tracker.set_workflow_state(  # Update workflow status banner
        f"WAITING: {CONNECTIVITY_DESCRIPTIONS[connectivity_state]}"  # Outage state message
    )  # End of set_workflow_state
    poll_interval_seconds = float(
        settings.outage_poll_initial_seconds
    )  # Start with initial poll interval
    consecutive_healthy_checks = 0  # Counter of consecutive successful recovery checks
    while True:  # Loop until recovered or max_outage_wait_seconds exceeded
        if (
            time.monotonic() - outage_start_time > settings.max_outage_wait_seconds
        ):  # Check max outage budget
            progress_tracker.set_workflow_state(
                "ABORTED: outage lasted too long"
            )  # Update workflow state
            raise OutageAbortError(  # Abort run after prolonged outage
                f"Gave up after waiting {format_duration_hms(time.monotonic() - outage_start_time)}: "  # Elapsed wait
                f"{CONNECTIVITY_DESCRIPTIONS[connectivity_state]} ({status_detail})."  # Failure cause
            )  # End of raise
        sleep_with_heartbeat(poll_interval_seconds)  # Wait before next probe
        connectivity_state, status_detail = diagnose_network_state(
            settings
        )  # Re-probe connectivity
        if connectivity_state == "ok":  # Probe succeeded
            consecutive_healthy_checks += 1  # Increment healthy streak
            if (
                consecutive_healthy_checks >= settings.outage_recovery_confirmations
            ):  # Require N consecutive passes
                break  # Connectivity confirmed restored
            poll_interval_seconds = 5.0  # Use short 5s interval for confirmation probes
            continue  # Run next confirmation check
        consecutive_healthy_checks = 0  # Reset healthy streak on failed probe
        poll_interval_seconds = min(  # Exponentially back off poll interval up to cap
            float(settings.outage_poll_cap_seconds),
            poll_interval_seconds * 1.6,  # Increase interval by 1.6x
        )  # End of min()
        application_logger.warning(  # Log ongoing outage status
            "Still waiting: %s (%s). Waited %s; next check in %.0fs.",  # Warning format
            CONNECTIVITY_DESCRIPTIONS[connectivity_state],  # Outage description
            status_detail,  # Probe detail
            format_duration_hms(
                time.monotonic() - outage_start_time
            ),  # Elapsed outage duration
            poll_interval_seconds,  # Next poll delay
        )  # End of warning log
    total_waited_seconds = (
        time.monotonic() - outage_start_time
    )  # Compute total outage wait duration
    application_logger.info(  # Log recovery confirmation
        "Connectivity restored after %s.",
        format_duration_hms(total_waited_seconds),  # Formatted wait time
    )  # End of info log
    progress_tracker.set_workflow_state("RUNNING")  # Restore RUNNING state banner
    return total_waited_seconds  # Return seconds waited


def wait_for_network_recovery(
    settings: AutomationSettings,
) -> float:  # Coordinate outage waiting across worker threads
    """Serialize outage waits so one worker polls while the others wait; return seconds this caller was blocked."""  # Function docstring
    wait_started_at = time.monotonic()  # Record when caller entered wait
    lock_was_free = network_recovery_lock.acquire(
        blocking=False
    )  # Try non-blocking acquire to see if another worker is polling
    if not lock_was_free:  # Another worker is already polling connectivity
        network_recovery_lock.acquire()  # Block until the polling worker finishes recovery
    try:  # Verify connectivity inside lock
        waited_seconds = wait_for_network_recovery_unlocked(
            settings
        )  # Poll or confirm healthy state
    finally:  # Always release network_recovery_lock
        network_recovery_lock.release()  # Release lock
    if (
        waited_seconds > 0 or not lock_was_free
    ):  # Return total time caller was delayed by outage
        return time.monotonic() - wait_started_at  # Elapsed wait duration
    return 0.0  # No outage occurred


def verify_available_disk_space(
    settings: AutomationSettings,
) -> None:  # Ensure sufficient free disk space before downloading
    """Verify output_directory is accessible and has at least min_free_disk_megabytes free."""  # Function docstring
    try:  # Query filesystem disk usage statistics
        disk_usage_stats = shutil.disk_usage(
            settings.output_directory
        )  # Read total/used/free bytes
    except OSError as disk_error:  # Abort if output directory becomes inaccessible
        progress_tracker.set_workflow_state(
            "ABORTED: output folder unavailable"
        )  # Update workflow state
        raise DiskSpaceError(  # Raise DiskSpaceError
            f"Cannot read disk usage of {settings.output_directory}: {disk_error}"  # Error detail
        ) from disk_error  # Chain OS error
    free_megabytes = disk_usage_stats.free / (
        1024 * 1024
    )  # Convert free bytes to megabytes
    if (
        free_megabytes < settings.min_free_disk_megabytes
    ):  # Enforce minimum free disk space threshold
        progress_tracker.set_workflow_state(
            "ABORTED: disk space low"
        )  # Update workflow state
        raise DiskSpaceError(  # Raise DiskSpaceError
            f"Only {free_megabytes:.0f} MB free in {settings.output_directory}; "  # Current free MB
            f"at least {settings.min_free_disk_megabytes} MB required."  # Required minimum MB
        )  # End of raise


def verify_output_directory_writable(
    settings: AutomationSettings,
) -> None:  # Verify output folder exists and has RWX permissions
    """Verify output_directory exists and is writable without creating probe files."""  # Function docstring
    if (
        not settings.output_directory.exists() or not settings.output_directory.is_dir()
    ):  # Check directory existence
        raise PreflightError(  # Raise PreflightError if missing
            f"Output folder does not exist ({settings.output_directory})."  # Error message
        )  # End of raise
    if not os.access(
        settings.output_directory, os.R_OK | os.W_OK | os.X_OK
    ):  # Verify read/write/traverse permissions
        raise PreflightError(  # Raise PreflightError if not writable
            f"Output folder is not writable ({settings.output_directory})."  # Error message
        )  # End of raise


# ------------------------------------------------------------------------------ # Section divider: browser session
# Browser session management (one ManagedBrowserSession per worker thread) # Section title: browser lifecycle
# ------------------------------------------------------------------------------ # Section divider: browser session
class ManagedBrowserSession:  # Manages on-demand Chromium startup, health checks, and immediate shutdown
    """Manage a Chromium browser's lifecycle, health checks, and crash recovery."""  # Class docstring

    def __init__(  # Initialize session wrapper that starts the Playwright driver only on first use
        self,
        driver_provider: Callable[[], Playwright],
        settings: AutomationSettings,  # Accept driver factory and settings
    ) -> None:  # Returns None
        self.driver_provider = (
            driver_provider  # Starts (once) and returns the worker's Playwright driver
        )
        self.settings = settings  # Runtime settings
        self.browser_instance: Browser | None = (
            None  # Active Chromium Browser or None when closed
        )
        self.browser_context: BrowserContext | None = (
            None  # Active BrowserContext or None when closed
        )
        self.primary_page: Page | None = None  # Active primary Page or None when closed
        self.single_tab_guard: SingleTabGuard | None = (
            None  # Active SingleTabGuard or None when closed
        )
        self.consecutive_crash_restarts = (
            0  # Counter of consecutive unexpected browser restarts
        )

    def start_browser(
        self,
    ) -> None:  # Launch Chromium and attach context, page, and tab guard
        """Launch Chromium and store browser, context, primary page, and tab guard."""  # Method docstring
        try:  # Launch Chromium session
            (  # Unpack returned session objects
                self.browser_instance,  # Browser instance
                self.browser_context,  # BrowserContext instance
                self.primary_page,  # Primary Page instance
                self.single_tab_guard,  # SingleTabGuard instance
            ) = launch_chromium_session(
                self.driver_provider(), self.settings
            )  # Start the driver if needed, then launch the browser
        except (
            PlaywrightError
        ) as launch_error:  # Clean up and wrap Playwright launch error
            self.stop_browser()  # Ensure partial resources are closed
            raise ReportAutomationError(  # Raise standardized error
                f"Could not launch Chromium: {launch_error}"  # Error detail
            ) from launch_error  # Chain Playwright error

    def stop_browser(
        self,
    ) -> None:  # Close browser context and Chromium process immediately
        """Close the browser context and browser without raising."""  # Method docstring
        close_browser_resource_quietly(
            self.browser_context, "browser context"
        )  # Close context
        close_browser_resource_quietly(
            self.browser_instance, "browser"
        )  # Close browser
        self.browser_instance = None  # Clear browser reference
        self.browser_context = None  # Clear context reference
        self.primary_page = None  # Clear page reference
        self.single_tab_guard = None  # Clear tab guard reference

    def restart_browser(
        self, restart_reason: str
    ) -> None:  # Stop and relaunch Chromium cleanly
        """Stop the current browser and start a fresh one."""  # Method docstring
        application_logger.warning(
            "Restarting browser: %s.", restart_reason
        )  # Log restart reason
        self.stop_browser()  # Close existing browser
        self.start_browser()  # Launch replacement browser

    def is_browser_healthy(
        self,
    ) -> bool:  # Check whether Chromium is connected and primary tab is open
        """Return True if the browser is connected and the primary page is open."""  # Method docstring
        try:  # Inspect connection and page status
            return (  # Require non-None, connected browser and open primary page
                self.browser_instance is not None  # Browser exists
                and self.browser_instance.is_connected()  # CDP connection active
                and self.primary_page is not None  # Page exists
                and not self.primary_page.is_closed()  # Page not closed
            )  # End of health check
        except PlaywrightError:  # Treat Playwright communication errors as unhealthy
            return False  # Browser unhealthy

    def ensure_browser_healthy(
        self,
    ) -> (
        None
    ):  # Restart browser if crashed, respecting max_consecutive_browser_restarts
        """Restart the browser if unhealthy, raising FatalAutomationError if the restart cap is exceeded."""  # Method docstring
        if self.is_browser_healthy():  # Return immediately when healthy
            return  # Healthy
        self.consecutive_crash_restarts += 1  # Increment consecutive crash counter
        if (  # Abort run if browser repeatedly crashes without completing any item
            self.consecutive_crash_restarts  # Current restart count
            > self.settings.max_consecutive_browser_restarts  # Configured cap
        ):  # Cap exceeded
            raise FatalAutomationError(  # Raise fatal error to stop run
                f"Browser crashed {self.consecutive_crash_restarts - 1} times without a successful item."  # Error message
            )  # End of raise
        self.restart_browser(
            "browser or primary tab closed unexpectedly"
        )  # Relaunch browser


def ensure_browser_started(  # Start Chromium only when a report is absent from DB and local disk
    browser_session: ManagedBrowserSession,
    settings: AutomationSettings,  # Accept session and settings
) -> ManagedBrowserSession:  # Return healthy ManagedBrowserSession
    """Start Chrome only when needed (after confirming connectivity) and return the session."""  # Function docstring
    if (
        not browser_session.is_browser_healthy()
    ):  # Launch only if not already open and healthy
        wait_for_network_recovery(
            settings
        )  # Confirm network reachability before launching Chromium
        browser_session.stop_browser()  # Clean up any stale handles
        browser_session.start_browser()  # Launch Chromium
    return browser_session  # Return active session


def close_browser_when_not_needed(  # Immediately close Chromium after server request completes or when cached
    browser_session: (
        ManagedBrowserSession | None
    ),  # Accept optional ManagedBrowserSession
) -> None:  # Returns None
    """Close Chrome immediately when no web requests are pending."""  # Function docstring
    if browser_session is not None:  # Close browser if session exists
        browser_session.stop_browser()  # Shut down Chromium immediately


class WorkerSlot:  # Owns a dedicated Playwright driver and ManagedBrowserSession for one worker thread
    """Per-thread Playwright driver and browser session."""  # Class docstring

    def __init__(
        self, settings: AutomationSettings
    ) -> None:  # Prepare a slot without starting any process
        self.playwright_driver: Playwright | None = (
            None  # Started lazily by get_driver()
        )
        self.browser_session = ManagedBrowserSession(
            self.get_driver, settings
        )  # Session starts the driver only when Chrome is needed

    def get_driver(self) -> Playwright:  # Start the Playwright driver on first use
        """Return this slot's Playwright driver, starting it (a Node process) only the first time."""  # Method docstring
        if self.playwright_driver is None:  # Not started yet
            application_logger.debug(
                "Starting Playwright driver (a report must be fetched from the server)."
            )  # Log the start
            self.playwright_driver = (
                sync_playwright().start()
            )  # Launch dedicated Playwright driver
        return self.playwright_driver  # Return the running driver

    def shutdown(
        self,
    ) -> None:  # Close browser and stop Playwright driver on thread exit
        """Close this slot's browser and stop its Playwright driver."""  # Method docstring
        self.browser_session.stop_browser()  # Ensure Chromium is closed
        if (
            self.playwright_driver is None
        ):  # No driver was ever started, nothing else to stop
            return  # Done
        try:  # Stop Playwright driver subprocess
            self.playwright_driver.stop()  # Terminate Playwright driver
        except Exception as stop_error:  # Swallow shutdown errors
            application_logger.debug(  # Emit debug log
                "Ignored error stopping Playwright: %s", stop_error  # Error detail
            )  # End of debug log


class FailureCircuitBreaker:  # Global circuit breaker pausing workers after repeated consecutive failures
    """Cool down after consecutive item failures; every worker pauses while one cools down."""  # Class docstring

    def __init__(
        self, settings: AutomationSettings
    ) -> None:  # Initialize failure counters and locks
        self.settings = settings  # Store settings
        self.consecutive_failure_count = (
            0  # Streak of consecutive failed items across workers
        )
        self.cooldown_trip_count = 0  # Number of times cooldown has triggered
        self.state_lock = threading.Lock()  # Lock protecting counters
        self.cooldown_gate = threading.Lock()  # Gate lock held while cooling down

    def wait_until_not_cooling_down(
        self,
    ) -> None:  # Block caller while another worker is executing cooldown
        with self.cooldown_gate:  # Acquire and immediately release gate lock
            pass  # Proceed once cooldown completes

    def record_item_success(
        self,
    ) -> None:  # Reset failure streak and trip count on any item success
        with self.state_lock:  # Synchronize counter reset
            self.consecutive_failure_count = 0  # Reset consecutive failures
            self.cooldown_trip_count = 0  # Reset trip count

    def record_item_failure(  # Increment failure streak and trigger cooldown or abort when thresholds hit
        self,
        item_label: str,
        browser_session: ManagedBrowserSession,  # Accept failed item label and browser session
    ) -> None:  # Returns None or raises CircuitBreakerError
        with self.state_lock:  # Synchronize counter updates
            self.consecutive_failure_count += 1  # Increment failure streak
            if (  # Exit if failure streak has not reached threshold
                self.consecutive_failure_count  # Current streak
                < self.settings.circuit_breaker_failure_threshold  # Configured threshold
            ):  # Below threshold
                return  # Do not trip breaker yet
            if not self.cooldown_gate.acquire(
                blocking=False
            ):  # If another worker already owns cooldown, return
                return  # Cooldown already underway
            self.cooldown_trip_count += 1  # Increment trip counter
            trip_number = self.cooldown_trip_count  # Local copy of trip number
            failure_total = (
                self.consecutive_failure_count
            )  # Local copy of failure streak
            if (
                trip_number > self.settings.circuit_breaker_max_trips
            ):  # Abort if max cooldown trips exceeded
                self.cooldown_gate.release()  # Release gate before raising
                progress_tracker.set_workflow_state(
                    "ABORTED: repeated failures"
                )  # Update workflow state
                raise CircuitBreakerError(  # Abort run
                    f"{failure_total} consecutive failures after {trip_number - 1} cooldown(s); last: {item_label}."  # Error message
                )  # End of raise
        try:  # Execute cooldown sleep and connectivity check while holding cooldown_gate
            application_logger.error(  # Log circuit breaker trip
                "%d items failed in a row (last: %s). Cooling down for %s (trip %d/%d).",  # Error format
                failure_total,  # Consecutive failure count
                item_label,  # Last failed item
                format_duration_hms(
                    self.settings.circuit_breaker_cooldown_seconds
                ),  # Cooldown duration
                trip_number,  # Current trip index
                self.settings.circuit_breaker_max_trips,  # Max trips
            )  # End of error log
            progress_tracker.set_workflow_state(
                "COOLING DOWN after repeated failures"
            )  # Update workflow state
            sleep_with_heartbeat(
                self.settings.circuit_breaker_cooldown_seconds
            )  # Sleep through cooldown with heartbeats
            wait_for_network_recovery(self.settings)  # Verify network before resuming
            try:  # Restart browser if open
                browser_session.restart_browser(
                    "cooldown finished"
                )  # Refresh browser state
            except ReportAutomationError as restart_error:  # Log if restart fails
                application_logger.warning(  # Emit warning
                    "Browser restart after cooldown failed: %s",
                    restart_error,  # Error detail
                )  # End of warning log
            with self.state_lock:  # Partially relax failure count so one more failure re-trips if issue persists
                self.consecutive_failure_count = max(  # Set streak to threshold - 1
                    self.settings.circuit_breaker_failure_threshold - 1, 0  # Floor at 0
                )  # End of max()
            progress_tracker.set_workflow_state("RUNNING")  # Restore RUNNING state
        finally:  # Always release cooldown_gate so waiting workers resume
            self.cooldown_gate.release()  # Release gate lock


def replace_frozen_browser_tab(  # Replace an unresponsive tab with a clean tab inside the same context
    browser_session: ManagedBrowserSession,
    settings: AutomationSettings,  # Accept session and settings
) -> Page | None:  # Return replacement Page or None on failure
    """Close the unresponsive tab, open a new tab in the same context, and return it."""  # Function docstring
    if (
        browser_session.browser_context is None
    ):  # Cannot open tab without active context
        return None  # Return None
    previous_browser_page = (
        browser_session.primary_page
    )  # Reference old tab to close after replacement opens
    tab_guard = browser_session.single_tab_guard  # Reference SingleTabGuard
    if (
        tab_guard is not None
    ):  # Temporarily suspend guard so it does not auto-close the new tab
        tab_guard.suspended = True  # Suspend guard
    try:  # Open new tab and adopt it as primary_page
        new_browser_page = (
            browser_session.browser_context.new_page()
        )  # Create fresh Page
        new_browser_page.set_default_timeout(
            settings.element_timeout_milliseconds
        )  # Apply element timeout
        new_browser_page.set_default_navigation_timeout(  # Apply navigation timeout
            settings.navigation_timeout_milliseconds  # Navigation timeout ms
        )  # End of set_default_navigation_timeout
        if tab_guard is not None:  # Update guard's primary page pointer
            tab_guard.adopt_primary_page(new_browser_page)  # Adopt new page
        browser_session.primary_page = new_browser_page  # Update session's primary_page
    except PlaywrightError as new_tab_error:  # Handle tab creation failure
        application_logger.warning(  # Log warning
            "Could not open replacement browser tab: %s", new_tab_error  # Error detail
        )  # End of warning log
        return None  # Return None
    finally:  # Always re-enable SingleTabGuard
        if tab_guard is not None:  # Resume guard enforcement
            tab_guard.suspended = False  # Unsuspend guard
    if (
        previous_browser_page is not None and not previous_browser_page.is_closed()
    ):  # Close old unresponsive tab
        try:  # Close without running beforeunload handlers
            previous_browser_page.close(run_before_unload=False)  # Force-close old tab
        except PlaywrightError as close_tab_error:  # Ignore errors closing frozen tab
            application_logger.debug(  # Emit debug log
                "Ignored error closing previous tab: %s",
                close_tab_error,  # Error detail
            )  # End of debug log
    return new_browser_page  # Return fresh Page


def reset_stuck_page_to_home(  # Recover browser session by opening a clean tab and loading DLA home page
    browser_session: ManagedBrowserSession,
    settings: AutomationSettings,  # Accept session and settings
) -> None:  # Returns None
    """Open a fresh tab (closing the frozen one) and navigate to the DLA home page."""  # Function docstring
    if not browser_session.is_browser_healthy():  # Ensure browser process is alive
        try:  # Restart browser if crashed
            browser_session.ensure_browser_healthy()  # Check/restart browser
        except FatalAutomationError:  # Propagate fatal restart cap errors
            raise  # Re-raise fatal error
        except ReportAutomationError:  # Ignore non-fatal restart errors during cleanup
            return  # Exit cleanup
    target_page = (  # Replace frozen tab or fall back to existing primary_page
        replace_frozen_browser_tab(browser_session, settings)  # Open clean tab
        or browser_session.primary_page  # Fallback page
    )  # End of target_page selection
    if target_page is None:  # Exit if no page available
        return  # Exit helper
    try:  # Navigate fresh tab back to DLA home page
        navigate_to_dla_home_page(target_page, settings)  # Load home page
    except (
        ReportAutomationError
    ) as home_navigation_error:  # Warn if home navigation fails
        application_logger.warning(  # Emit warning
            "Failed returning to home page after last attempt: %s",  # Warning format
            home_navigation_error,  # Error detail
        )  # End of warning log


def execute_with_recovery(  # Execute an item action with retries, outage recovery, and time budget enforcement
    stage_name: str,  # Stage name
    item_label: str,  # Item label
    operation_description: str,  # Human description for logs
    action_callable: Callable[[], object],  # Zero-argument action callable
    browser_session: ManagedBrowserSession,  # Worker's browser session
    settings: AutomationSettings,  # Runtime settings
    item_time_cap_seconds: float | None = None,  # Optional per-item timeout budget
) -> tuple[object, int]:  # Return (action_result, attempts_used)
    """Run action_callable with retries inside a per-item time budget; return (result, attempts_used)."""  # Function docstring
    item_start_time = time.monotonic()  # Record item start time
    attempt_counter = 0  # Initialize attempt counter
    most_recent_error: Exception | None = None  # Store latest retryable exception
    if item_time_cap_seconds is None:  # Default to max_item_seconds (capped at 90s)
        item_time_cap_seconds = min(
            float(settings.max_item_seconds), 90.0
        )  # Default cap

    while attempt_counter < settings.max_item_attempts:  # Loop up to max_item_attempts
        elapsed_item_seconds = (
            time.monotonic() - item_start_time
        )  # Compute elapsed item time
        if (
            attempt_counter > 0 and elapsed_item_seconds >= item_time_cap_seconds
        ):  # Enforce per-item time budget
            application_logger.warning(  # Log time budget expiration
                "%s: exceeded %.0fs limit; skipping to next item.",  # Warning format
                operation_description,  # Description
                item_time_cap_seconds,  # Time cap
            )  # End of warning log
            break  # Stop retrying this item
        send_run_heartbeat()  # Check abort flag
        attempt_counter += 1  # Increment attempt index
        single_attempt_start = time.monotonic()  # Start attempt timer
        try:  # Execute single attempt
            browser_session.ensure_browser_healthy()  # Verify browser is alive
            if browser_session.single_tab_guard is not None:  # Close any stray tabs
                browser_session.single_tab_guard.close_all_extra_tabs()  # Sweep tabs
            action_result = action_callable()  # Run export operation
            attempt_duration = (
                time.monotonic() - single_attempt_start
            )  # Compute attempt elapsed time
            if sqlite_state_store is not None:  # Log successful attempt in SQLite
                sqlite_state_store.record_attempt_result(  # Insert success row
                    stage_name,
                    item_label,
                    attempt_counter,
                    "success",
                    attempt_duration,  # Bind fields
                )  # End of record_attempt_result
            return action_result, attempt_counter  # Return result and attempt count
        except FatalAutomationError:  # Immediately propagate fatal errors
            raise  # Re-raise fatal error
        except (
            ReportAutomationError,
            PlaywrightError,
        ) as retryable_error:  # Catch retryable automation/browser errors
            attempt_duration = (
                time.monotonic() - single_attempt_start
            )  # Compute failed attempt duration
            most_recent_error = retryable_error  # Save latest error
            if sqlite_state_store is not None:  # Log failed attempt in SQLite
                sqlite_state_store.record_attempt_result(  # Insert failed attempt row
                    stage_name,  # Stage name
                    item_label,  # Item label
                    attempt_counter,  # Attempt number
                    "failed",  # Outcome
                    attempt_duration,  # Duration
                    error_message=str(retryable_error),  # Error description
                )  # End of record_attempt_result
            application_logger.warning(  # Log retryable attempt failure
                "%s failed (attempt %d/%d): %s",  # Warning format
                operation_description,  # Description
                attempt_counter,  # Current attempt
                settings.max_item_attempts,  # Max attempts
                retryable_error,  # Error text
            )  # End of warning log
            if isinstance(
                retryable_error, LocalStorageError
            ):  # Check disk space if local save failed
                verify_available_disk_space(settings)  # Verify free disk space
            if (
                time.monotonic() - item_start_time >= item_time_cap_seconds
            ):  # Stop if item time cap reached
                break  # Exit retry loop
            waited_outage_seconds = wait_for_network_recovery(
                settings
            )  # Pause if internet or site is down
            if waited_outage_seconds > 0:  # Outage occurred and recovered
                item_start_time += waited_outage_seconds  # Exclude outage duration from item time budget
                replace_frozen_browser_tab(
                    browser_session, settings
                )  # Open fresh tab after outage
                continue  # Retry immediately after recovery
            if (
                attempt_counter < settings.max_item_attempts
            ):  # Prepare backoff before next retry
                remaining_budget_seconds = (
                    item_time_cap_seconds
                    - (  # Compute remaining time budget
                        time.monotonic() - item_start_time  # Elapsed active time
                    )
                )  # End of remaining_budget_seconds
                if (
                    remaining_budget_seconds <= 3.0
                ):  # Skip retry if less than 3 seconds remain in budget
                    break  # Exit retry loop
                replace_frozen_browser_tab(
                    browser_session, settings
                )  # Replace potentially stuck tab
                backoff_pause_seconds = min(  # Compute jittered backoff bounded by remaining item budget
                    compute_jittered_backoff_seconds(  # Calculate exponential backoff
                        attempt_counter,  # Current attempt
                        settings.retry_backoff_base_seconds,  # Base delay
                        settings.retry_backoff_cap_seconds,  # Cap delay
                    ),  # End of compute_jittered_backoff_seconds
                    max(
                        remaining_budget_seconds - 1.0, 0.5
                    ),  # Leave at least 1s for final attempt
                )  # End of min()
                application_logger.info(  # Log retry pause
                    "Retrying %s in %.0fs.",  # Info template
                    operation_description,  # Description
                    backoff_pause_seconds,  # Pause seconds
                )  # End of info log
                sleep_with_heartbeat(
                    backoff_pause_seconds
                )  # Sleep with heartbeat checks

    if (
        browser_session.is_browser_healthy()
    ):  # Reset tab before moving on after exhausted retries
        reset_stuck_page_to_home(
            browser_session, settings
        )  # Navigate clean tab to home page
    raise ReportAutomationError(  # Raise final item failure error
        f"{operation_description} failed after {attempt_counter} attempt(s): {most_recent_error}"  # Summary message
    ) from most_recent_error  # Chain last exception


def process_workflow_item(  # Gatekeeper: check DB & local disk first, only launch browser if missing from both
    stage_name: str,  # Stage identifier
    item_label: str,  # Item identifier
    already_available_in_db_or_disk: bool,  # True when valid artifacts already exist in DB or local disk
    export_action: Callable[
        [], object
    ],  # Callable performing browser export when cache misses
    skipped_return_value: object,  # Value returned when item is skipped via DB/local cache
    browser_session: ManagedBrowserSession,  # Worker's ManagedBrowserSession
    settings: AutomationSettings,  # Runtime settings
    item_time_cap_seconds: float | None = None,  # Optional time budget
) -> tuple[bool, object]:  # Return (succeeded_boolean, result_object)
    """Check DB/local disk first; only launch browser and call server if absent from both."""  # Function docstring
    send_run_heartbeat()  # Check abort status
    if (
        already_available_in_db_or_disk
    ):  # Step 1 & 2: Satisfied from SQLite DB or local files
        close_browser_when_not_needed(
            browser_session
        )  # Ensure Chromium is closed when no server call is needed
        if sqlite_state_store is not None:  # Record the data source for this item
            sqlite_state_store.record_data_source(
                stage_name,
                item_label,
                "local_file",
                "valid local files, now recorded in SQLite",
            )  # Source = local file
        progress_tracker.finish_stage_item(
            stage_name, "skipped", item_label=item_label
        )  # Record skipped status in DB & progress
        return True, skipped_return_value  # Return success without touching network

    if sqlite_state_store is not None:  # Record that the server is needed for this item
        sqlite_state_store.record_data_source(
            stage_name, item_label, "server", "not in SQLite and no valid local file"
        )  # Source = server
    verify_available_disk_space(
        settings
    )  # Step 3: Verify disk space before server request
    ensure_browser_started(
        browser_session, settings
    )  # Launch Chromium only now because server fetch is required
    progress_tracker.begin_stage_item(
        stage_name, item_label
    )  # Mark item ongoing in DB & progress
    try:  # Execute server export with retry/recovery wrapper
        export_result, attempts_used = execute_with_recovery(  # Run export_action
            stage_name,  # Stage name
            item_label,  # Item label
            f"{stage_name} {item_label}",  # Operation description
            export_action,  # Export callable
            browser_session,  # Browser session
            settings,  # Settings
            item_time_cap_seconds,  # Time cap
        )  # End of execute_with_recovery
    except FatalAutomationError:  # Close browser and propagate fatal abort
        close_browser_when_not_needed(browser_session)  # Close Chromium immediately
        raise  # Re-raise fatal error
    except (
        ReportAutomationError
    ) as item_failure_error:  # Record item failure and close browser
        close_browser_when_not_needed(browser_session)  # Close Chromium immediately
        error_text = str(item_failure_error)  # Format error message
        application_logger.warning(  # Log item skip warning
            "Skipping failed %s %s: %s",
            stage_name,
            item_label,
            error_text,  # Log stage, item, error
        )  # End of warning log
        progress_tracker.finish_stage_item(  # Persist failed status in SQLite DB
            stage_name,
            "failed",
            item_label=item_label,
            error_message=error_text,  # Pass failure details
        )  # End of finish_stage_item
        if active_circuit_breaker is not None:  # Notify circuit breaker of failure
            active_circuit_breaker.record_item_failure(
                item_label, browser_session
            )  # Update breaker streak
        return False, None  # Indicate item failure

    progress_tracker.finish_stage_item(  # Persist completed status in SQLite DB
        stage_name,
        "completed",
        item_label=item_label,
        attempt_count=attempts_used,  # Pass completion details
    )  # End of finish_stage_item
    if active_circuit_breaker is not None:  # Reset circuit breaker failure streak
        active_circuit_breaker.record_item_success()  # Record success
    browser_session.consecutive_crash_restarts = 0  # Reset crash restart counter
    close_browser_when_not_needed(
        browser_session
    )  # Close Chromium immediately after export finishes
    pause_between_items(settings)  # Brief polite delay before next item
    return True, export_result  # Return success and result


# ------------------------------------------------------------------------------ # Section divider: browser actions
# Browser navigation & ReportViewer export operations # Section title: portal interaction helpers
# ------------------------------------------------------------------------------ # Section divider: browser actions
def wait_for_element_visible(  # Wait until a Playwright Locator becomes visible or raise ReportAutomationError
    target_locator: Locator,
    element_description: str,
    timeout_milliseconds: int,  # Accept locator, label, and timeout
) -> Locator:  # Return first visible Locator
    """Wait for the first matching element to become visible or raise ReportAutomationError."""  # Function docstring
    try:  # Wait for element visibility
        target_locator.first.wait_for(
            state="visible", timeout=timeout_milliseconds
        )  # Await visible state
    except (
        PlaywrightTimeoutError
    ) as visibility_timeout_error:  # Wrap timeout into ReportAutomationError
        raise ReportAutomationError(  # Raise automation error
            f"Element not visible within timeout: {element_description}"  # Error message
        ) from visibility_timeout_error  # Chain timeout error
    return target_locator.first  # Return matched Locator


def wait_for_ajax_postback_idle(  # Wait for ASP.NET UpdatePanel async postback to complete
    browser_page: Page, settings: AutomationSettings  # Accept Page and settings
) -> None:  # Returns None
    """Wait briefly for an ASP.NET AJAX postback to start and finish."""  # Function docstring
    browser_page.wait_for_timeout(
        300
    )  # Allow postback flag 300ms to transition to true
    try:  # Poll PageRequestManager until isInAsyncPostBack() returns false
        browser_page.wait_for_function(  # Wait for JS predicate
            ASYNC_POSTBACK_IDLE_SCRIPT,
            timeout=settings.navigation_timeout_milliseconds,  # Predicate and timeout
        )  # End of wait_for_function
    except PlaywrightTimeoutError as postback_timeout_error:  # Raise if postback hangs
        raise ReportAutomationError(  # Raise automation error
            "ASP.NET AJAX postback timed out."  # Error message
        ) from postback_timeout_error  # Chain timeout error


def navigate_to_dla_home_page(
    browser_page: Page, settings: AutomationSettings
) -> None:  # Open DLA home page and verify Reports tab
    """Navigate to the DLA QPL home page and verify the Reports tab is visible."""  # Function docstring
    try:  # Navigate to home_page_url
        navigation_response = browser_page.goto(  # Issue page navigation
            settings.home_page_url,  # Target URL
            wait_until="commit",  # Return once response headers arrive
            timeout=settings.navigation_timeout_milliseconds,  # Navigation timeout
        )  # End of goto
        if (
            navigation_response is not None and navigation_response.status >= 400
        ):  # Check HTTP error status
            raise ReportAutomationError(  # Raise HTTP failure error
                f"{settings.home_page_url} returned HTTP {navigation_response.status}."  # Status detail
            )  # End of raise
    except PlaywrightError as navigation_error:  # Wrap Playwright navigation errors
        raise ReportAutomationError(  # Raise automation error
            f"Failed to load {settings.home_page_url}: {navigation_error}"  # Error detail
        ) from navigation_error  # Chain error
    wait_for_element_visible(  # Wait for Reports tab link to confirm home page rendered
        browser_page.locator(f"#{REPORTS_TAB_LINK_ELEMENT_ID}"),  # Reports tab selector
        "Reports tab link",  # Description
        settings.element_timeout_milliseconds,  # Timeout
    )  # End of wait_for_element_visible


def open_dla_reports_page(
    browser_page: Page, settings: AutomationSettings
) -> None:  # Click Reports tab and wait for page load
    """Click the Reports tab link and wait until the Reports page finishes loading."""  # Function docstring
    reports_tab_locator = browser_page.locator(
        f"#{REPORTS_TAB_LINK_ELEMENT_ID}"
    )  # Locate Reports tab link
    expected_href_path = (
        reports_tab_locator.get_attribute("href") or ""
    ).lower()  # Read expected destination href
    try:  # Click link and await full navigation
        with browser_page.expect_navigation(  # Expect page navigation
            wait_until="domcontentloaded",  # Wait until DOM is parsed
            timeout=settings.navigation_timeout_milliseconds,  # Navigation timeout
        ):  # Enter navigation context
            reports_tab_locator.click()  # Click Reports tab
    except (
        PlaywrightTimeoutError
    ) as navigation_timeout_error:  # Handle navigation timeout
        raise ReportAutomationError(  # Raise automation error
            "Timed out navigating to Reports page."  # Error message
        ) from navigation_timeout_error  # Chain timeout
    browser_page.wait_for_load_state(  # Wait for subresources to finish loading
        "load",
        timeout=settings.navigation_timeout_milliseconds,  # Load state and timeout
    )  # End of wait_for_load_state
    if (
        expected_href_path and expected_href_path not in browser_page.url.lower()
    ):  # Confirm URL matches Reports page
        raise ReportAutomationError(
            f"Unexpected Reports URL: {browser_page.url}"
        )  # Raise unexpected URL error


def locate_report_selector_dropdown(  # Find the <select> element containing a given report RDLC option
    browser_page: Page,
    report_option_value: str,
    settings: AutomationSettings,  # Accept Page, option value, and settings
) -> Locator:  # Return visible select Locator
    """Locate and wait for the report selection dropdown containing report_option_value."""  # Function docstring
    return wait_for_element_visible(  # Wait for matching <select> element
        browser_page.locator(
            f"select:has(option[value='{report_option_value}'])"
        ),  # CSS :has selector
        "report selection dropdown",  # Description
        settings.element_timeout_milliseconds,  # Timeout
    )  # End of wait_for_element_visible


def select_report_option(  # Select a report RDLC option, wait for postback, and return its visible label
    browser_page: Page,
    report_option_value: str,
    settings: AutomationSettings,  # Accept Page, option value, and settings
) -> str:  # Return trimmed option text
    """Select report_option_value, wait for the postback, and return the selected option's label."""  # Function docstring
    dropdown_locator = locate_report_selector_dropdown(  # Locate report dropdown
        browser_page, report_option_value, settings  # Pass page, option value, settings
    )  # End of locate_report_selector_dropdown
    try:  # Select target RDLC option value
        dropdown_locator.select_option(
            value=report_option_value
        )  # Trigger option selection
    except PlaywrightError as selection_error:  # Wrap selection error
        raise ReportAutomationError(  # Raise automation error
            f"Could not select report '{report_option_value}': {selection_error}"  # Error detail
        ) from selection_error  # Chain error
    wait_for_ajax_postback_idle(
        browser_page, settings
    )  # Wait for ASP.NET postback to update form controls
    dropdown_locator = locate_report_selector_dropdown(  # Re-locate dropdown after postback DOM replacement
        browser_page, report_option_value, settings  # Pass page, option value, settings
    )  # End of locate_report_selector_dropdown
    if (
        dropdown_locator.input_value() != report_option_value
    ):  # Verify selection persisted after postback
        raise ReportAutomationError(  # Raise mismatch error
            f"Report selection mismatch for '{report_option_value}'."  # Error detail
        )  # End of raise
    return (
        dropdown_locator.locator("option:checked").inner_text().strip()
    )  # Return selected option's label


def submit_search_criteria_and_continue(  # Fill search box (QPL or CAGE), click Next Step, and wait for postback
    browser_page: Page,
    criteria_value: str,
    settings: AutomationSettings,  # Accept Page, criteria text, and settings
) -> None:  # Returns None
    """Enter criteria_value into txtCriteria, click Next Step, and wait for the postback."""  # Function docstring
    search_input_locator = wait_for_element_visible(  # Wait for txtCriteria input box
        browser_page.locator(f"#{SEARCH_BOX_ELEMENT_ID}"),  # Input selector
        "search box (txtCriteria)",  # Description
        settings.element_timeout_milliseconds,  # Timeout
    )  # End of wait_for_element_visible
    search_input_locator.fill(criteria_value)  # Enter QPL number or CAGE code
    next_step_locator = (  # Build resilient locator for Next Step button
        browser_page.locator(f"#{NEXT_STEP_BUTTON_ELEMENT_ID}")  # Primary ID selector
        .or_(  # Fallback by ARIA button role
            browser_page.get_by_role(  # Role query
                "button",
                name=re.compile(
                    r"next\s*step", re.IGNORECASE
                ),  # Case-insensitive 'Next Step'
            )  # End of get_by_role
        )  # End of first .or_
        .or_(
            browser_page.locator("input[value*='Next' i]")
        )  # Fallback by input value attribute
    )  # End of next_step_locator
    wait_for_element_visible(  # Wait for Next Step button and click it
        next_step_locator,
        "Next Step button",
        settings.element_timeout_milliseconds,  # Locator, label, timeout
    ).click()  # Click Next Step
    wait_for_ajax_postback_idle(
        browser_page, settings
    )  # Wait for postback to populate results/dropdown


def locate_viewer_export_menu_button(
    browser_page: Page,
) -> Locator:  # Locate ReportViewer Export dropdown button
    """Locate the ReportViewer export dropdown button by element ID or title attribute."""  # Function docstring
    return browser_page.locator(
        f"#{EXPORT_MENU_BUTTON_ELEMENT_ID}"
    ).or_(  # Match by ID or title attribute
        browser_page.locator(
            f"a[title='{EXPORT_MENU_BUTTON_TITLE}']"
        )  # Fallback title selector
    )  # End of locator


def trigger_and_wait_for_report_render(  # Click Show Report and wait until ReportViewer finishes rendering
    browser_page: Page, settings: AutomationSettings  # Accept Page and settings
) -> None:  # Returns None
    """Click Show Report and wait until ReportViewer finishes rendering."""  # Function docstring
    wait_for_element_visible(  # Wait for Show Report button and click it
        browser_page.locator(f"#{SHOW_REPORT_BUTTON_ELEMENT_ID}"),  # Button selector
        "Show Report button",  # Description
        settings.element_timeout_milliseconds,  # Timeout
    ).click()  # Click Show Report
    try:  # Wait for report page load state
        browser_page.wait_for_load_state(  # Wait for 'load' event
            "load", timeout=settings.navigation_timeout_milliseconds  # Timeout
        )  # End of wait_for_load_state
    except (
        PlaywrightTimeoutError
    ) as load_timeout_error:  # Handle report page load timeout
        raise ReportAutomationError(  # Raise automation error
            "Timed out loading report page after Show Report."  # Error message
        ) from load_timeout_error  # Chain timeout
    export_dropdown_locator = (
        wait_for_element_visible(  # Wait for ReportViewer toolbar export button
            locate_viewer_export_menu_button(browser_page),  # Export button locator
            "report viewer export dropdown",  # Description
            settings.report_render_timeout_milliseconds,  # Render timeout
        )
    )  # End of wait_for_element_visible
    try:  # Wait for async loading spinner to become hidden
        browser_page.locator(
            REPORT_VIEWER_ASYNC_WAIT_SELECTOR
        ).first.wait_for(  # Spinner locator
            state="hidden",
            timeout=settings.report_render_timeout_milliseconds,  # Wait until hidden
        )  # End of wait_for
    except (
        PlaywrightTimeoutError
    ) as spinner_timeout_error:  # Handle stuck loading indicator
        raise ReportAutomationError(  # Raise automation error
            "Report viewer loading indicator remained visible."  # Error message
        ) from spinner_timeout_error  # Chain timeout
    if (
        not export_dropdown_locator.is_visible()
    ):  # Confirm export button remained visible after spinner hid
        raise ReportAutomationError(
            "Report viewer export button disappeared."
        )  # Raise error if missing


def locate_export_format_link(  # Locate Excel or PDF option link inside ReportViewer export dropdown
    browser_page: Page, export_format: ExportFormat  # Accept Page and ExportFormat
) -> Locator:  # Return Locator for format menu item
    """Locate the export menu link for export_format by link text or title attribute."""  # Function docstring
    return browser_page.get_by_role(  # Match exact link text or title attribute
        "link", name=export_format.menu_label, exact=True  # Exact role match
    ).or_(
        browser_page.locator(f"a[title='{export_format.menu_label}']")
    )  # Fallback title match


def wait_for_report_viewer_api_ready(  # Wait until ReportViewer client JS exposes exportReport()
    browser_page: Page, settings: AutomationSettings  # Accept Page and settings
) -> None:  # Returns None
    """Wait until the ReportViewer client control exposes exportReport()."""  # Function docstring
    try:  # Poll VIEWER_READY_SCRIPT until true
        browser_page.wait_for_function(  # Wait for client control readiness
            VIEWER_READY_SCRIPT,
            timeout=settings.report_render_timeout_milliseconds,  # JS check and timeout
        )  # End of wait_for_function
    except (
        PlaywrightTimeoutError
    ) as viewer_ready_timeout_error:  # Handle uninitialized viewer JS
        raise ReportAutomationError(  # Raise automation error
            "Report viewer JavaScript did not initialize."  # Error message
        ) from viewer_ready_timeout_error  # Chain timeout


def open_export_format_menu(  # Click Export dropdown up to 3 times until format link appears
    browser_page: Page,
    export_format: ExportFormat,
    settings: AutomationSettings,  # Accept Page, format, and settings
) -> Locator | None:  # Return visible format link Locator or None after 3 failed clicks
    """Click the export dropdown up to 3 times until the format link is visible; return None after 3 failures."""  # Function docstring
    format_link_locator = locate_export_format_link(
        browser_page, export_format
    ).first  # Target format link
    max_menu_tries = min(
        settings.export_menu_attempts, 3
    )  # Bound attempts to at most 3
    for menu_attempt_index in range(1, max_menu_tries + 1):  # Loop 1..max_menu_tries
        wait_for_element_visible(  # Click Export dropdown button
            locate_viewer_export_menu_button(browser_page),  # Export button locator
            "export dropdown button",  # Description
            settings.element_timeout_milliseconds,  # Timeout
        ).click()  # Open dropdown menu
        try:  # Wait briefly for format link to become visible
            format_link_locator.wait_for(  # Wait for menu option
                state="visible",  # Visible state
                timeout=settings.export_menu_attempt_timeout_milliseconds,  # Per-click timeout
            )  # End of wait_for
            return format_link_locator  # Return visible format link
        except PlaywrightTimeoutError:  # Log warning and retry clicking dropdown
            application_logger.warning(  # Emit warning
                "Export menu option '%s' not visible (attempt %d/%d).",  # Warning template
                export_format.menu_label,  # Format label
                menu_attempt_index,  # Current attempt
                max_menu_tries,  # Total attempts
            )  # End of warning log
    return None  # Menu failed to open after 3 attempts


def export_single_report_format(  # Trigger export URL capture and download payload bytes directly to disk
    browser_page: Page,  # Active Page
    browser_context: BrowserContext,  # Active BrowserContext
    single_tab_guard: SingleTabGuard,  # Active SingleTabGuard
    settings: AutomationSettings,  # Runtime settings
    export_format: ExportFormat,  # Target ExportFormat (.xlsx or .pdf)
    destination_file_path: Path,  # Output file path
) -> None:  # Returns None on success, raises on failure
    """Export one format directly to destination_file_path (.xlsx or .pdf)."""  # Function docstring
    single_tab_guard.close_all_extra_tabs()  # Close any stray tabs before exporting
    wait_for_report_viewer_api_ready(
        browser_page, settings
    )  # Confirm ReportViewer JS API is ready
    format_link_locator = open_export_format_menu(
        browser_page, export_format, settings
    )  # Open Export menu
    if format_link_locator is None:  # Handle menu failing to open after 3 clicks
        application_logger.warning(  # Log warning before resetting to home page
            "Export menu did not load after 3 attempts for %s; returning to home page.",  # Warning template
            export_format.menu_label,  # Format label
        )  # End of warning log
        navigate_to_dla_home_page(
            browser_page, settings
        )  # Reset page state to home page
        raise ReportAutomationError(  # Raise retryable error
            f"Export menu failed to load after 3 attempts for {export_format.menu_label}."  # Error detail
        )  # End of raise
    single_tab_guard.close_all_extra_tabs()  # Sweep any stray tabs
    download_response = None  # Initialize response handle for finally cleanup
    try:  # Capture intercepted export URL and download binary response via context.request
        with browser_context.expect_event(  # Listen for intercepted ReportViewer export request
            "request",  # Event name
            predicate=lambda intercepted_request: is_report_viewer_export_url(  # Filter matching format export URL
                intercepted_request.url, export_format  # URL and target format
            ),  # End of predicate
            timeout=settings.export_timeout_milliseconds,  # Export timeout
        ) as captured_request_info:  # Context manager capturing matching Request
            format_link_locator.click()  # Click Excel or PDF export link
        captured_request: Request = (
            captured_request_info.value
        )  # Extract intercepted Request object
        single_tab_guard.close_all_extra_tabs()  # Close any stray tabs
        download_response = browser_context.request.get(  # Fetch export payload using authenticated context cookies
            captured_request.url,
            timeout=settings.export_timeout_milliseconds,  # Export URL and timeout
        )  # End of context.request.get
        if not download_response.ok:  # Verify HTTP 2xx status
            raise ReportAutomationError(  # Raise HTTP error
                f"{export_format.menu_label} export failed with HTTP {download_response.status}."  # Status detail
            )  # End of raise
        response_payload_bytes = (
            download_response.body()
        )  # Read complete binary payload
        declared_content_length = download_response.headers.get(
            "content-length"
        )  # Read Content-Length header if present
        if (  # Verify payload length matches Content-Length when uncompressed
            declared_content_length  # Header exists
            and declared_content_length.isdigit()  # Header is numeric
            and not download_response.headers.get("content-encoding")  # Not compressed
            and int(declared_content_length)
            != len(response_payload_bytes)  # Byte count mismatch
        ):  # Truncated download detected
            raise ReportAutomationError(  # Raise truncation error
                f"{export_format.menu_label} download truncated: "  # Error prefix
                f"expected {declared_content_length}, got {len(response_payload_bytes)}."  # Byte counts
            )  # End of raise
        destination_file_path.write_bytes(
            response_payload_bytes
        )  # Write binary file (.xlsx or .pdf) to disk
    except PlaywrightTimeoutError as export_timeout_error:  # Handle export timeout
        destination_file_path.unlink(missing_ok=True)  # Delete any partial file
        raise ReportAutomationError(  # Raise automation error
            f"Timed out exporting {export_format.menu_label}."  # Error detail
        ) from export_timeout_error  # Chain timeout
    except OSError as storage_os_error:  # Handle disk write failures
        destination_file_path.unlink(missing_ok=True)  # Remove partial file
        if storage_os_error.errno in DISK_FULL_ERRNOS:  # Detect disk full condition
            progress_tracker.set_workflow_state(
                "ABORTED: disk full"
            )  # Update workflow state
            raise DiskSpaceError(  # Raise fatal DiskSpaceError
                f"Disk full while saving {destination_file_path}: {storage_os_error}"  # Error detail
            ) from storage_os_error  # Chain OS error
        raise LocalStorageError(  # Raise retryable LocalStorageError for other OS errors
            f"Failed saving {destination_file_path}: {storage_os_error}"  # Error detail
        ) from storage_os_error  # Chain OS error
    except Exception:  # Clean up partial file on any unexpected exception
        destination_file_path.unlink(missing_ok=True)  # Delete partial file
        raise  # Re-raise exception
    finally:  # Always dispose APIResponse and close extra tabs
        if download_response is not None:  # Dispose Playwright APIResponse memory
            try:  # Quietly dispose response
                download_response.dispose()  # Release buffer
            except PlaywrightError:  # Ignore dispose errors
                pass  # No-op
        single_tab_guard.close_all_extra_tabs()  # Ensure single tab remains


def export_all_report_formats(  # Download and validate all formats (.xlsx and .pdf) for a rendered report
    browser_page: Page,  # Active Page
    browser_context: BrowserContext,  # Active BrowserContext
    single_tab_guard: SingleTabGuard,  # Active SingleTabGuard
    settings: AutomationSettings,  # Runtime settings
    export_base_name: str,  # Destination filename stem
) -> dict[str, Path]:  # Return mapping of format menu_label -> saved Path
    """Export every configured format for export_base_name, skipping formats already in DB or valid on disk."""  # Function docstring
    saved_paths_by_format: dict[str, Path] = {}  # Map format label to validated Path
    for export_format in EXPORT_FORMATS:  # Iterate Excel and PDF formats
        destination_path = build_export_file_path(  # Compute destination file Path
            settings, export_base_name, export_format  # Pass settings, stem, format
        )  # End of build_export_file_path
        existing_problem = find_export_file_problem(  # Check DB first, then local disk
            destination_path, export_format, settings  # Pass path, format, settings
        )  # End of find_export_file_problem
        if existing_problem is None:  # Format already valid in DB or local disk
            saved_paths_by_format[export_format.menu_label] = (
                destination_path  # Record existing valid path
            )
            continue  # Skip downloading this format
        if (
            destination_path.exists()
        ):  # Log warning if overwriting an invalid local file
            application_logger.warning(  # Emit warning
                "Re-downloading invalid %s export (%s): %s",  # Warning format
                export_format.menu_label,  # Format label
                existing_problem,  # Validation problem
                destination_path.name,  # Filename
            )  # End of warning log
        export_single_report_format(  # Download format from server
            browser_page,  # Active page
            browser_context,  # Active context
            single_tab_guard,  # Tab guard
            settings,  # Settings
            export_format,  # Target format
            destination_path,  # Destination path
        )  # End of export_single_report_format
        validate_downloaded_export(
            destination_path, export_format, settings
        )  # Validate file and persist 'valid' in SQLite
        saved_paths_by_format[export_format.menu_label] = (
            destination_path  # Record newly saved path
        )
        application_logger.info(  # Log successful export
            "Exported %s report: %s",
            export_format.menu_label,
            destination_path.name,  # Format and filename
        )  # End of info log
    single_tab_guard.close_all_extra_tabs()  # Sweep any stray tabs
    return saved_paths_by_format  # Return saved paths map


# ------------------------------------------------------------------------------ # Section divider: stage 1, 2, 3 workflows
# Stage 1, 2 and 3 export workflows # Section title: report stage workflows
# ------------------------------------------------------------------------------ # Section divider: stage 1, 2, 3 workflows
def require_open_session(  # Unpack active page, context, and tab guard or raise if browser is closed
    browser_session: ManagedBrowserSession,  # Worker's browser session
) -> tuple[
    Page, BrowserContext, SingleTabGuard
]:  # Return (Page, BrowserContext, SingleTabGuard)
    """Return the session's page, context and tab guard, or raise if the browser is not open."""  # Function docstring
    if (  # Verify all three session handles are populated
        browser_session.primary_page is None  # Page missing
        or browser_session.browser_context is None  # Context missing
        or browser_session.single_tab_guard is None  # Guard missing
    ):  # Session is not open
        raise ReportAutomationError(
            "Browser session is not open."
        )  # Raise automation error
    return (  # Return unpacked active handles
        browser_session.primary_page,  # Active Page
        browser_session.browser_context,  # Active BrowserContext
        browser_session.single_tab_guard,  # Active SingleTabGuard
    )  # End of return tuple


def export_published_qpl_report(  # Stage 1: Check DB/local first; fetch Published QPL from server only if missing
    browser_session: ManagedBrowserSession,
    settings: AutomationSettings,  # Accept session and settings
) -> Path:  # Return Path to validated Published QPL .xlsx file
    """Export the Published QPL report only if not already in DB or valid locally; close browser when done."""  # Function docstring
    default_base_name = (
        build_export_base_name(  # Build default Published QPL base filename
            PUBLISHED_REPORT_LABEL, settings.date_stamp  # Report label and date stamp
        )
    )  # End of build_export_base_name
    default_excel_path = build_export_file_path(  # Compute expected .xlsx path
        settings, default_base_name, EXCEL_EXPORT_FORMAT  # Settings, stem, Excel format
    )  # End of build_export_file_path
    if are_all_formats_saved(
        settings, default_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
    ):  # Check DB first, then local disk
        application_logger.info(  # Log cache hit
            "Skipping Published QPL report; valid files already exist in DB/local."  # Info message
        )  # End of info log
        close_browser_when_not_needed(browser_session)  # Ensure browser is closed
        return default_excel_path  # Return local Excel path without opening browser
    try:  # Launch Chromium, download missing formats, and always close browser in finally
        ensure_browser_started(browser_session, settings)  # Start Chromium on demand
        browser_page, browser_context, single_tab_guard = require_open_session(
            browser_session
        )  # Unpack handles  # Session  # End of require_open_session
        navigate_to_dla_home_page(browser_page, settings)  # Load DLA home page
        open_dla_reports_page(browser_page, settings)  # Open Reports tab
        selected_report_label = select_report_option(  # Select Published QPL report
            browser_page,
            settings.published_report_option_value,
            settings,  # Page, RDLC value, settings
        )  # End of select_report_option
        resolved_base_name = build_export_base_name(  # Build resolved base name from selected dropdown label
            selected_report_label, settings.date_stamp  # Label and date stamp
        )  # End of build_export_base_name
        if not are_all_formats_saved(
            settings, resolved_base_name
        ):  # Render report if not already valid
            trigger_and_wait_for_report_render(
                browser_page, settings
            )  # Click Show Report and wait
        saved_paths = (
            export_all_report_formats(  # Export missing formats (.xlsx and .pdf)
                browser_page,  # Page
                browser_context,  # Context
                single_tab_guard,  # Guard
                settings,  # Settings
                resolved_base_name,  # Base name
            )
        )  # End of export_all_report_formats
        return saved_paths[
            EXCEL_EXPORT_FORMAT.menu_label
        ]  # Return path to validated Excel file
    finally:  # Always close Chromium immediately when Stage 1 finishes
        close_browser_when_not_needed(browser_session)  # Shut down browser


def export_suppliers_report_for_qpl(  # Stage 2: Export 'Suppliers by QPL Number' for one QPL if missing from DB/local
    browser_session: ManagedBrowserSession,  # Worker's browser session
    settings: AutomationSettings,  # Runtime settings
    target_qpl_number: str,  # Target QPL identifier
) -> Path:  # Return Path to validated Supplier QPL .xlsx file
    """Export 'Suppliers by QPL Number' only if not in DB or valid locally; close browser when done."""  # Function docstring
    initial_base_name = (
        build_export_base_name(  # Build expected base filename for this QPL
            SUPPLIER_REPORT_LABEL,
            settings.date_stamp,
            target_qpl_number,  # Report label, date stamp, QPL number
        )
    )  # End of build_export_base_name
    if are_all_formats_saved(
        settings, initial_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
    ):  # Check DB first, then local disk
        close_browser_when_not_needed(browser_session)  # Close browser if open
        return build_export_file_path(
            settings, initial_base_name, EXCEL_EXPORT_FORMAT
        )  # Return existing Excel path
    try:  # Launch Chromium, export missing formats, and always close browser in finally
        ensure_browser_started(browser_session, settings)  # Start Chromium on demand
        browser_page, browser_context, single_tab_guard = require_open_session(
            browser_session
        )  # Unpack handles  # Session  # End of require_open_session
        navigate_to_dla_home_page(browser_page, settings)  # Load DLA home page
        open_dla_reports_page(browser_page, settings)  # Open Reports tab
        selected_report_label = (
            select_report_option(  # Select Suppliers by QPL Number report
                browser_page,
                settings.supplier_report_option_value,
                settings,  # Page, RDLC value, settings
            )
        )  # End of select_report_option
        resolved_base_name = build_export_base_name(  # Build resolved base name
            selected_report_label,
            settings.date_stamp,
            target_qpl_number,  # Label, date stamp, QPL number
        )  # End of build_export_base_name
        resolved_excel_path = build_export_file_path(  # Compute resolved Excel path
            settings, resolved_base_name, EXCEL_EXPORT_FORMAT  # Settings, stem, format
        )  # End of build_export_file_path
        if are_all_formats_saved(
            settings, resolved_base_name
        ):  # Re-check DB/disk under resolved label
            return resolved_excel_path  # Return path without rendering report
        submit_search_criteria_and_continue(
            browser_page, target_qpl_number, settings
        )  # Enter QPL number and click Next Step
        trigger_and_wait_for_report_render(
            browser_page, settings
        )  # Click Show Report and wait
        export_all_report_formats(  # Export both Excel and PDF
            browser_page,  # Page
            browser_context,  # Context
            single_tab_guard,  # Guard
            settings,  # Settings
            resolved_base_name,  # Base name
        )  # End of export_all_report_formats
        return resolved_excel_path  # Return path to validated Excel file
    finally:  # Always close Chromium immediately after finishing this QPL
        close_browser_when_not_needed(browser_session)  # Shut down browser


def find_matching_local_cage_qpl_files(  # Scan local downloads directory for matching CAGE+QPL .xlsx and .pdf files
    settings: AutomationSettings,
    target_cage_code: str,
    qpl_option_label: str,  # Accept settings, CAGE code, and QPL label
) -> bool:  # Return True if both valid .xlsx and .pdf files exist on disk
    """Return True if valid .xlsx and .pdf files for this exact CAGE code and QPL exist locally."""  # Function docstring
    if (
        not settings.output_directory.exists()
    ):  # Return False if downloads directory does not exist
        return False  # Directory missing
    for (
        export_format
    ) in (
        REQUIRED_FORMATS_TO_SKIP_SERVER
    ):  # Verify the formats that make a server call unnecessary exist and are valid
        found_valid_file = False  # Track whether current format was found
        for (
            candidate_path
        ) in settings.output_directory.glob(  # Scan local files with matching extension
            f"*{export_format.file_extension}"  # Glob pattern
        ):  # Iterate candidate files
            if is_cage_report_stem_match(  # Check if filename stem matches exact CAGE code and QPL label
                candidate_path.stem,
                target_cage_code,
                qpl_option_label,  # Stem, CAGE code, QPL label
            ):  # Stem matched
                if (  # Validate file and persist status into SQLite DB
                    find_export_file_problem(
                        candidate_path, export_format, settings
                    )  # Check DB/validate local
                    is None  # None means valid
                ):  # Valid file confirmed
                    found_valid_file = True  # Mark current format satisfied
                    break  # Move to next format
        if not found_valid_file:  # Missing or invalid file for this format
            return False  # Not all formats available locally
    return True  # Both .xlsx and .pdf exist and are valid


def has_local_cage_qpl_exports(  # Check DB first, then exact filenames, then glob scan for (CAGE code, QPL label)
    settings: AutomationSettings,  # Runtime settings
    selected_report_label: str,  # Selected report dropdown label
    target_cage_code: str,  # CAGE code
    qpl_option_label: str,  # QPL option label
) -> bool:  # Return True if valid .xlsx and .pdf exist in DB or on disk
    """Check DB first, then local disk for both Excel and PDF of (CAGE code, QPL label)."""  # Function docstring
    if (
        sqlite_state_store is not None
        and sqlite_state_store.has_cage_qpl_in_db(  # Step 1: Query SQLite DB first
            target_cage_code, qpl_option_label  # Pass CAGE code and QPL label
        )
    ):  # Valid records found in DB
        return True  # Cache hit in SQLite
    primary_base_name = build_export_base_name(  # Step 2a: Check canonical filename under selected_report_label
        selected_report_label,
        settings.date_stamp,
        target_cage_code,
        qpl_option_label,  # Build stem
    )  # End of build_export_base_name
    if are_all_formats_saved(
        settings, primary_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
    ):  # Check DB/disk for primary base name
        return True  # Found on disk and recorded in DB
    fallback_base_name = build_export_base_name(  # Step 2b: Check fallback filename under CAGE_REPORT_LABEL
        CAGE_REPORT_LABEL,
        settings.date_stamp,
        target_cage_code,
        qpl_option_label,  # Build fallback stem
    )  # End of build_export_base_name
    if (
        fallback_base_name != primary_base_name
        and are_all_formats_saved(  # Check fallback stem if distinct
            settings,
            fallback_base_name,
            REQUIRED_FORMATS_TO_SKIP_SERVER,  # Pass settings, fallback stem, required formats
        )
    ):  # Found under fallback name
        return True  # Found on disk and recorded in DB
    return find_matching_local_cage_qpl_files(  # Step 2c: Fallback token-matching scan across local files
        settings,
        target_cage_code,
        qpl_option_label,  # Pass settings, CAGE code, QPL label
    )  # End of find_matching_local_cage_qpl_files


def export_cage_reports_for_single_cage_code(  # Stage 3: Export all CAGE+QPL reports for one CAGE code
    browser_session: ManagedBrowserSession,  # Worker's browser session
    settings: AutomationSettings,  # Runtime settings
    target_cage_code: str,  # Target 5-character CAGE code
) -> int:  # Return number of QPL reports handled for this CAGE code
    """Check DB/local first; launch browser and query server only for missing QPL exports."""  # Function docstring
    cached_qpl_labels = (  # Step 1: Check SQLite DB first for cached QPL dropdown options of this CAGE code
        sqlite_state_store.get_cage_qpl_labels(
            target_cage_code
        )  # Query cage_qpl_options table
        if sqlite_state_store is not None  # Check DB store availability
        else None  # No DB store
    )  # End of cached_qpl_labels lookup
    if (
        cached_qpl_labels is not None
    ):  # When the QPL lookup is already in DB (even an empty one), check if all its exports exist in DB/local
        capped_cached_labels = cached_qpl_labels[  # Apply max_qpl_choices_per_cage_code cap
            : settings.max_qpl_choices_per_cage_code  # Slice up to cap
        ]  # End of slice
        if all(  # Check if every QPL option already has valid .xlsx and .pdf in DB or on disk
            has_local_cage_qpl_exports(  # Check DB first, then local files
                settings,
                CAGE_REPORT_LABEL,
                target_cage_code,
                cached_label,  # Pass settings, label, CAGE, QPL
            )  # End of has_local_cage_qpl_exports
            for cached_label in capped_cached_labels  # Iterate cached QPL labels
        ):  # All exports exist locally/in DB
            application_logger.info(  # Log complete cache hit
                "Skipping CAGE code %s; all %d cached QPL exports already exist in DB/local.",  # Info format
                target_cage_code,  # CAGE code
                len(capped_cached_labels),  # Count of cached QPLs
            )  # End of info log
            close_browser_when_not_needed(browser_session)  # Ensure Chromium is closed
            return len(capped_cached_labels)  # Return count without opening browser

    try:  # Step 3: Launch Chromium only when QPL dropdown is uncached or at least one QPL export is missing
        ensure_browser_started(browser_session, settings)  # Launch Chromium on demand
        browser_page, browser_context, single_tab_guard = require_open_session(
            browser_session
        )  # Unpack handles  # Session  # End of require_open_session

        def open_qpl_dropdown_for_cage_code() -> (
            tuple[str, Locator]
        ):  # Helper navigating to ddlQpl for target_cage_code
            navigate_to_dla_home_page(browser_page, settings)  # Load DLA home page
            open_dla_reports_page(browser_page, settings)  # Click Reports tab
            report_label = select_report_option(  # Select CAGE report option
                browser_page,
                settings.cage_report_option_value,
                settings,  # Page, RDLC value, settings
            )  # End of select_report_option
            submit_search_criteria_and_continue(  # Enter CAGE code and click Next Step
                browser_page, target_cage_code, settings  # Page, CAGE code, settings
            )  # End of submit_search_criteria_and_continue
            dropdown = wait_for_element_visible(  # Wait for ddlQpl dropdown to appear
                browser_page.locator(
                    f"#{QPL_CHOICE_SELECT_ELEMENT_ID}"
                ),  # Dropdown selector
                "QPL dropdown (ddlQpl)",  # Description
                settings.element_timeout_milliseconds,  # Timeout
            )  # End of wait_for_element_visible
            return (
                report_label,
                dropdown,
            )  # Return selected report label and dropdown Locator

        selected_report_label, qpl_dropdown_locator = (
            open_qpl_dropdown_for_cage_code()
        )  # Navigate to QPL dropdown
        raw_option_entries = qpl_dropdown_locator.evaluate(
            OPTION_DETAILS_SCRIPT
        )  # Read all <option> items from ddlQpl
        selectable_option_entries = [  # Filter out placeholder '-- Select --' options and apply cap
            option_entry  # Keep valid option entry
            for option_entry in raw_option_entries  # Iterate raw options
            if str(option_entry["value"]).strip()  # Require non-empty option value
            and not str(option_entry["label"]).startswith(
                "--"
            )  # Exclude '-- Select --' placeholders
        ][
            : settings.max_qpl_choices_per_cage_code
        ]  # Cap at max_qpl_choices_per_cage_code
        if (
            not selectable_option_entries
        ):  # Warn and return 0 if CAGE code has no associated QPLs
            application_logger.warning(  # Emit warning
                "No QPL entries available for CAGE code %s.",
                target_cage_code,  # CAGE code
            )  # End of warning log
            if (
                sqlite_state_store is not None
            ):  # Remember in the DB that this CAGE code has no QPLs
                sqlite_state_store.save_cage_qpl_labels(
                    target_cage_code, []
                )  # Store the empty lookup so Chrome is not used for it again
            return 0  # Zero QPLs handled
        if (
            sqlite_state_store is not None
        ):  # Persist QPL dropdown options for this CAGE code into SQLite DB
            sqlite_state_store.save_cage_qpl_labels(  # Save labels in cage_qpl_options table
                target_cage_code,  # CAGE code
                [  # Extract list of option label strings
                    str(option_entry["label"])  # Option label text
                    for option_entry in selectable_option_entries  # Iterate selectable options
                ],  # End of list comprehension
            )  # End of save_cage_qpl_labels

        handled_qpl_count = 0  # Counter of processed QPL options
        page_is_on_fresh_qpl_dropdown = (
            True  # Track whether browser is currently on ddlQpl selection screen
        )
        for (
            option_entry
        ) in (
            selectable_option_entries
        ):  # Iterate through every QPL option for this CAGE code
            send_run_heartbeat()  # Check abort status
            qpl_option_label = str(option_entry["label"])  # Extract QPL label string
            if has_local_cage_qpl_exports(  # Check DB first, then local disk before requesting this QPL from server
                settings,
                selected_report_label,
                target_cage_code,
                qpl_option_label,  # Pass settings, label, CAGE, QPL
            ):  # Already valid in DB or local disk
                handled_qpl_count += 1  # Count cached QPL
                continue  # Skip server request for this QPL
            ensure_browser_started(
                browser_session, settings
            )  # Ensure browser is running
            browser_page, browser_context, single_tab_guard = require_open_session(
                browser_session
            )  # Unpack handles  # Session  # End of require_open_session
            if (
                not page_is_on_fresh_qpl_dropdown
            ):  # Re-open ddlQpl page after a previous report render
                _, qpl_dropdown_locator = (
                    open_qpl_dropdown_for_cage_code()
                )  # Navigate back to ddlQpl
            page_is_on_fresh_qpl_dropdown = (
                False  # Mark that current loop iteration will consume the dropdown page
            )
            cage_qpl_base_name = build_export_base_name(  # Build deterministic filename stem for (CAGE, QPL)
                selected_report_label,  # Report label
                settings.date_stamp,  # Date stamp
                target_cage_code,  # CAGE code
                qpl_option_label,  # QPL label
            )  # End of build_export_base_name
            qpl_dropdown_locator.select_option(
                value=str(option_entry["value"])
            )  # Select QPL option in ddlQpl
            wait_for_ajax_postback_idle(
                browser_page, settings
            )  # Wait for postback after QPL selection
            trigger_and_wait_for_report_render(
                browser_page, settings
            )  # Click Show Report and wait for render
            export_all_report_formats(  # Export and validate both Excel and PDF
                browser_page,  # Page
                browser_context,  # Context
                single_tab_guard,  # Guard
                settings,  # Settings
                cage_qpl_base_name,  # Filename stem
            )  # End of export_all_report_formats
            handled_qpl_count += 1  # Increment handled QPL count
        return handled_qpl_count  # Return total QPLs processed for this CAGE code
    finally:  # Always close Chromium immediately when CAGE code processing finishes
        close_browser_when_not_needed(browser_session)  # Shut down browser


# ------------------------------------------------------------------------------ # Section divider: worker pool
# Worker pool # Section title: multi-threaded worker pool
# ------------------------------------------------------------------------------ # Section divider: worker pool
def run_stage_with_worker_pool(  # Process a list of stage items across a few isolated worker threads
    stage_name: str,  # Stage name
    item_labels: list[str],  # List of items to process
    process_item: Callable[
        [str, WorkerSlot], bool
    ],  # Per-item callback receiving (item_label, worker_slot)
    settings: AutomationSettings,  # Runtime settings
) -> list[str]:  # Return list of failed item labels
    """Process item_labels with up to N worker threads (each with its own browser); return failed labels."""  # Function docstring
    if not item_labels:  # Return empty list immediately when stage has zero items
        return []  # No failed items
    pending_items: "queue.Queue[tuple[int, str]]" = (
        queue.Queue()
    )  # Thread-safe FIFO work queue
    for item_position, item_label in enumerate(
        item_labels, start=1
    ):  # Enqueue (1-based index, label) tuples
        pending_items.put((item_position, item_label))  # Push item onto queue
    total_items = len(item_labels)  # Total work count
    failed_labels: list[str] = []  # Collect failed item labels
    failed_labels_lock = threading.Lock()  # Lock protecting failed_labels list
    worker_count = max(
        1, min(settings.max_concurrent_workers, total_items)
    )  # Cap workers at min(max_concurrent_workers, total_items)
    application_logger.info(  # Log stage launch summary
        "Stage %r: %d item(s) with %d worker(s).",
        stage_name,
        total_items,
        worker_count,  # Stage, count, workers
    )  # End of info log

    def worker_main(
        worker_index: int,
    ) -> None:  # Entry point executed by each worker thread
        worker_slot: WorkerSlot | None = (
            None  # Lazy-initialized per-thread Playwright + browser slot
        )
        try:  # Pull items until queue is empty or abort_event fires
            sleep_with_heartbeat(
                worker_index * settings.worker_start_stagger_seconds
            )  # Stagger worker startup
            while True:  # Loop over pending queue items
                send_run_heartbeat()  # Check global abort flag
                try:  # Pop next item without blocking
                    item_position, item_label = (
                        pending_items.get_nowait()
                    )  # Fetch next work item
                except queue.Empty:  # Queue exhausted
                    return  # Exit worker cleanly
                if (
                    active_circuit_breaker is not None
                ):  # Wait if circuit breaker is currently cooling down
                    active_circuit_breaker.wait_until_not_cooling_down()  # Pause until cooldown ends
                if (
                    worker_slot is None
                ):  # Create worker's dedicated Playwright driver once on first item
                    worker_slot = WorkerSlot(settings)  # Initialize WorkerSlot
                application_logger.info(  # Log item progress
                    "[%s] Processing %s (%d/%d).",  # Log format
                    stage_name,  # Stage name
                    item_label,  # Item label
                    item_position,  # 1-based position
                    total_items,  # Total items
                )  # End of info log
                try:  # Run the item; an unexpected bug in one item must not throw away the whole run
                    item_succeeded = process_item(
                        item_label, worker_slot
                    )  # Execute item handler
                except (
                    FatalAutomationError
                ):  # Deliberate stop (outage, disk full, circuit breaker, abort)
                    raise  # Let the outer handler stop the run
                except (
                    Exception
                ) as unexpected_item_error:  # Anything else is a problem with this one item
                    application_logger.exception(
                        "Unexpected error while processing %s %s; marking it failed and continuing.",
                        stage_name,
                        item_label,
                    )  # Log with traceback
                    item_succeeded = False  # Count the item as failed
                    try:  # Record the failure and close the browser without hiding the original problem
                        progress_tracker.finish_stage_item(  # Persist the failure in SQLite
                            stage_name,
                            "failed",
                            item_label=item_label,
                            error_message=f"unexpected error: {unexpected_item_error!r}",  # Details
                        )  # End of finish_stage_item
                        close_browser_when_not_needed(
                            worker_slot.browser_session
                        )  # Free the browser's RAM
                    except (
                        Exception
                    ) as cleanup_error:  # noqa: BLE001 # Cleanup must never raise
                        application_logger.warning(
                            "Cleanup after the unexpected error failed: %s",
                            cleanup_error,
                        )  # Log and continue
                    if (
                        active_circuit_breaker is not None
                    ):  # A bug that hits every item must still stop the run eventually
                        active_circuit_breaker.record_item_failure(
                            item_label, worker_slot.browser_session
                        )  # May raise CircuitBreakerError
                if not item_succeeded:  # Record failed items
                    with failed_labels_lock:  # Synchronize append to failed_labels
                        failed_labels.append(item_label)  # Record failed item
                progress_tracker.publish_progress(
                    full_report=False
                )  # Log compact Overall progress update
        except (
            BaseException
        ) as worker_error:  # Broadcast any fatal/unhandled worker exception
            register_fatal_error(worker_error)  # Record error and set abort_event
        finally:  # Always shut down this worker's browser and Playwright driver on exit
            if worker_slot is not None:  # Check if WorkerSlot was created
                worker_slot.shutdown()  # Close browser and stop Playwright

    worker_threads = [  # Instantiate worker Thread objects
        threading.Thread(
            target=worker_main, args=(index,), name=f"worker-{index + 1}"
        )  # Named worker thread
        for index in range(worker_count)  # Create worker_count threads
    ]  # End of worker_threads list
    for worker_thread in worker_threads:  # Start all worker threads
        worker_thread.start()  # Launch thread
    try:  # Join all worker threads in short slices so Ctrl+C / SIGTERM remains responsive
        while any(
            worker_thread.is_alive() for worker_thread in worker_threads
        ):  # Loop while any worker runs
            for worker_thread in worker_threads:  # Poll each worker thread
                worker_thread.join(timeout=0.5)  # Wait up to 0.5s per thread
    except (
        BaseException
    ):  # On KeyboardInterrupt or signal, abort workers and join gracefully
        abort_event.set()  # Signal all workers to stop
        for (
            worker_thread
        ) in worker_threads:  # Wait up to 5s per worker for clean browser teardown
            worker_thread.join(timeout=5.0)  # Bounded join
        raise  # Re-raise interrupt exception
    if (
        first_fatal_error is not None
    ):  # Re-raise originating fatal exception in main thread
        raise first_fatal_error  # Propagate fatal error
    return failed_labels  # Return list of failed items


def export_all_supplier_qpl_reports(  # Stage 2 orchestrator: run worker pool across all QPL numbers
    settings: AutomationSettings,
    qpl_number_list: list[str],  # Accept settings and extracted QPL list
) -> tuple[
    list[str], list[Path]
]:  # Return (failed_qpl_numbers, sorted_supplier_excel_paths)
    """Export supplier reports for all QPL numbers with the worker pool; return (failed QPLs, Excel paths)."""  # Function docstring
    collected_supplier_excel_paths: set[Path] = (
        set()
    )  # Collect validated Stage 2 .xlsx paths across workers
    collected_paths_lock = (
        threading.Lock()
    )  # Lock protecting collected_supplier_excel_paths

    def process_single_qpl_item(
        qpl_number_value: str, worker_slot: WorkerSlot
    ) -> bool:  # Process one QPL item
        qpl_base_name = (
            build_export_base_name(  # Build deterministic base filename for this QPL
                SUPPLIER_REPORT_LABEL,
                settings.date_stamp,
                qpl_number_value,  # Label, date stamp, QPL number
            )
        )  # End of build_export_base_name
        expected_excel_path = build_export_file_path(  # Compute expected .xlsx path
            settings, qpl_base_name, EXCEL_EXPORT_FORMAT  # Settings, stem, Excel format
        )  # End of build_export_file_path
        already_done = (  # Check DB completion status first, then verify both .xlsx and .pdf in DB/disk
            sqlite_state_store is not None  # Check DB store availability
            and sqlite_state_store.is_item_completed_in_db(  # Check item_status table in SQLite
                SUPPLIER_STAGE, qpl_number_value  # Stage and QPL number
            )  # End of is_item_completed_in_db
            and are_all_formats_saved(
                settings, qpl_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
            )  # Verify files still valid in DB/disk
        ) or are_all_formats_saved(
            settings, qpl_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
        )  # Fallback check if files exist locally
        item_succeeded, item_result = (
            process_workflow_item(  # Run gatekeeper (DB/local skip or server fetch)
                SUPPLIER_STAGE,  # Stage name
                qpl_number_value,  # Item label
                already_done,  # Cache hit boolean
                lambda: export_suppliers_report_for_qpl(  # Server fetch callable
                    worker_slot.browser_session,
                    settings,
                    qpl_number_value,  # Session, settings, QPL number
                ),  # End of lambda
                expected_excel_path,  # Return value when skipped
                worker_slot.browser_session,  # Worker's browser session
                settings,  # Settings
            )
        )  # End of process_workflow_item
        if (
            item_succeeded
        ):  # Record validated supplier Excel path for Stage 3 CAGE extraction
            resolved_path = (  # Resolve returned Path or fallback expected_excel_path
                item_result
                if isinstance(item_result, Path)
                else expected_excel_path  # Choose Path
            )  # End of resolved_path
            if resolved_path.exists():  # Confirm file exists on disk
                with collected_paths_lock:  # Synchronize set insertion
                    collected_supplier_excel_paths.add(
                        resolved_path
                    )  # Add supplier Excel path
        return item_succeeded  # Return success flag

    pending_qpl_numbers: list[str] = []  # QPL numbers the DB cannot confirm as finished
    for qpl_number_value in qpl_number_list:  # DB-only pass over every QPL number
        qpl_base_name = (
            build_export_base_name(  # Build deterministic base filename for this QPL
                SUPPLIER_REPORT_LABEL,
                settings.date_stamp,
                qpl_number_value,  # Label, date stamp, QPL number
            )
        )  # End of build_export_base_name
        supplier_data_in_db = (
            sqlite_state_store is not None
            and sqlite_state_store.is_supplier_parsed(qpl_number_value)
        )  # Supplier CAGE data already parsed into the DB
        if (
            not supplier_data_in_db
            and not are_all_formats_recorded_in_db(  # DB cannot confirm the required files
                settings,
                qpl_base_name,
                REQUIRED_FORMATS_TO_SKIP_SERVER,  # Settings, stem, required formats
            )
        ):  # Not known to the DB
            pending_qpl_numbers.append(
                qpl_number_value
            )  # Let a worker check the disk or fetch it
            continue  # Next QPL number
        if sqlite_state_store is not None:  # Record the data source for this QPL
            sqlite_state_store.record_data_source(
                SUPPLIER_STAGE,
                qpl_number_value,
                "db",
                "supplier data or valid Excel already in SQLite",
            )  # Source = DB
        progress_tracker.finish_stage_item(
            SUPPLIER_STAGE, "skipped", item_label=qpl_number_value
        )  # Count it as skipped
        collected_supplier_excel_paths.add(  # Keep its Excel path for CAGE code collection
            build_export_file_path(
                settings, qpl_base_name, EXCEL_EXPORT_FORMAT
            )  # Expected .xlsx path
        )  # End of add
    application_logger.info(  # Report how much work the DB already covers
        "Stage %r: %d of %d item(s) already complete in DB; %d left for the browser.",  # Message format
        SUPPLIER_STAGE,  # Stage name
        len(qpl_number_list) - len(pending_qpl_numbers),  # Items finished in DB
        len(qpl_number_list),  # Total items
        len(pending_qpl_numbers),  # Items left
    )  # End of log
    failed_qpl_numbers = run_stage_with_worker_pool(  # Execute Stage 2 across the configured workers (none start when nothing is pending)
        SUPPLIER_STAGE,
        pending_qpl_numbers,
        process_single_qpl_item,
        settings,  # Stage, pending items, callback, settings
    )  # End of run_stage_with_worker_pool
    return failed_qpl_numbers, sorted(
        collected_supplier_excel_paths
    )  # Return failed QPLs and sorted Excel paths


def export_all_cage_code_reports(  # Stage 3 orchestrator: run worker pool across all CAGE codes
    settings: AutomationSettings,
    cage_code_list: list[str],  # Accept settings and deduplicated CAGE code list
) -> list[str]:  # Return list of failed CAGE codes
    """Export CAGE reports for all CAGE codes with the worker pool; return the CAGE codes that failed."""  # Function docstring

    def process_single_cage_item(
        cage_code_value: str, worker_slot: WorkerSlot
    ) -> bool:  # Process one CAGE code item
        cached_qpl_labels = (  # Step 1: Query SQLite DB for cached QPL dropdown choices of this CAGE code
            sqlite_state_store.get_cage_qpl_labels(
                cage_code_value
            )  # Look up cage_qpl_options in DB
            if sqlite_state_store is not None  # Check DB store availability
            else None  # No DB store
        )  # End of cached_qpl_labels lookup
        already_complete_in_db_or_disk = bool(  # True when the QPL lookup exists in DB and all files are valid
            cached_qpl_labels
            is not None  # QPL lookup exists (an empty list means no QPLs)
            and all(  # Every QPL option has valid .xlsx and .pdf in DB or local disk
                has_local_cage_qpl_exports(  # Check DB first, then local disk
                    settings,
                    CAGE_REPORT_LABEL,
                    cage_code_value,
                    cached_label,  # Pass settings, label, CAGE, QPL
                )  # End of has_local_cage_qpl_exports
                for cached_label in cached_qpl_labels[  # Iterate capped cached labels
                    : settings.max_qpl_choices_per_cage_code  # Slice up to cap
                ]  # End of slice
            )  # End of all()
        )  # End of already_complete_in_db_or_disk
        item_succeeded, _ = (
            process_workflow_item(  # Run gatekeeper (DB/local skip or server fetch)
                CAGE_STAGE,  # Stage name
                cage_code_value,  # CAGE code label
                already_complete_in_db_or_disk,  # Cache hit boolean
                lambda: export_cage_reports_for_single_cage_code(  # Server fetch callable
                    worker_slot.browser_session,
                    settings,
                    cage_code_value,  # Session, settings, CAGE code
                ),  # End of lambda
                0,  # Return value when skipped
                worker_slot.browser_session,  # Worker's browser session
                settings,  # Settings
                item_time_cap_seconds=float(
                    settings.cage_code_max_seconds
                ),  # 30m cap per CAGE code
            )
        )  # End of process_workflow_item
        return item_succeeded  # Return success flag

    token_index = (  # One DB scan of every valid export, reused for all CAGE codes
        sqlite_state_store.load_valid_export_token_index()  # Build filename-token index from exported_files
        if sqlite_state_store is not None  # Only when the DB store exists
        else {}  # No DB, so nothing is confirmed
    )  # End of token_index
    pending_cage_codes: list[str] = []  # CAGE codes the DB cannot confirm as finished
    for cage_position, cage_code_value in enumerate(
        cage_code_list
    ):  # DB-only pass over every CAGE code
        if cage_position % 100 == 0:  # Refresh the lock now and then during a long pass
            send_run_heartbeat()  # Honor aborts
        known_qpl_labels = (  # QPL labels already looked up for this CAGE code
            sqlite_state_store.get_cage_qpl_labels(
                cage_code_value
            )  # Read cage_qpl_options / cage_lookup_status
            if sqlite_state_store is not None  # Only when the DB store exists
            else None  # No DB store
        )  # End of known_qpl_labels
        if (
            known_qpl_labels is not None
            and are_cage_exports_complete_in_index(  # Lookup done and every export recorded
                token_index,  # Valid exports recorded in the DB
                cage_code_value,  # CAGE code
                known_qpl_labels[
                    : settings.max_qpl_choices_per_cage_code
                ],  # Capped QPL labels
            )
        ):  # Nothing left to fetch
            if (
                sqlite_state_store is not None
            ):  # Record the data source for this CAGE code
                sqlite_state_store.record_data_source(
                    CAGE_STAGE,
                    cage_code_value,
                    "db",
                    "QPL options and exports already in SQLite",
                )  # Source = DB
            progress_tracker.finish_stage_item(
                CAGE_STAGE, "skipped", item_label=cage_code_value
            )  # Count it as skipped
            continue  # Next CAGE code
        pending_cage_codes.append(
            cage_code_value
        )  # Let a worker check the disk or fetch it
    application_logger.info(  # Report how much work the DB already covers
        "Stage %r: %d of %d item(s) already complete in DB; %d left for the browser.",  # Message format
        CAGE_STAGE,  # Stage name
        len(cage_code_list) - len(pending_cage_codes),  # Items finished in DB
        len(cage_code_list),  # Total items
        len(pending_cage_codes),  # Items left
    )  # End of log
    return run_stage_with_worker_pool(  # Execute Stage 3 across the configured workers (none start when nothing is pending)
        CAGE_STAGE,
        pending_cage_codes,
        process_single_cage_item,
        settings,  # Stage, pending items, callback, settings
    )  # End of run_stage_with_worker_pool


# ------------------------------------------------------------------------------ # Section divider: orchestration & CLI
# Signal handling, workflow orchestration, and CLI entry point # Section title: orchestration and entry point
# ------------------------------------------------------------------------------ # Section divider: orchestration & CLI
def register_termination_signal_handlers() -> (
    None
):  # Register clean termination handlers for SIGTERM/SIGBREAK/SIGHUP
    """Convert Ctrl+C/SIGTERM/SIGBREAK into KeyboardInterrupt for clean cleanup and ignore SIGHUP."""  # Function docstring

    received_signal_count = [0]  # Mutable counter shared with the handler

    def handle_termination_signal(  # Signal handler setting abort_event and raising KeyboardInterrupt
        received_signal_number: int,
        _current_frame: object,  # Signal number and stack frame
    ) -> None:  # Raises KeyboardInterrupt
        received_signal_count[
            0
        ] += 1  # Count signals so cleanup is not interrupted by key repeats
        application_logger.warning(  # Log signal receipt
            "Received signal %s (#%d); stopping cleanly.",
            received_signal_number,
            received_signal_count[0],  # Signal number and count
        )  # End of warning log
        abort_event.set()  # Signal all worker threads to stop
        if (
            received_signal_count[0] == 2
        ):  # A second signal is ignored so the DB lock row can be removed; the third forces the exit path again
            return  # Ignore the repeat while cleanup runs
        raise KeyboardInterrupt  # First signal starts the clean shutdown through the finally blocks

    for termination_signal_name in (
        "SIGINT",
        "SIGTERM",
        "SIGBREAK",
    ):  # Install handler on Ctrl+C, SIGTERM and Windows SIGBREAK
        resolved_signal_number = getattr(
            signal, termination_signal_name, None
        )  # Look up signal constant
        if resolved_signal_number is not None:  # Check platform support
            try:  # Register handler
                signal.signal(
                    resolved_signal_number, handle_termination_signal
                )  # Bind signal handler
            except (
                ValueError,
                OSError,
            ):  # Ignore if called outside main thread or unsupported
                pass  # No-op
    hangup_signal_number = getattr(
        signal, "SIGHUP", None
    )  # Look up POSIX SIGHUP constant
    if (
        hangup_signal_number is not None
    ):  # Ignore SIGHUP so background SSH disconnects do not kill long runs
        try:  # Set SIG_IGN
            signal.signal(hangup_signal_number, signal.SIG_IGN)  # Ignore hangup signal
        except (ValueError, OSError):  # Ignore on unsupported environments
            pass  # No-op


def execute_automation_with_guards(
    settings: AutomationSettings,
) -> int:  # Manage the DB run lock, the single SQLite DB, and the workflow
    """Open SQLite, take the DB run lock, run preflight checks and the workflow, and always release everything."""  # Function docstring
    global sqlite_state_store  # Declare module global
    ensure_output_directory(
        settings.output_directory
    )  # Create downloads directory if absent
    state_database_store = SqliteStateStore(  # Open qpl_exporter.sqlite
        settings.output_directory
        / SQLITE_DATABASE_FILE_NAME  # Single SQLite database file path
    )  # End of SqliteStateStore
    sqlite_state_store = state_database_store  # Publish active DB store globally
    lock_acquired = False  # Track whether this process owns the run lock
    try:  # Take the lock, run, and always clean up
        state_database_store.acquire_db_run_lock(
            RUN_LOCK_NAME
        )  # Write 'locked' to SQLite before anything else runs (raises when a live run holds it)
        lock_acquired = True  # This process owns the lock now
        state_database_store.start_run()  # Insert workflow_runs record
        verify_output_directory_writable(
            settings
        )  # Verify RWX access on output directory
        verify_available_disk_space(settings)  # Verify minimum free disk space
        register_local_exports_in_db(
            settings
        )  # Record every valid local .xlsx/.pdf in SQLite so decisions never need the browser
        indexed_count = index_all_xlsx_files_to_sqlite(
            settings
        )  # Index any existing local .xlsx files into DB
        if indexed_count:  # Log indexed file count if non-zero
            application_logger.info(  # Emit info log
                "Indexed %d local .xlsx file(s) into SQLite.",
                indexed_count,  # Count of indexed files
            )  # End of info log
        extract_designations_and_nsns(
            settings
        )  # Parse every local CAGE report into designation/NSN records (no browser)
        return run_export_workflow(settings)  # Execute Stages 1, 2, and 3
    finally:  # Always remove the DB lock row, then close the single SQLite DB file
        try:  # Remove the lock row first, even after Ctrl+C
            if lock_acquired:  # Only touch the lock when we own it
                for _removal_attempt in range(
                    2
                ):  # A second interrupt during removal gets one retry
                    try:  # Delete the run_lock row
                        state_database_store.release_db_run_lock(
                            RUN_LOCK_NAME
                        )  # Write 'unlocked' (row removed)
                        break  # Removed
                    except KeyboardInterrupt:  # Interrupted while removing the row
                        application_logger.warning(
                            "Interrupted while removing the DB lock row; retrying."
                        )  # Log and retry
        finally:  # Always close the database afterwards
            try:  # Close SQLite connection cleanly
                state_database_store.close_connection(
                    compact=lock_acquired
                )  # VACUUM only when we owned the lock (never while another run uses the DB)
            finally:  # Clear global reference
                sqlite_state_store = None  # Reset global pointer


def run_export_workflow(
    settings: AutomationSettings,
) -> int:  # Orchestrate Stages 1, 2, and 3 end-to-end
    """Run Published QPL, Supplier QPL, and CAGE report exports; return the number of failed items."""  # Function docstring
    global active_circuit_breaker  # Declare global circuit breaker
    progress_tracker.set_workflow_state("RUNNING")  # Set workflow status to RUNNING
    active_circuit_breaker = FailureCircuitBreaker(
        settings
    )  # Initialize circuit breaker
    workflow_finished_normally = False  # Track clean completion for final status banner
    total_failed_items = 0  # Accumulate total failed items across stages
    try:  # Run all three stages sequentially, with the configured workers inside Stages 2 and 3
        # Stage 1: Published QPL report (DB/local check first, server request only if absent) # Stage 1 comment
        progress_tracker.set_stage_total(
            PUBLISHED_STAGE, 1
        )  # Stage 1 has 1 master report
        published_base_name = (
            build_export_base_name(  # Build Published QPL filename stem
                PUBLISHED_REPORT_LABEL, settings.date_stamp  # Label and date stamp
            )
        )  # End of build_export_base_name
        extracted_qpl_numbers: (
            list[str] | None
        ) = (  # Step 1: QPL numbers already stored in SQLite
            (
                sqlite_state_store.get_all_qpl_numbers()
                if sqlite_state_store is not None
                else []
            )
            or None  # None when the DB has none
        )  # End of extracted_qpl_numbers
        published_excel_path = (
            build_export_file_path(  # Expected local Published QPL Excel path
                settings,
                published_base_name,
                EXCEL_EXPORT_FORMAT,  # Settings, stem, Excel format
            )
        )  # End of build_export_file_path
        published_export_result: object = (
            published_excel_path  # Replaced by the server export result when a download happens
        )
        if (
            extracted_qpl_numbers is not None
        ):  # QPL list is already in the DB, so no file and no server are needed
            if sqlite_state_store is not None:  # Record the data source
                sqlite_state_store.record_data_source(
                    PUBLISHED_STAGE,
                    PUBLISHED_REPORT_LABEL,
                    "db",
                    f"{len(extracted_qpl_numbers)} QPL number(s) already in SQLite",
                )  # Source = DB
            progress_tracker.finish_stage_item(  # Mark Stage 1 skipped in DB and progress
                PUBLISHED_STAGE,
                "skipped",
                item_label=PUBLISHED_REPORT_LABEL,  # Stage, status, label
            )  # End of finish_stage_item
        elif (
            find_export_file_problem(
                published_excel_path, EXCEL_EXPORT_FORMAT, settings
            )
            is None
        ):  # Step 2: Valid local Published QPL Excel exists
            if sqlite_state_store is not None:  # Record the data source
                sqlite_state_store.record_data_source(
                    PUBLISHED_STAGE,
                    PUBLISHED_REPORT_LABEL,
                    "local_file",
                    "valid local Excel; QPL numbers will be parsed into SQLite",
                )  # Source = local file
            progress_tracker.finish_stage_item(  # Mark Stage 1 skipped in DB and progress
                PUBLISHED_STAGE,
                "skipped",
                item_label=PUBLISHED_REPORT_LABEL,  # Stage, status, label
            )  # End of finish_stage_item
        else:  # Step 3: Fetch Published QPL from the server using a temporary WorkerSlot (no DB data and no valid local file)
            if sqlite_state_store is not None:  # Record the data source
                sqlite_state_store.record_data_source(
                    PUBLISHED_STAGE,
                    PUBLISHED_REPORT_LABEL,
                    "server",
                    "not in SQLite and no valid local Excel",
                )  # Source = server
            progress_tracker.begin_stage_item(
                PUBLISHED_STAGE, PUBLISHED_REPORT_LABEL
            )  # Mark Stage 1 ongoing
            stage_one_slot = WorkerSlot(
                settings
            )  # Create temporary Playwright + browser slot
            try:  # Run Stage 1 with retry/recovery wrapper and always shut down slot
                stage_one_session = stage_one_slot.browser_session  # Reference session
                try:  # Execute export_published_qpl_report with recovery
                    (
                        published_export_result,
                        published_attempts_used,
                    ) = (  # Unpack path and attempts
                        execute_with_recovery(  # Run with retries
                            PUBLISHED_STAGE,  # Stage name
                            PUBLISHED_REPORT_LABEL,  # Item label
                            "Published QPL report",  # Description
                            lambda: export_published_qpl_report(  # Export callable
                                stage_one_session, settings  # Session and settings
                            ),  # End of lambda
                            stage_one_session,  # Session
                            settings,  # Settings
                        )  # End of execute_with_recovery
                    )  # End of tuple unpack
                except (
                    ReportAutomationError
                ) as published_failure_error:  # Record Stage 1 failure and abort
                    progress_tracker.finish_stage_item(  # Update DB & progress
                        PUBLISHED_STAGE,  # Stage
                        "failed",  # Failed status
                        item_label=PUBLISHED_REPORT_LABEL,  # Item label
                        error_message=str(published_failure_error),  # Error message
                    )  # End of finish_stage_item
                    raise  # Re-raise Stage 1 failure
                progress_tracker.finish_stage_item(  # Record Stage 1 completion in DB & progress
                    PUBLISHED_STAGE,  # Stage
                    "completed",  # Completed status
                    item_label=PUBLISHED_REPORT_LABEL,  # Item label
                    attempt_count=published_attempts_used,  # Attempt count
                )  # End of finish_stage_item
            finally:  # Shut down Stage 1 browser and Playwright driver immediately
                stage_one_slot.shutdown()  # Release browser resources

        if (
            extracted_qpl_numbers is None
        ):  # The list is not in the DB yet, so parse the local file and store it
            if not isinstance(published_export_result, Path):  # Verify Path result
                raise ReportAutomationError(  # Raise error on unexpected return type
                    "Published QPL export did not return a file path."  # Error detail
                )  # End of raise
            index_all_xlsx_files_to_sqlite(
                settings
            )  # Index Published QPL .xlsx rows into SQLite
            extracted_qpl_numbers = extract_distinct_column_values(  # Parse QPL numbers (from DB rows when indexed)
                published_export_result,
                settings.qpl_header_pattern,
                "QPL number",
                settings,  # Path, regex, label, settings
            )  # End of extract_distinct_column_values
            verify_reported_record_count(  # Cross-check workbook record count footer
                published_export_result,
                settings,
                len(extracted_qpl_numbers),  # Path, settings, parsed count
            )  # End of verify_reported_record_count
            if (
                sqlite_state_store is not None
            ):  # Store every QPL number as its own DB record
                sqlite_state_store.save_qpl_numbers(
                    extracted_qpl_numbers, published_export_result
                )  # Save to qpl_numbers
        progress_tracker.publish_progress(full_report=True)  # Print full progress table
        progress_tracker.set_stage_total(
            SUPPLIER_STAGE, len(extracted_qpl_numbers)
        )  # Set Stage 2 total count
        application_logger.info(  # Log extracted QPL count
            "Using %d distinct QPL numbers.", len(extracted_qpl_numbers)  # Count
        )  # End of info log

        # Stage 2: Suppliers by QPL Number reports (parallel, configured workers) # Stage 2 comment
        failed_qpl_list, _supplier_excel_file_paths = (
            export_all_supplier_qpl_reports(  # Run Stage 2 worker pool
                settings, extracted_qpl_numbers  # Settings and QPL list
            )
        )  # End of export_all_supplier_qpl_reports
        index_all_xlsx_files_to_sqlite(
            settings
        )  # Index newly downloaded Stage 2 .xlsx files into SQLite DB
        progress_tracker.publish_progress(full_report=True)  # Print full progress table

        collected_cage_codes = collect_cage_codes_for_qpls(  # DB first per QPL, else parse the local supplier file and save to DB
            extracted_qpl_numbers, settings  # QPL numbers and settings
        )  # End of collect_cage_codes_for_qpls
        if not collected_cage_codes:  # Abort if zero valid CAGE codes were discovered
            raise ReportAutomationError(
                "No CAGE codes found in supplier exports."
            )  # Raise automation error
        application_logger.info(  # Log distinct CAGE count
            "Collected %d distinct CAGE codes.", len(collected_cage_codes)  # Count
        )  # End of info log

        # Stage 3: CAGE code reports (parallel, configured workers) # Stage 3 comment
        progress_tracker.set_stage_total(
            CAGE_STAGE, len(collected_cage_codes)
        )  # Set Stage 3 total count
        failed_cage_list = export_all_cage_code_reports(
            settings, collected_cage_codes
        )  # Run Stage 3 worker pool
        index_all_xlsx_files_to_sqlite(
            settings
        )  # Index newly downloaded Stage 3 .xlsx files into SQLite DB
        extract_designations_and_nsns(
            settings
        )  # Parse the newly downloaded CAGE reports into designation/NSN records
        total_failed_items = len(failed_qpl_list) + len(
            failed_cage_list
        )  # Sum failures across Stage 2 and Stage 3
        workflow_finished_normally = True  # Mark clean completion
        return total_failed_items  # Return total failed item count
    except FatalAutomationError:  # Propagate fatal errors directly
        raise  # Re-raise fatal error
    except ReportAutomationError:  # Log stack trace on automation error
        application_logger.exception(
            "Workflow failed due to automation error."
        )  # Log exception
        raise  # Re-raise automation error
    except (
        PlaywrightError
    ) as unexpected_playwright_error:  # Wrap unhandled Playwright error
        application_logger.exception(
            "Workflow failed due to browser error."
        )  # Log exception with traceback
        raise ReportAutomationError(  # Raise standardized error
            f"Unexpected browser error: {unexpected_playwright_error}"  # Error detail
        ) from unexpected_playwright_error  # Chain Playwright error
    finally:  # Always publish final progress report and update workflow_runs in SQLite DB
        if not progress_tracker.workflow_state.startswith(
            "ABORTED"
        ):  # Preserve ABORTED banner if already set
            progress_tracker.set_workflow_state(  # Set FINISHED or STOPPED state
                "FINISHED"
                if workflow_finished_normally
                else "STOPPED"  # Final state string
            )  # End of set_workflow_state
        progress_tracker.publish_progress(
            full_report=True
        )  # Print final progress table
        if sqlite_state_store is not None:  # Record final run outcome in SQLite DB
            sqlite_state_store.finish_run(  # Update workflow_runs row
                progress_tracker.workflow_state,  # Final state
                total_failed_items
                or progress_tracker.total_failed_count(),  # Failed item count
            )  # End of finish_run
        active_circuit_breaker = None  # Clear global circuit breaker reference


def run_cli_entry_point() -> (
    int
):  # Top-level runner mapping exceptions and outcomes to exit codes
    """Configure logging and signals, execute the automation, and map outcomes to exit codes."""  # Function docstring
    runtime_settings = build_automation_settings()  # Build immutable AutomationSettings
    configure_console_logging(runtime_settings)  # Initialize stdout logging
    register_termination_signal_handlers()  # Install SIGTERM/SIGBREAK/SIGHUP handlers
    try:  # Execute automation inside lock and SQLite DB guards
        failed_item_total = execute_automation_with_guards(
            runtime_settings
        )  # Run full workflow
    except (
        FatalAutomationError
    ) as fatal_stop_error:  # Map fatal errors to their designated exit code
        application_logger.error(
            "Run stopped: %s", fatal_stop_error
        )  # Log fatal stop reason
        return fatal_stop_error.exit_code  # Return exit code (3 or 5)
    except ReportAutomationError:  # Map automation errors to EXIT_AUTOMATION_ERROR
        return EXIT_AUTOMATION_ERROR  # Return 1
    except KeyboardInterrupt:  # Map user interrupt to EXIT_INTERRUPTED
        application_logger.warning("Workflow interrupted.")  # Log interruption
        return EXIT_INTERRUPTED  # Return 130
    except Exception:  # Catch-all for unexpected bugs
        application_logger.exception("Unexpected error.")  # Log full traceback
        return EXIT_AUTOMATION_ERROR  # Return 1
    if failed_item_total:  # Return EXIT_PARTIAL when some items failed
        application_logger.warning(  # Log partial completion summary
            "Completed with %d failed item(s).", failed_item_total  # Failed item count
        )  # End of warning log
        return EXIT_PARTIAL  # Return 2
    application_logger.info("Workflow completed successfully.")  # Log clean success
    return EXIT_SUCCESS  # Return 0


if __name__ == "__main__":  # Standard Python CLI entry guard
    sys.exit(run_cli_entry_point())  # Exit process with mapped status code

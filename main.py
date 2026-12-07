"""Export the DLA Published QPL report, export 'Suppliers by QPL Number' for each QPL,
then export the CAGE code report for every supplier.

Execution and caching rules:
1. Check the SQLite DB first for valid files, parsed QPL lists, CAGE code lists,
   QPL dropdown options, and item completion status.
2. If absent from the DB, check local .xlsx/.pdf files, validate/parse them, and
   save the results into the single SQLite DB (qpl_exporter.sqlite).
3. Only when a required report is neither valid in the DB nor present locally,
   launch Chromium, send the request to the DLA server, save and validate the
   files, record them in SQLite, and close the browser immediately.
4. Keep only .pdf, .xlsx, and the single SQLite DB file (no .txt, .json, or STOP files).
5. Every row of every .xlsx is stored in SQLite, and all later parsing (QPL numbers, CAGE codes,
   record counts) reads those DB rows instead of reopening workbooks. Items already finished
   in the DB are filtered out before any worker, Playwright driver, or Chromium is started.
6. Data lookup order is always: SQLite DB, then local files (parsed and saved to the DB), then the server.
   Every QPL number, CAGE code, QPL-to-CAGE link, and data-source decision has a record in SQLite.
7. Everything is logged to the console at DEBUG level.
8. The run lock lives only in SQLite (table run_lock): written before the run starts, refreshed by a heartbeat,
   and removed when the run ends, including on Ctrl+C or SIGTERM. A row left by a dead run is replaced.
9. Government Designations and their NSNs are parsed from every Manufacturer_Designation_by_CAGE_Code_*.xlsx
   (rows come from SQLite) and stored without duplicates; this local work never starts Chrome.
10. A failed item never stops the run: it is recorded as failed in SQLite and the next item starts.
    Only a full disk, an unwritable folder, a very long outage, or a second running instance stops the run.
11. After the CAGE code reports, every distinct NSN parsed from the Manufacturer_Designation_by_CAGE_Code_*.xlsx files
    is stored in the SQLite table nsn_numbers, and the 'Government Designation by NSN' report is exported
    (Excel and PDF) for each NSN in that list, one at a time, until the whole list is done.
12. After the NSN reports, every unique Government Designation from the same files is stored in the SQLite table
    government_designations, and the 'Manufacturers by Govt Designation' report is exported (Excel and PDF) once
    for each designation, one at a time, with no designation skipped or processed twice.
13. Progress is logged as a single line (state, overall percent, per-stage counts, ongoing, failed, elapsed, estimate)
    after every item, at every stage boundary, and every few seconds from start to finish.
"""

from collections.abc import (
    Callable,
    Iterable,
)  # Import typing abstractions for callables and iterables
from concurrent.futures import (
    ThreadPoolExecutor,
)  # Import the thread pool used for bounded file input/output
from concurrent.futures import (
    TimeoutError as FutureTimeoutError,
)  # Import the timeout exception raised by futures
from dataclasses import (
    dataclass,
    field,
)  # Import the dataclass decorator and the field helper
from datetime import datetime  # Import datetime for timestamps
import functools  # Import functools to preserve decorated function metadata
import hashlib  # Import hashlib for the short hash appended to truncated file names
import http.client  # Import the HTTP client module for its exception base class
import json  # Import json to store every spreadsheet row as JSON text inside SQLite
import logging  # Import the logging framework
import os  # Import operating system utilities for process ids and file permissions
from pathlib import Path  # Import Path for cross-platform file system paths
import queue  # Import the thread-safe queue used to hand work to the worker threads
import random  # Import random for jittered retry backoff and pauses between items
import re  # Import regular expressions for parsing and file name sanitizing
import shutil  # Import shutil for disk space checks
import signal  # Import signal for graceful termination handling
import socket  # Import socket for TCP and DNS connectivity probes
import sqlite3  # Import sqlite3 for the single-file relational state database
import ssl  # Import ssl for the TLS context used in connectivity probes
import sys  # Import sys for stdout logging, platform detection, and exit codes
import threading  # Import threading primitives for multi-worker synchronization
import time  # Import time for monotonic timers and sleep intervals
from typing import Any, NamedTuple  # Import the Any and NamedTuple type helpers
from urllib.parse import parse_qs, urlparse  # Import URL and query string parsers
import urllib.error  # Import URL error classes for HTTP probes
import urllib.request  # Import URL request utilities for connectivity checks
from zipfile import (
    BadZipFile,
    is_zipfile,
)  # Import ZIP validation tools for .xlsx integrity checks

from openpyxl import load_workbook  # Import the openpyxl workbook loader
from openpyxl.utils.exceptions import (
    InvalidFileException,
)  # Import the openpyxl invalid file exception
from openpyxl.workbook.workbook import (
    Workbook,
)  # Import the Workbook type for annotations
from playwright.sync_api import Browser  # Import the Playwright Browser type
from playwright.sync_api import (
    BrowserContext,
)  # Import the Playwright BrowserContext type
from playwright.sync_api import (
    Error as PlaywrightError,
)  # Import the base Playwright runtime error
from playwright.sync_api import Locator  # Import the Playwright DOM Locator type
from playwright.sync_api import Page  # Import the Playwright Page type
from playwright.sync_api import Playwright  # Import the Playwright root driver type
from playwright.sync_api import (
    Request,
)  # Import the Playwright intercepted Request type
from playwright.sync_api import (
    Route,
)  # Import the Playwright network Route handler type
from playwright.sync_api import (
    TimeoutError as PlaywrightTimeoutError,
)  # Import the Playwright timeout exception
from playwright.sync_api import (
    sync_playwright,
)  # Import the synchronous Playwright entry point

# ------------------------------------------------------------------------------
# Process exit codes
# ------------------------------------------------------------------------------
EXIT_SUCCESS = 0  # Exit code meaning every stage completed with zero failures
EXIT_AUTOMATION_ERROR = (
    1  # Exit code meaning an unrecoverable automation or browser error
)
EXIT_PARTIAL = 2  # Exit code meaning the workflow finished but some items failed
EXIT_ABORTED_RESUMABLE = (
    3  # Exit code meaning an outage or disk problem stopped the run and it can resume
)
EXIT_PREFLIGHT_FAILED = (
    5  # Exit code meaning the startup preflight or the lock check failed
)
EXIT_INTERRUPTED = (
    130  # Exit code meaning a manual or signal interruption (SIGINT or SIGTERM)
)

# ------------------------------------------------------------------------------
# DLA QPL portal element identifiers, report labels, and client scripts
# ------------------------------------------------------------------------------
REPORTS_TAB_LINK_ELEMENT_ID = (
    "Top1_TABreportsLink"  # HTML id of the Reports navigation tab on the DLA home page
)
SHOW_REPORT_BUTTON_ELEMENT_ID = (
    "cmdShowReport"  # HTML id of the Show Report submit button
)
EXPORT_MENU_BUTTON_ELEMENT_ID = (
    "reportViewer_ctl05_ctl04_ctl00_ButtonLink"  # HTML id of the export dropdown button
)
EXPORT_MENU_BUTTON_TITLE = "Export drop down menu"  # Title attribute used as a fallback for the export dropdown button
REPORT_VIEWER_ASYNC_WAIT_SELECTOR = "[id^='reportViewer_AsyncWait']"  # CSS selector for the ReportViewer loading spinner
SEARCH_BOX_ELEMENT_ID = (
    "txtCriteria"  # HTML id of the QPL or CAGE search criteria text box
)
NEXT_STEP_BUTTON_ELEMENT_ID = "btnNext"  # HTML id of the Next Step button
QPL_CHOICE_SELECT_ELEMENT_ID = (
    "ddlQpl"  # HTML id of the QPL selection dropdown on CAGE reports
)

PUBLISHED_REPORT_LABEL = "Published QPL"  # Human-readable label for the Stage 1 report
SUPPLIER_REPORT_LABEL = (
    "Suppliers by QPL Number"  # Human-readable label for the Stage 2 report
)
CAGE_REPORT_LABEL = "Manufacturer Designation by CAGE Code"  # Human-readable label for the Stage 3 report
NSN_REPORT_LABEL = "Government Designation by NSN"  # Human-readable label for the Stage 4 report (also its file name prefix)
DESIGNATION_REPORT_LABEL = "Manufacturers by Govt Designation"  # Human-readable label for the Stage 5 report (also its file name prefix)

PUBLISHED_STAGE = "Published QPL"  # Progress and database stage name for Stage 1
SUPPLIER_STAGE = (
    "Suppliers by QPL Number"  # Progress and database stage name for Stage 2
)
CAGE_STAGE = "CAGE code reports"  # Progress and database stage name for Stage 3
NSN_STAGE = "NSN reports"  # Progress and database stage name for Stage 4
DESIGNATION_STAGE = (
    "Govt designation reports"  # Progress and database stage name for Stage 5
)
PROGRESS_STAGE_NAMES = (
    PUBLISHED_STAGE,
    SUPPLIER_STAGE,
    CAGE_STAGE,
    NSN_STAGE,
    DESIGNATION_STAGE,
)  # Ordered tuple of all workflow stage names

RUN_LOCK_NAME = "qpl_exporter_run"  # Name of the single run lock row stored in the SQLite run_lock table
RUN_LOCK_HEARTBEAT_SECONDS = (
    20.0  # How often the running process refreshes its lock row
)
RUN_LOCK_STALE_SECONDS = 120.0  # A lock row with an older heartbeat belongs to a dead run and may be replaced
SQLITE_DATABASE_FILE_NAME = (
    "qpl_exporter.sqlite"  # File name of the single SQLite database
)
# ==============================================================================
# USER SETTINGS: edit these two lines, save, then run: python main.py
RUN_CHROME_HEADLESS = True  # False = a normal Chrome window started minimized; True = headless, no window at all
MAX_CONCURRENT_WORKERS = 10  # How many Chrome browsers run at once (1 to 10); each uses a lot of RAM, so 1 or 2 is safest
# ==============================================================================
MAX_FILE_BASE_NAME_LENGTH = (
    150  # Maximum character length of a generated export file name stem
)
FILE_LOAD_TIMEOUT_SECONDS = (
    30.0  # Per-attempt timeout when reading or validating local files
)
FILE_LOAD_MAX_ATTEMPTS = 3  # Maximum attempts when reading or validating local files

DISK_FULL_ERRNOS = (
    {  # Set of operating system error numbers that mean the disk or quota is exhausted
        error_number  # Include each resolved error number
        for error_number in (
            getattr(os, "ENOSPC", None),
            getattr(os, "EDQUOT", None),
        )  # Look both numbers up safely
        if error_number is not None  # Skip numbers the platform does not define
    }
)  # End of the DISK_FULL_ERRNOS set
INTERNET_PROBE_TARGETS = (
    ("1.1.1.1", 443),
    ("8.8.8.8", 443),
    ("9.9.9.9", 443),
)  # Public TLS endpoints for raw internet checks
PROBE_USER_AGENT = "Mozilla/5.0 (compatible; QPLExporterConnectivityProbe/1.0)"  # User-Agent sent on reachability probes
CONNECTIVITY_DESCRIPTIONS = {  # Human-readable descriptions for each connectivity problem
    "internet_down": "the local internet connection is down",  # Description when public TCP probes fail
    "dns_down": "DNS lookups are failing",  # Description when host name resolution fails
    "site_down": "the internet works but the DLA website is not responding",  # Description when the DLA server is unreachable
}  # End of the CONNECTIVITY_DESCRIPTIONS mapping

ASYNC_POSTBACK_IDLE_SCRIPT = """() => { // JavaScript returning true when the ASP.NET PageRequestManager is idle
    try { // Guard against pages without ASP.NET AJAX loaded
        return !Sys.WebForms.PageRequestManager.getInstance().get_isInAsyncPostBack(); // True if no async postback is active
    } catch (error) { // Catch the ReferenceError when Sys is undefined
        return true; // Treat the page as idle when the ASP.NET AJAX object is absent
    } // End of try/catch block
}"""  # End of ASYNC_POSTBACK_IDLE_SCRIPT

OPTION_DETAILS_SCRIPT = (  # JavaScript extracting index, value, and trimmed label from every <select> option
    "(element) => Array.from(element.options).map((option, option_index) => "  # Map over the options collection
    "({index: option_index, value: option.value, label: option.text.trim()}))"  # Build one plain object per option
)  # End of OPTION_DETAILS_SCRIPT

MAX_DIAGNOSTIC_ITEMS = (
    25  # Maximum number of rows or options written to the log by a diagnostic dump
)

LIST_ALL_SELECT_OPTIONS_SCRIPT = (  # JavaScript listing every option of every <select> on the page
    "(selects) => selects.flatMap((select, selectIndex) => "  # Visit every dropdown with its position
    "Array.from(select.options).map((option) => "  # Visit every option of that dropdown
    "({selectIndex: selectIndex, value: option.value, label: option.text.trim()})))"  # Build one plain object per option
)  # End of LIST_ALL_SELECT_OPTIONS_SCRIPT

PAGE_DIAGNOSTICS_SCRIPT = """() => { // JavaScript describing the visible state of the page for failure diagnostics
    const isVisible = (element) => !!(element.offsetWidth || element.offsetHeight || element.getClientRects().length); // Visibility test
    const describeInput = (element) => ({id: element.id, name: element.name || '', type: element.type || element.tagName.toLowerCase(), visible: isVisible(element), value: (element.value || '').slice(0, 60)}); // Summary of one input
    return { // Collect everything in one object
        text: (document.body ? document.body.innerText : '').replace(/\\s+/g, ' ').slice(0, 2000), // First 2000 characters of visible text
        inputs: Array.from(document.querySelectorAll('input, textarea')).map(describeInput), // Every input and text area
        selects: Array.from(document.querySelectorAll('select')).map((element) => ({id: element.id, visible: isVisible(element), optionCount: element.options.length, firstOptions: Array.from(element.options).slice(0, 12).map((option) => option.text.trim())})), // Every dropdown with its first options
        links: Array.from(document.querySelectorAll('a')).filter(isVisible).slice(0, 25).map((element) => (element.innerText || element.title || '').trim().slice(0, 40)) // First visible links
    }; // End of the result object
}"""  # End of PAGE_DIAGNOSTICS_SCRIPT

EXPORT_REQUEST_URL_PATTERN = re.compile(
    r"Reserved\.ReportViewerWebControl\.axd", re.IGNORECASE
)  # Matches ReportViewer handler URLs
EXPORT_OPERATION_MARKER = (
    "optype=export"  # Substring identifying an export operation in a URL
)

VIEWER_READY_SCRIPT = """() => { // JavaScript verifying the ReportViewer client control is initialized
    try { // Guard against a missing $find helper
        const viewer = window.$find && window.$find('reportViewer'); // Look up the ReportViewer client component
        return !!viewer && typeof viewer.exportReport === 'function'; // Confirm the exportReport method exists
    } catch (error) { // Catch any JavaScript evaluation error
        return false; // The viewer is not ready yet
    } // End of try/catch block
}"""  # End of VIEWER_READY_SCRIPT

PREVENT_POPUP_SCRIPT = """(() => { // Init script redirecting ReportViewer window.open calls into a hidden iframe
    const original_open = window.open; // Preserve the original window.open reference
    window.open = function (url, target, features) { // Override window.open in the page context
        if (url && /Reserved\\.ReportViewerWebControl\\.axd/i.test(url)) { // Intercept ReportViewer export URLs
            const iframe_element = document.createElement('iframe'); // Create a hidden iframe to trigger request interception
            iframe_element.style.display = 'none'; // Keep the iframe invisible
            iframe_element.src = url; // Point the iframe at the export URL
            (document.body || document.documentElement).appendChild(iframe_element); // Attach the iframe to the page
            setTimeout(() => iframe_element.remove(), 2000); // Remove the iframe after 2 seconds
            return null; // Prevent a new browser tab from opening
        } // End of the ReportViewer URL branch
        return original_open ? original_open.apply(this, arguments) : null; // Delegate other popups to the original function
    }; // End of the overridden window.open
})();"""  # End of PREVENT_POPUP_SCRIPT

application_logger = logging.getLogger(
    "qpl_report_exporter"
)  # Module-level logger used by every function


# ------------------------------------------------------------------------------
# Exceptions, shared concurrency state, and helpers
# ------------------------------------------------------------------------------
class ReportAutomationError(
    Exception
):  # Base exception for report download, navigation, or validation failures
    """Raised when a report automation or file validation step fails."""  # Class docstring


class FatalAutomationError(
    ReportAutomationError
):  # Exception meaning the whole run must stop now
    """Raised when the run must stop immediately instead of continuing."""  # Class docstring

    exit_code = EXIT_ABORTED_RESUMABLE  # Default process exit code for fatal but resumable stops


class OutageAbortError(
    FatalAutomationError
):  # Exception raised when a network outage lasts too long
    """Raised when a network or site outage exceeds max_outage_wait_seconds."""  # Class docstring


class DiskSpaceError(
    FatalAutomationError
):  # Exception raised when the disk is full or the folder is unusable
    """Raised when the output folder is unavailable or low on disk space."""  # Class docstring


class PreflightError(
    FatalAutomationError
):  # Exception raised when startup lock or folder checks fail
    """Raised when startup preflight checks fail."""  # Class docstring

    exit_code = (
        EXIT_PREFLIGHT_FAILED  # Exit code specific to startup preflight failures
    )


class WorkerAbortedError(
    FatalAutomationError
):  # Exception raised inside workers once the abort event is set
    """Raised inside a worker when another worker or a signal already aborted the run."""  # Class docstring


class LocalStorageError(
    ReportAutomationError
):  # Exception raised when a local file write fails (not disk full)
    """Raised when writing or moving an output file fails."""  # Class docstring


FILE_ERRORS = (  # Exception types caught while reading and validating local files
    ReportAutomationError,  # Custom automation or validation failure
    OSError,  # File system input/output or permission failure
    BadZipFile,  # Corrupt .xlsx ZIP archive
    InvalidFileException,  # Unsupported or corrupt file reported by openpyxl
    KeyError,  # Missing archive member or worksheet key
    ValueError,  # Corrupt XML or numeric value inside a workbook
    TypeError,  # Unexpected cell or structure type in a workbook
    AttributeError,  # Missing attribute on a malformed workbook object
    SyntaxError,  # Malformed XML syntax inside a workbook
)  # End of the FILE_ERRORS tuple

abort_event = threading.Event()  # Global thread-safe event telling all workers to stop
first_fatal_error: BaseException | None = (
    None  # Stores the first fatal error raised in any thread
)
fatal_error_lock = threading.Lock()  # Lock protecting first_fatal_error
network_recovery_lock = (
    threading.Lock()
)  # Lock serializing network outage polling across workers


def synchronized(
    lock_attribute_name: str,
) -> Callable:  # Decorator factory running a method while holding an instance lock
    """Decorator: run the method while holding the lock stored on self.<lock_attribute_name>."""  # Function docstring

    def decorator(
        wrapped_method: Callable,
    ) -> Callable:  # Inner decorator wrapping the target method
        @functools.wraps(wrapped_method)  # Preserve the original function metadata
        def wrapper(
            self, *positional_arguments, **keyword_arguments
        ):  # Synchronized wrapper function
            with getattr(self, lock_attribute_name):  # Acquire the lock stored on self
                try:  # Run the method and recover once when SQLite turns read-only or fails on disk input/output
                    return wrapped_method(
                        self, *positional_arguments, **keyword_arguments
                    )  # Run the wrapped method inside the lock
                except (
                    sqlite3.OperationalError
                ) as database_error:  # SQLite reported an operational problem
                    reopen_connection_method = getattr(
                        self, "reopen_connection", None
                    )  # Only the DB store can reopen its connection
                    error_text = str(
                        database_error
                    ).lower()  # Lower-case message for matching
                    if reopen_connection_method is None or not any(
                        marker in error_text for marker in ("readonly", "disk i/o")
                    ):  # Not a recoverable condition
                        raise  # Propagate the original error
                    application_logger.error(
                        "SQLite error %r; reopening the database connection and retrying once.",
                        str(database_error),
                    )  # Log the recovery
                    reopen_connection_method()  # Open a fresh connection (the file may have been moved or its handle invalidated)
                    return wrapped_method(
                        self, *positional_arguments, **keyword_arguments
                    )  # Retry the call once

        return wrapper  # Return the synchronized wrapper

    return decorator  # Return the decorator


def register_fatal_error(
    fatal_error: BaseException,
) -> None:  # Record the first fatal exception and broadcast the abort
    """Remember the first real error and tell every worker to stop."""  # Function docstring
    global first_fatal_error  # Declare the module global being assigned
    with fatal_error_lock:  # Synchronize access to first_fatal_error
        if first_fatal_error is None and not isinstance(
            fatal_error, WorkerAbortedError
        ):  # Keep only the originating error
            first_fatal_error = fatal_error  # Store the originating fatal exception
    application_logger.debug(
        "Fatal error registered, abort event set: %r", fatal_error
    )  # Log the registration
    abort_event.set()  # Tell all worker threads to stop promptly


def format_duration_hms(
    total_seconds: float,
) -> str:  # Convert seconds into a zero-padded HH:MM:SS string
    """Format a non-negative duration in seconds as HH:MM:SS."""  # Function docstring
    whole_hours, remainder_seconds = divmod(
        int(max(total_seconds, 0)), 3600
    )  # Split into hours and remaining seconds
    whole_minutes, remaining_seconds = divmod(
        remainder_seconds, 60
    )  # Split the remainder into minutes and seconds
    return f"{whole_hours:02d}:{whole_minutes:02d}:{remaining_seconds:02d}"  # Format as HH:MM:SS


# ------------------------------------------------------------------------------
# File name helpers
# ------------------------------------------------------------------------------
def ensure_output_directory(
    output_directory: Path,
) -> Path:  # Make sure the download folder exists
    """Create output_directory and its parents if they do not exist."""  # Function docstring
    output_directory.mkdir(
        parents=True, exist_ok=True
    )  # Create the directory tree idempotently
    application_logger.debug(
        "Output directory ready: %s", output_directory
    )  # Log the folder
    return output_directory  # Return the directory Path


def sanitize_filename_segment(
    raw_text: str,
) -> str:  # Sanitize arbitrary text for safe file naming
    """Replace runs of non-alphanumeric characters with a single underscore."""  # Function docstring
    return re.sub(r"[^A-Za-z0-9]+", "_", raw_text).strip(
        "_"
    )  # Replace non-alphanumerics and trim underscores


def build_export_base_name(
    report_label: str, date_stamp: str, *detail_segments: str
) -> str:  # Build a bounded file name stem
    """Build a safe export base file name without extension."""  # Function docstring
    file_name_parts = [
        sanitize_filename_segment(report_label)
    ]  # Start with the sanitized report label
    for (
        detail_segment
    ) in (
        detail_segments
    ):  # Visit each extra identifier (QPL number, CAGE code, and so on)
        cleaned_segment = sanitize_filename_segment(
            detail_segment
        )  # Sanitize the identifier
        if cleaned_segment:  # Skip empty identifiers
            file_name_parts.append(cleaned_segment)  # Keep the non-empty identifier
    if date_stamp:  # Check whether a date stamp is configured
        file_name_parts.append(date_stamp)  # Append the date stamp
    base_name = "_".join(
        part for part in file_name_parts if part
    )  # Join all non-empty parts with underscores
    if (
        len(base_name) > MAX_FILE_BASE_NAME_LENGTH
    ):  # Enforce the maximum stem length to avoid path limits
        hash_suffix = hashlib.sha1(base_name.encode("utf-8")).hexdigest()[
            :8
        ]  # Compute an 8-character hash for uniqueness
        truncated_stem = base_name[: MAX_FILE_BASE_NAME_LENGTH - 9].rstrip(
            "_"
        )  # Truncate and trim trailing underscores
        base_name = f"{truncated_stem}_{hash_suffix}"  # Append the deterministic hash
    return base_name  # Return the final safe base name


def contains_token_run(
    candidate_tokens: list[str], wanted_tokens: list[str]
) -> bool:  # Check for a contiguous token run
    """Return True if wanted_tokens appears as a contiguous run inside candidate_tokens."""  # Function docstring
    if not wanted_tokens or len(wanted_tokens) > len(
        candidate_tokens
    ):  # Reject empty or too-long targets
        return False  # The run cannot be contained
    window_length = len(wanted_tokens)  # Length of the sliding comparison window
    return any(  # Return True if any slice equals the wanted tokens
        candidate_tokens[start_index : start_index + window_length]
        == wanted_tokens  # Compare one contiguous slice
        for start_index in range(
            len(candidate_tokens) - window_length + 1
        )  # Slide the window over all start positions
    )  # End of the any() check


def is_cage_report_stem_match(
    file_stem: str, target_cage_code: str, qpl_option_label: str
) -> bool:  # Match a file to one CAGE and QPL
    """Return True if file_stem looks like a CAGE report file for this exact CAGE code and QPL."""  # Function docstring
    upper_case_stem = (
        file_stem.upper()
    )  # Normalize the stem for case-insensitive token matching
    for other_report_label in (
        SUPPLIER_REPORT_LABEL,
        PUBLISHED_REPORT_LABEL,
        NSN_REPORT_LABEL,
        DESIGNATION_REPORT_LABEL,
    ):  # Exclude Stage 1, 2, 4, and 5 file names
        if upper_case_stem.startswith(
            sanitize_filename_segment(other_report_label).upper()
        ):  # Stem starts like another report
            return False  # It is not a CAGE report file
    stem_tokens = [
        token for token in upper_case_stem.split("_") if token
    ]  # Split the stem into non-empty tokens
    cage_token = sanitize_filename_segment(
        target_cage_code
    ).upper()  # Normalize the target CAGE code token
    qpl_tokens = [  # Tokenize the sanitized QPL option label
        token
        for token in sanitize_filename_segment(qpl_option_label).upper().split("_")
        if token  # Keep non-empty tokens
    ]  # End of the qpl_tokens list
    if (
        qpl_tokens and qpl_tokens[0] == "QPL"
    ):  # Strip a leading 'QPL' prefix from the dropdown label
        qpl_tokens = qpl_tokens[1:]  # Keep only the identifier tokens
    if (
        not cage_token or not qpl_tokens or cage_token not in stem_tokens
    ):  # Require both the CAGE token and QPL tokens
        return False  # Required tokens are missing
    return contains_token_run(
        stem_tokens, qpl_tokens
    )  # Confirm the QPL tokens appear contiguously in the stem


# ------------------------------------------------------------------------------
# Export formats
# ------------------------------------------------------------------------------
@dataclass(frozen=True)  # Immutable dataclass describing one export format
class ExportFormat:  # Represents a ReportViewer export format (.xlsx or .pdf)
    """Describe an export format's menu text, URL parameter value, file extension, and magic header."""  # Class docstring

    menu_label: str  # Visible text in the ReportViewer Export menu
    url_format_value: str  # Query parameter value passed as Format=<value>
    file_extension: str  # File extension including the leading dot
    file_signature: bytes  # Expected leading magic bytes of a valid file


EXPORT_FORMATS = (  # Every format downloaded for every report
    ExportFormat(
        "Excel", "EXCELOPENXML", ".xlsx", b"PK"
    ),  # Excel OOXML format (ZIP header 'PK')
    ExportFormat("PDF", "PDF", ".pdf", b"%PDF"),  # Adobe PDF format (header '%PDF')
)  # End of the EXPORT_FORMATS tuple
EXCEL_EXPORT_FORMAT = EXPORT_FORMATS[0]  # Convenience reference to the Excel format
PDF_EXPORT_FORMAT = EXPORT_FORMATS[1]  # Convenience reference to the PDF format
REQUIRED_FORMATS_TO_SKIP_SERVER = (
    EXCEL_EXPORT_FORMAT,
)  # A valid Excel file already holds the data (add the PDF format to also require PDFs)


# ------------------------------------------------------------------------------
# Single SQLite database store and cache (thread-safe: one shared connection plus a re-entrant lock)
# ------------------------------------------------------------------------------
DATABASE_SCHEMA_STATEMENTS = (  # Every table and index statement of the single SQLite database
    """CREATE TABLE IF NOT EXISTS workflow_runs (
        run_id INTEGER PRIMARY KEY AUTOINCREMENT,
        started_at TEXT NOT NULL,
        ended_at TEXT NOT NULL DEFAULT '',
        final_state TEXT NOT NULL DEFAULT 'RUNNING',
        failed_items_count INTEGER NOT NULL DEFAULT 0
    )""",  # Audit table with one row per workflow run
    """CREATE TABLE IF NOT EXISTS item_status (
        stage_name TEXT NOT NULL,
        item_label TEXT NOT NULL,
        item_status TEXT NOT NULL,
        attempt_count INTEGER NOT NULL DEFAULT 0,
        error_message TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL,
        PRIMARY KEY (stage_name, item_label)
    )""",  # Completion state per stage and item
    """CREATE TABLE IF NOT EXISTS exported_files (
        file_path TEXT PRIMARY KEY,
        format_label TEXT NOT NULL,
        file_status TEXT NOT NULL,
        file_size_bytes INTEGER NOT NULL DEFAULT 0,
        error_message TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL
    )""",  # Validation status and byte size per exported file
    """CREATE TABLE IF NOT EXISTS attempt_history (
        attempt_id INTEGER PRIMARY KEY AUTOINCREMENT,
        run_id INTEGER,
        stage_name TEXT NOT NULL,
        item_label TEXT NOT NULL,
        attempt_number INTEGER NOT NULL,
        outcome TEXT NOT NULL,
        duration_seconds REAL NOT NULL DEFAULT 0.0,
        error_message TEXT NOT NULL DEFAULT '',
        recorded_at TEXT NOT NULL
    )""",  # Every individual execution attempt
    """CREATE TABLE IF NOT EXISTS cage_qpl_options (
        cage_code TEXT NOT NULL,
        qpl_label TEXT NOT NULL,
        updated_at TEXT NOT NULL,
        PRIMARY KEY (cage_code, qpl_label)
    )""",  # QPL dropdown choices per CAGE code
    """CREATE TABLE IF NOT EXISTS extracted_qpl_records (
        source_file_path TEXT NOT NULL,
        qpl_number TEXT NOT NULL,
        file_size_bytes INTEGER NOT NULL DEFAULT 0,
        file_mtime REAL NOT NULL DEFAULT 0.0,
        updated_at TEXT NOT NULL,
        PRIMARY KEY (source_file_path, qpl_number)
    )""",  # Parsed QPL numbers per Published QPL workbook
    """CREATE TABLE IF NOT EXISTS extracted_cage_records (
        source_file_path TEXT NOT NULL,
        cage_code TEXT NOT NULL,
        file_size_bytes INTEGER NOT NULL DEFAULT 0,
        file_mtime REAL NOT NULL DEFAULT 0.0,
        updated_at TEXT NOT NULL,
        PRIMARY KEY (source_file_path, cage_code)
    )""",  # Parsed CAGE codes per supplier workbook
    """CREATE TABLE IF NOT EXISTS xlsx_file_contents (
        file_path TEXT PRIMARY KEY,
        sheet_names_delimited TEXT NOT NULL DEFAULT '',
        extracted_text_summary TEXT NOT NULL DEFAULT '',
        file_size_bytes INTEGER NOT NULL DEFAULT 0,
        file_mtime REAL NOT NULL DEFAULT 0.0,
        updated_at TEXT NOT NULL
    )""",  # Sheet names and text summary of local workbooks
    """CREATE TABLE IF NOT EXISTS xlsx_row_index (
        file_path TEXT PRIMARY KEY,
        sheet_count INTEGER NOT NULL DEFAULT 0,
        row_count INTEGER NOT NULL DEFAULT 0,
        file_size_bytes INTEGER NOT NULL DEFAULT 0,
        file_mtime REAL NOT NULL DEFAULT 0.0,
        updated_at TEXT NOT NULL
    )""",  # Marks workbooks whose rows are fully stored in the database
    """CREATE TABLE IF NOT EXISTS xlsx_rows (
        file_path TEXT NOT NULL,
        sheet_index INTEGER NOT NULL,
        sheet_name TEXT NOT NULL,
        row_number INTEGER NOT NULL,
        row_json TEXT NOT NULL,
        PRIMARY KEY (file_path, sheet_index, row_number)
    )""",  # Every row of every indexed workbook as JSON cell text
    """CREATE TABLE IF NOT EXISTS cage_lookup_status (
        cage_code TEXT PRIMARY KEY,
        option_count INTEGER NOT NULL DEFAULT 0,
        updated_at TEXT NOT NULL
    )""",  # CAGE codes whose QPL dropdown was already read
    """CREATE TABLE IF NOT EXISTS qpl_numbers (
        qpl_number TEXT PRIMARY KEY,
        source_file_path TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL
    )""",  # Every QPL number of the Published QPL report
    """CREATE TABLE IF NOT EXISTS cage_codes (
        cage_code TEXT PRIMARY KEY,
        updated_at TEXT NOT NULL
    )""",  # Every valid CAGE code found in supplier reports
    """CREATE TABLE IF NOT EXISTS qpl_cage_links (
        qpl_number TEXT NOT NULL,
        cage_code TEXT NOT NULL,
        source_file_path TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL,
        PRIMARY KEY (qpl_number, cage_code)
    )""",  # Relation between each QPL number and its supplier CAGE codes
    """CREATE TABLE IF NOT EXISTS qpl_supplier_status (
        qpl_number TEXT PRIMARY KEY,
        source_file_path TEXT NOT NULL DEFAULT '',
        cage_count INTEGER NOT NULL DEFAULT 0,
        updated_at TEXT NOT NULL
    )""",  # Which supplier reports were parsed, even with zero CAGE codes
    """CREATE TABLE IF NOT EXISTS data_source_log (
        log_id INTEGER PRIMARY KEY AUTOINCREMENT,
        run_id INTEGER,
        stage_name TEXT NOT NULL,
        item_label TEXT NOT NULL,
        data_source TEXT NOT NULL,
        detail TEXT NOT NULL DEFAULT '',
        recorded_at TEXT NOT NULL
    )""",  # Whether each item came from the database, a local file, or the server
    """CREATE TABLE IF NOT EXISTS run_lock (
        lock_name TEXT PRIMARY KEY,
        process_id INTEGER NOT NULL,
        host_name TEXT NOT NULL,
        locked_at TEXT NOT NULL,
        heartbeat_epoch REAL NOT NULL DEFAULT 0
    )""",  # The only run lock (a row exists only while a run holds it)
    """CREATE TABLE IF NOT EXISTS designation_nsn_records (
        designation_key TEXT NOT NULL,
        nsn_key TEXT NOT NULL,
        government_designation TEXT NOT NULL,
        nsn TEXT NOT NULL DEFAULT '',
        first_seen_file TEXT NOT NULL,
        updated_at TEXT NOT NULL,
        PRIMARY KEY (designation_key, nsn_key)
    )""",  # One row per distinct Government Designation and NSN pair
    """CREATE TABLE IF NOT EXISTS designation_nsn_sources (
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
    )""",  # Every file and row each pair came from, with the untouched cell text
    """CREATE TABLE IF NOT EXISTS designation_file_status (
        source_file_path TEXT PRIMARY KEY,
        file_size_bytes INTEGER NOT NULL,
        file_mtime REAL NOT NULL,
        status TEXT NOT NULL,
        record_count INTEGER NOT NULL DEFAULT 0,
        detail TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL
    )""",  # Which CAGE report files were already parsed
    """CREATE TABLE IF NOT EXISTS nsn_numbers (
        nsn_key TEXT PRIMARY KEY,
        nsn TEXT NOT NULL,
        first_seen_file TEXT NOT NULL,
        updated_at TEXT NOT NULL
    )""",  # The list of distinct 13-digit NSNs that Stage 4 exports one by one
    """CREATE TABLE IF NOT EXISTS government_designations (
        designation_key TEXT PRIMARY KEY,
        designation TEXT NOT NULL,
        file_token TEXT NOT NULL,
        first_seen_file TEXT NOT NULL,
        updated_at TEXT NOT NULL
    )""",  # The list of unique Government Designations that Stage 5 exports one by one
    "CREATE INDEX IF NOT EXISTS idx_designation_sources_file ON designation_nsn_sources (source_file_path)",  # Fast re-parse cleanup
    "CREATE INDEX IF NOT EXISTS idx_qpl_cage_links_cage ON qpl_cage_links (cage_code)",  # Fast CAGE code lookups
    "CREATE INDEX IF NOT EXISTS idx_item_status_state ON item_status (stage_name, item_status)",  # Fast stage queries
)  # End of DATABASE_SCHEMA_STATEMENTS


class SqliteStateStore:  # Thread-safe repository holding all workflow state, caches, and parsed file contents
    """Single-DB store for runs, item statuses, exported files, attempts, caches, and XLSX contents."""  # Class docstring

    def __init__(
        self, database_path: Path
    ) -> None:  # Open the connection and prepare the schema
        self.database_path = database_path  # Store the path to qpl_exporter.sqlite
        self.state_lock = (
            threading.RLock()
        )  # Re-entrant lock serializing all SQLite operations across threads
        self.database_connection = (
            self._open_connection()
        )  # Open the shared SQLite connection
        self.current_run_id: int | None = (
            None  # Primary key of the active workflow_runs row
        )
        self._closed = False  # Flag preventing queries after the connection is closed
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

    def _open_connection(
        self,
    ) -> sqlite3.Connection:  # Open one configured SQLite connection
        """Open a connection usable from several threads (access is serialized by state_lock)."""  # Method docstring
        connection = sqlite3.connect(
            str(self.database_path), timeout=30.0, check_same_thread=False
        )  # Open the database file
        connection.row_factory = (
            sqlite3.Row
        )  # Return rows that support column-name indexing
        application_logger.debug(
            "SQLite connection opened on %s.", self.database_path
        )  # Log the opening
        return connection  # Return the configured connection

    def reopen_connection(
        self,
    ) -> None:  # Replace the connection after a read-only or input/output failure
        """Close the broken connection, open a new one on the same path, and recreate any missing tables."""  # Method docstring
        try:  # Close the old handle quietly
            self.database_connection.close()  # Release the old connection
        except sqlite3.Error as close_error:  # Ignore errors from the broken handle
            application_logger.debug(
                "Ignored error closing the broken SQLite connection: %s", close_error
            )  # Log the ignored error
        self.database_connection = (
            self._open_connection()
        )  # Open a new shared connection
        self._initialize_schema()  # Recreate tables if the file was replaced by an empty database
        application_logger.warning(
            "SQLite connection reopened on %s.", self.database_path
        )  # Report the recovery

    def _initialize_schema(
        self,
    ) -> None:  # Create the tables and indexes of the single database
        """Create tables and indexes inside the single SQLite database."""  # Method docstring
        with self.state_lock, self.database_connection:  # Hold the lock and open a transaction
            connection = self.database_connection  # Local alias for the connection
            connection.execute(
                "PRAGMA journal_mode=DELETE;"
            )  # Use a rollback journal so no -wal/-shm files remain
            connection.execute(
                "PRAGMA synchronous=NORMAL;"
            )  # Balance durability and throughput
            connection.execute(
                "PRAGMA busy_timeout=30000;"
            )  # Wait up to 30 seconds on transient lock contention
            existing_lock_columns = [
                column_row[1]
                for column_row in connection.execute(
                    "PRAGMA table_info(run_lock)"
                ).fetchall()
            ]  # Columns of an existing run_lock table (empty when it does not exist)
            if (
                existing_lock_columns and "heartbeat_epoch" not in existing_lock_columns
            ):  # Table from an older script version
                connection.execute(
                    "DROP TABLE run_lock"
                )  # Recreate it with the heartbeat column
                application_logger.debug(
                    "Dropped an outdated run_lock table."
                )  # Log the migration
            for (
                schema_statement
            ) in DATABASE_SCHEMA_STATEMENTS:  # Run every table and index statement
                connection.execute(
                    schema_statement
                )  # Create the table or index when missing
        application_logger.debug(
            "SQLite schema ready (%d statements).", len(DATABASE_SCHEMA_STATEMENTS)
        )  # Log the schema

    @staticmethod  # Static helper returning the current timestamp
    def get_current_timestamp_text() -> (
        str
    ):  # Format the local time to second precision
        """Return the current local time as an ISO-8601 string."""  # Method docstring
        return datetime.now().isoformat(timespec="seconds")  # Return the timestamp text

    @synchronized("state_lock")  # Synchronize the run insertion
    def start_run(self) -> int:  # Record the start of a new workflow execution
        """Insert a new workflow_runs record and return its run_id."""  # Method docstring
        with self.database_connection:  # Commit the transaction automatically
            cursor = self.database_connection.execute(  # Insert the RUNNING row
                "INSERT INTO workflow_runs (started_at, final_state) VALUES (?, 'RUNNING')",  # SQL insert statement
                (self.get_current_timestamp_text(),),  # Bind the current timestamp
            )  # End of execute
        self.current_run_id = int(
            cursor.lastrowid or 0
        )  # Capture the auto-incremented run id
        application_logger.debug(
            "DB write workflow_runs: run %d started.", self.current_run_id
        )  # Log the write
        return self.current_run_id  # Return the new run id

    @synchronized("state_lock")  # Synchronize the run completion update
    def finish_run(
        self, final_state: str, failed_items_count: int
    ) -> None:  # Finalize the active workflow_runs row
        """Update the active workflow_runs record with the completion state and failure count."""  # Method docstring
        if (
            self._closed or self.current_run_id is None
        ):  # Nothing to do without an open DB and a started run
            return  # Exit early
        try:  # The audit row must never crash the run
            with self.database_connection:  # Commit the update transaction
                self.database_connection.execute(  # Update ended_at, final_state, and failed_items_count
                    "UPDATE workflow_runs SET ended_at = ?, final_state = ?, failed_items_count = ? WHERE run_id = ?",  # SQL update
                    (
                        self.get_current_timestamp_text(),
                        final_state,
                        failed_items_count,
                        self.current_run_id,
                    ),  # Bind parameters
                )  # End of execute
            application_logger.debug(
                "DB write workflow_runs: run %d finished as %s with %d failed item(s).",
                self.current_run_id,
                final_state,
                failed_items_count,
            )  # Log the write
        except sqlite3.Error as finish_error:  # Log and continue
            application_logger.error(
                "Could not update workflow_runs: %s", finish_error
            )  # Report the failure

    @synchronized("state_lock")  # Synchronize the item_status upsert
    def record_item_status(
        self,
        stage_name: str,
        item_label: str,
        item_status: str,
        attempt_count: int = 0,
        error_message: str = "",
    ) -> None:  # Insert or update an item's processing state
        """Upsert an item's status in item_status."""  # Method docstring
        application_logger.debug(
            "DB write item_status: [%s] %s -> %s", stage_name, item_label, item_status
        )  # Log the write
        if self._closed:  # Skip when the database is already closed
            return  # Exit early
        with self.database_connection:  # Commit the upsert transaction
            self.database_connection.execute(  # Upsert on (stage_name, item_label)
                """
                INSERT INTO item_status (stage_name, item_label, item_status, attempt_count, error_message, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(stage_name, item_label) DO UPDATE SET
                    item_status = excluded.item_status,
                    attempt_count = CASE WHEN excluded.attempt_count > 0
                                         THEN excluded.attempt_count ELSE item_status.attempt_count END,
                    error_message = excluded.error_message,
                    updated_at = excluded.updated_at
                """,  # End of the upsert SQL
                (
                    stage_name,
                    item_label,
                    item_status,
                    attempt_count,
                    error_message,
                    self.get_current_timestamp_text(),
                ),  # Bind values
            )  # End of execute

    @synchronized("state_lock")  # Synchronize the attempt audit insert
    def record_attempt_result(
        self,
        stage_name: str,
        item_label: str,
        attempt_number: int,
        outcome: str,
        duration_seconds: float,
        error_message: str = "",
    ) -> None:  # Append one attempt outcome to attempt_history
        """Insert a row into attempt_history for auditing retries and timeouts."""  # Method docstring
        application_logger.debug(
            "DB write attempt_history: [%s] %s attempt %d -> %s (%.1fs)",
            stage_name,
            item_label,
            attempt_number,
            outcome,
            duration_seconds,
        )  # Log the write
        if self._closed:  # Skip when the database is closed
            return  # Exit early
        with self.database_connection:  # Commit the insert transaction
            self.database_connection.execute(  # Insert the attempt row
                """
                INSERT INTO attempt_history (
                    run_id, stage_name, item_label, attempt_number, outcome, duration_seconds, error_message, recorded_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,  # End of the insert SQL
                (
                    self.current_run_id,
                    stage_name,
                    item_label,
                    attempt_number,
                    outcome,
                    round(duration_seconds, 3),
                    error_message,
                    self.get_current_timestamp_text(),
                ),  # Bind values
            )  # End of execute

    @synchronized("state_lock")  # Synchronize the exported_files upsert
    def record_exported_file(
        self,
        file_path: Path,
        format_label: str,
        file_status: str,
        error_message: str = "",
    ) -> None:  # Record file validation status and size
        """Upsert file validation status and byte size into exported_files."""  # Method docstring
        application_logger.debug(
            "DB write exported_files: %s -> %s", file_path.name, file_status
        )  # Log the write
        if self._closed:  # Skip when the database is closed
            return  # Exit early
        file_size_bytes = 0  # Default size when the file is missing
        try:  # Safely stat the file
            if file_path.exists():  # Check that the file exists
                file_size_bytes = int(
                    file_path.stat().st_size
                )  # Read the actual byte size
        except OSError:  # Ignore transient stat errors
            file_size_bytes = 0  # Fall back to zero bytes
        with self.database_connection:  # Commit the upsert transaction
            self.database_connection.execute(  # Upsert the exported_files row
                """
                INSERT INTO exported_files (file_path, format_label, file_status, file_size_bytes, error_message, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(file_path) DO UPDATE SET
                    format_label = excluded.format_label,
                    file_status = excluded.file_status,
                    file_size_bytes = excluded.file_size_bytes,
                    error_message = excluded.error_message,
                    updated_at = excluded.updated_at
                """,  # End of the upsert SQL
                (
                    str(file_path.resolve()),
                    format_label,
                    file_status,
                    file_size_bytes,
                    error_message,
                    self.get_current_timestamp_text(),
                ),  # Bind values
            )  # End of execute

    @synchronized("state_lock")  # Synchronize the file validity lookup
    def is_file_recorded_valid_in_db(
        self, file_path: Path
    ) -> bool:  # Check the DB before re-validating a file on disk
        """Return True if file_path is marked 'valid' in exported_files with a matching size on disk."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return False  # Not verifiable
        try:  # Stat the local file to confirm existence and current size
            stat_result = file_path.stat()  # Read file metadata
        except OSError:  # The file does not exist or cannot be read
            return False  # Not valid
        database_row = self.database_connection.execute(  # Query exported_files by canonical path
            "SELECT file_status, file_size_bytes FROM exported_files WHERE file_path = ?",  # SQL select
            (str(file_path.resolve()),),  # Bind the resolved path
        ).fetchone()  # Fetch the matching record
        if database_row is None:  # Not recorded yet
            application_logger.debug(
                "DB miss exported_files: %s is not recorded.", file_path.name
            )  # Log the miss
            return (
                False  # The caller must validate the local file and save it to the DB
            )
        is_valid = str(database_row["file_status"]) == "valid" and int(
            database_row["file_size_bytes"]
        ) == int(
            stat_result.st_size
        )  # Valid status and matching byte count
        application_logger.debug(
            "DB lookup exported_files: %s valid=%s", file_path.name, is_valid
        )  # Log the lookup
        return is_valid  # Return the verdict

    @synchronized("state_lock")  # Synchronize the CAGE QPL option write
    def save_cage_qpl_labels(
        self, cage_code: str, qpl_labels: list[str]
    ) -> None:  # Persist QPL dropdown labels for a CAGE code
        """Store QPL option labels for cage_code and remember the lookup even when the list is empty."""  # Method docstring
        if self._closed:  # Skip when the database is closed
            return  # Exit early
        current_timestamp_text = (
            self.get_current_timestamp_text()
        )  # Capture one timestamp for the batch
        with self.database_connection:  # Commit an atomic replacement
            self.database_connection.execute(
                "DELETE FROM cage_qpl_options WHERE cage_code = ?", (cage_code,)
            )  # Drop stale options
            self.database_connection.executemany(  # Insert every dropdown label in one batch
                "INSERT OR REPLACE INTO cage_qpl_options (cage_code, qpl_label, updated_at) VALUES (?, ?, ?)",  # SQL insert
                [
                    (cage_code, str(label), current_timestamp_text)
                    for label in qpl_labels
                ],  # One tuple per label
            )  # End of the batch insert
            self.database_connection.execute(  # Remember the dropdown was read, even if it had no QPLs
                "INSERT OR REPLACE INTO cage_lookup_status (cage_code, option_count, updated_at) VALUES (?, ?, ?)",  # SQL upsert
                (cage_code, len(qpl_labels), current_timestamp_text),  # Bind values
            )  # End of the status upsert
        application_logger.debug(
            "DB write cage_qpl_options: CAGE %s has %d QPL option(s).",
            cage_code,
            len(qpl_labels),
        )  # Log the write

    @synchronized("state_lock")  # Synchronize the CAGE QPL option read
    def get_cage_qpl_labels(
        self, cage_code: str
    ) -> list[str] | None:  # Read cached QPL labels for a CAGE code
        """Return cached QPL labels for cage_code ([] if it has none), or None if never looked up."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return None  # Cache miss
        label_rows = self.database_connection.execute(  # Read cached labels in insertion order
            "SELECT qpl_label FROM cage_qpl_options WHERE cage_code = ? ORDER BY rowid",
            (cage_code,),  # SQL select
        ).fetchall()  # Fetch all rows
        if label_rows:  # Labels are cached
            application_logger.debug(
                "DB hit cage_qpl_options: CAGE %s has %d label(s).",
                cage_code,
                len(label_rows),
            )  # Log the hit
            return [
                str(label_row["qpl_label"]) for label_row in label_rows
            ]  # Return the cached labels
        status_row = self.database_connection.execute(  # Check whether the dropdown was already read and found empty
            "SELECT option_count FROM cage_lookup_status WHERE cage_code = ?",
            (cage_code,),  # SQL select
        ).fetchone()  # Fetch the status row
        if status_row is None:  # This CAGE code was never looked up on the server
            application_logger.debug(
                "DB miss cage_qpl_options: CAGE %s never looked up.", cage_code
            )  # Log the miss
            return None  # Cache miss
        application_logger.debug(
            "DB hit cage_lookup_status: CAGE %s has no QPL options.", cage_code
        )  # Log the empty hit
        return []  # Looked up before and there are no QPL options

    @synchronized("state_lock")  # Synchronize the cached QPL list read
    def get_cached_qpl_numbers(
        self, excel_file_path: Path
    ) -> list[str] | None:  # Read parsed QPL numbers if the file is unchanged
        """Return cached QPL numbers for excel_file_path if file size and modification time match."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return None  # Cache miss
        try:  # Stat the source Excel file
            stat_result = excel_file_path.stat()  # Read size and modification time
        except OSError:  # The source file is missing
            return None  # Cache miss
        cached_rows = self.database_connection.execute(  # Read cached QPL numbers for this file
            """
            SELECT qpl_number, file_size_bytes, file_mtime
            FROM extracted_qpl_records
            WHERE source_file_path = ?
            ORDER BY rowid
            """,  # End of the select SQL
            (str(excel_file_path.resolve()),),  # Bind the canonical path
        ).fetchall()  # Fetch all cached rows
        if not cached_rows:  # Nothing cached
            application_logger.debug(
                "DB miss extracted_qpl_records for %s.", excel_file_path.name
            )  # Log the miss
            return None  # Cache miss
        first_row = cached_rows[0]  # Inspect metadata from the first row
        size_changed = int(first_row["file_size_bytes"]) != int(
            stat_result.st_size
        )  # Compare byte sizes
        time_changed = (
            abs(float(first_row["file_mtime"]) - float(stat_result.st_mtime)) >= 0.001
        )  # Compare modification times
        if size_changed or time_changed:  # The file changed on disk since caching
            application_logger.debug(
                "DB stale extracted_qpl_records for %s.", excel_file_path.name
            )  # Log the stale cache
            return None  # Invalidate the cache
        application_logger.debug(
            "DB hit extracted_qpl_records: %d QPL number(s).", len(cached_rows)
        )  # Log the hit
        return [
            str(cached_row["qpl_number"]) for cached_row in cached_rows
        ]  # Return the ordered QPL numbers

    @synchronized("state_lock")  # Synchronize the parsed QPL number write
    def save_cached_qpl_numbers(
        self, excel_file_path: Path, qpl_numbers: list[str]
    ) -> None:  # Persist parsed QPL numbers of a workbook
        """Persist extracted QPL numbers for excel_file_path into SQLite."""  # Method docstring
        if self._closed:  # Skip when the database is closed
            return  # Exit early
        stat_result = (
            excel_file_path.stat()
        )  # Read the current size and modification time
        resolved_path_text = str(excel_file_path.resolve())  # Canonical path text
        current_timestamp_text = (
            self.get_current_timestamp_text()
        )  # Timestamp for the batch
        with self.database_connection:  # Commit an atomic update
            self.database_connection.execute(
                "DELETE FROM extracted_qpl_records WHERE source_file_path = ?",
                (resolved_path_text,),
            )  # Remove previous records for this file
            self.database_connection.executemany(  # Insert every distinct QPL number
                """
                INSERT OR REPLACE INTO extracted_qpl_records (
                    source_file_path, qpl_number, file_size_bytes, file_mtime, updated_at
                ) VALUES (?, ?, ?, ?, ?)
                """,  # End of the insert SQL
                [
                    (
                        resolved_path_text,
                        str(qpl_number),
                        int(stat_result.st_size),
                        float(stat_result.st_mtime),
                        current_timestamp_text,
                    )
                    for qpl_number in qpl_numbers
                ],  # One tuple per QPL number
            )  # End of the batch insert
        application_logger.debug(
            "DB write extracted_qpl_records: %d value(s) for %s.",
            len(qpl_numbers),
            excel_file_path.name,
        )  # Log the write

    @synchronized("state_lock")  # Synchronize the workbook indexing write
    def upsert_xlsx_file_contents(
        self,
        xlsx_file_path: Path,
        sheet_names_list: list[str],
        extracted_text_summary: str,
        sheet_rows: list[tuple[str, list[list[str]]]],
    ) -> None:  # Save sheet names, a text summary, and every row of a workbook
        """Store sheet names, a text summary, and every row of an .xlsx file in SQLite."""  # Method docstring
        if self._closed:  # Skip when the database is closed
            return  # Exit early
        stat_result = xlsx_file_path.stat()  # Read file size and modification time
        resolved_path_text = str(
            xlsx_file_path.resolve()
        )  # Canonical path used as the key in every table
        total_row_count = sum(
            len(rows_of_sheet) for _sheet_name, rows_of_sheet in sheet_rows
        )  # Count stored rows
        current_timestamp_text = (
            self.get_current_timestamp_text()
        )  # Timestamp for all rows
        with self.database_connection:  # Commit everything for this file in one transaction
            self.database_connection.execute(  # Upsert the summary row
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
                """,  # End of the upsert SQL
                (
                    resolved_path_text,
                    " | ".join(sheet_names_list),
                    extracted_text_summary,
                    int(stat_result.st_size),
                    float(stat_result.st_mtime),
                    current_timestamp_text,
                ),  # Bind values
            )  # End of the summary upsert
            self.database_connection.execute(
                "DELETE FROM xlsx_rows WHERE file_path = ?", (resolved_path_text,)
            )  # Drop old rows
            self.database_connection.executemany(  # Insert every row of every worksheet in one batch
                "INSERT INTO xlsx_rows (file_path, sheet_index, sheet_name, row_number, row_json) VALUES (?, ?, ?, ?, ?)",  # SQL insert
                [
                    (
                        resolved_path_text,
                        sheet_index,
                        sheet_name,
                        row_number,
                        json.dumps(row_values, ensure_ascii=False),
                    )
                    for sheet_index, (sheet_name, rows_of_sheet) in enumerate(
                        sheet_rows
                    )  # Worksheets in order
                    for row_number, row_values in enumerate(
                        rows_of_sheet, start=1
                    )  # Rows in order
                ],  # End of the parameter list
            )  # End of the batch insert
            self.database_connection.execute(  # Mark the file as fully stored for its current size and modification time
                """
                INSERT INTO xlsx_row_index (file_path, sheet_count, row_count, file_size_bytes, file_mtime, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(file_path) DO UPDATE SET
                    sheet_count = excluded.sheet_count,
                    row_count = excluded.row_count,
                    file_size_bytes = excluded.file_size_bytes,
                    file_mtime = excluded.file_mtime,
                    updated_at = excluded.updated_at
                """,  # End of the upsert SQL
                (
                    resolved_path_text,
                    len(sheet_rows),
                    total_row_count,
                    int(stat_result.st_size),
                    float(stat_result.st_mtime),
                    current_timestamp_text,
                ),  # Bind values
            )  # End of the row index upsert
        application_logger.debug(
            "DB write xlsx_rows: %d row(s) stored for %s.",
            total_row_count,
            xlsx_file_path.name,
        )  # Log the write

    @synchronized("state_lock")  # Synchronize the index lookup
    def is_xlsx_already_indexed(
        self, xlsx_file_path: Path
    ) -> bool:  # Check whether a workbook is indexed in SQLite
        """Return True if the file is indexed with a matching size and modification time."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return False  # Not indexed
        try:  # Stat the file on disk
            stat_result = xlsx_file_path.stat()  # Read size and modification time
        except OSError:  # The file is missing
            return False  # Not indexed
        index_row = self.database_connection.execute(  # Query the row index by resolved path
            "SELECT file_size_bytes, file_mtime FROM xlsx_row_index WHERE file_path = ?",
            (str(xlsx_file_path.resolve()),),  # SQL select
        ).fetchone()  # Fetch the row
        if index_row is None:  # Not found
            return False  # Not indexed
        return (
            int(index_row["file_size_bytes"]) == int(stat_result.st_size)
            and abs(float(index_row["file_mtime"]) - float(stat_result.st_mtime))
            < 0.001
        )  # Size and modification time must match the disk

    @synchronized("state_lock")  # Synchronize the stored row read
    def get_indexed_xlsx_rows(
        self, xlsx_file_path: Path
    ) -> list[list[tuple[str, ...]]] | None:  # Read stored rows per worksheet
        """Return stored rows (one list per worksheet) for an unchanged indexed .xlsx file, else None."""  # Method docstring
        if self._closed or not self.is_xlsx_already_indexed(
            xlsx_file_path
        ):  # Need an open DB and a matching index
            return None  # Cache miss; the caller falls back to the workbook
        resolved_path_text = str(
            xlsx_file_path.resolve()
        )  # Canonical path used as the DB key
        index_row = self.database_connection.execute(  # Read the worksheet count recorded at indexing time
            "SELECT sheet_count FROM xlsx_row_index WHERE file_path = ?",
            (resolved_path_text,),  # SQL select
        ).fetchone()  # Fetch the index row
        if index_row is None:  # The index record vanished
            return None  # Cache miss
        stored_rows = self.database_connection.execute(  # Read all stored rows in worksheet and row order
            "SELECT sheet_index, row_json FROM xlsx_rows WHERE file_path = ? ORDER BY sheet_index, row_number",  # SQL select
            (resolved_path_text,),  # Bind the resolved path
        ).fetchall()  # Fetch all rows
        worksheets: list[list[tuple[str, ...]]] = [
            [] for _ in range(int(index_row["sheet_count"]))
        ]  # One list per worksheet
        for stored_row in stored_rows:  # Visit stored rows in order
            worksheets[int(stored_row["sheet_index"])].append(
                tuple(json.loads(str(stored_row["row_json"])))
            )  # Rebuild the row tuple
        application_logger.debug(
            "DB hit xlsx_rows: %d row(s) read for %s.",
            len(stored_rows),
            xlsx_file_path.name,
        )  # Log the read
        return worksheets  # Return rows grouped per worksheet

    @synchronized("state_lock")  # Synchronize the named worksheet read
    def get_indexed_xlsx_named_sheets(
        self, xlsx_file_path: Path
    ) -> list[tuple[str, list[tuple[str, ...]]]] | None:  # Read (name, rows) pairs
        """Return stored (sheet name, rows) pairs for an unchanged indexed .xlsx file, else None."""  # Method docstring
        if self._closed or not self.is_xlsx_already_indexed(
            xlsx_file_path
        ):  # Need an open DB and a matching index
            return None  # Cache miss
        stored_rows = self.database_connection.execute(  # Read all stored rows in worksheet and row order
            "SELECT sheet_index, sheet_name, row_json FROM xlsx_rows WHERE file_path = ? ORDER BY sheet_index, row_number",  # SQL select
            (str(xlsx_file_path.resolve()),),  # Bind the resolved path
        ).fetchall()  # Fetch all rows
        worksheets_by_position: dict[int, tuple[str, list[tuple[str, ...]]]] = (
            {}
        )  # Worksheet position -> (name, rows)
        for stored_row in stored_rows:  # Group rows per worksheet
            sheet_position = int(stored_row["sheet_index"])  # Worksheet position
            worksheet_entry = worksheets_by_position.setdefault(
                sheet_position, (str(stored_row["sheet_name"]), [])
            )  # Find or create
            worksheet_entry[1].append(
                tuple(json.loads(str(stored_row["row_json"])))
            )  # Append the rebuilt row
        application_logger.debug(
            "DB hit xlsx_rows (named): %d sheet(s) for %s.",
            len(worksheets_by_position),
            xlsx_file_path.name,
        )  # Log
        return [
            worksheets_by_position[position]
            for position in sorted(worksheets_by_position)
        ]  # Worksheets in order

    @synchronized("state_lock")  # Synchronize the valid export token index build
    def load_valid_export_token_index(
        self,
    ) -> dict[str, list[Path]]:  # Build a file-name token index of valid exports
        """Return {upper-case file name token: [valid export paths]} from one scan of exported_files."""  # Method docstring
        token_index: dict[str, list[Path]] = {}  # Result map from stem token to paths
        if self._closed:  # A closed database cannot answer
            return token_index  # Nothing to index
        for (
            database_row
        ) in self.database_connection.execute(  # One pass over every valid file record
            "SELECT file_path FROM exported_files WHERE file_status = 'valid'"  # SQL select
        ):  # Iterate rows lazily
            candidate_path = Path(
                str(database_row["file_path"])
            )  # Convert the stored text to a Path
            for stem_token in {
                token for token in candidate_path.stem.upper().split("_") if token
            }:  # Distinct tokens of the stem
                token_index.setdefault(stem_token, []).append(
                    candidate_path
                )  # Register the path under each token
        application_logger.debug(
            "DB read exported_files: token index has %d token(s).", len(token_index)
        )  # Log the build
        return token_index  # Return the finished index

    @synchronized("state_lock")  # Synchronize the QPL number write
    def save_qpl_numbers(
        self, qpl_numbers: list[str], source_file_path: Path
    ) -> None:  # Store every parsed QPL number
        """Replace the qpl_numbers table with the authoritative list parsed from source_file_path."""  # Method docstring
        if self._closed:  # Skip when the database is closed
            return  # Exit early
        current_timestamp_text = (
            self.get_current_timestamp_text()
        )  # Timestamp for the batch
        with self.database_connection:  # Commit atomically
            self.database_connection.execute(
                "DELETE FROM qpl_numbers"
            )  # Drop the previous list so removed QPLs disappear
            self.database_connection.executemany(  # Insert every QPL number in one batch
                "INSERT OR REPLACE INTO qpl_numbers (qpl_number, source_file_path, updated_at) VALUES (?, ?, ?)",  # SQL insert
                [
                    (qpl_number, str(source_file_path), current_timestamp_text)
                    for qpl_number in qpl_numbers
                ],  # One tuple per QPL number
            )  # End of the batch insert
        application_logger.debug(
            "DB write qpl_numbers: %d QPL number(s) from %s.",
            len(qpl_numbers),
            source_file_path.name,
        )  # Log the write

    @synchronized("state_lock")  # Synchronize the QPL number read
    def get_all_qpl_numbers(self) -> list[str]:  # Read every stored QPL number
        """Return all QPL numbers stored in SQLite in insertion order ([] when none)."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return []  # Empty list
        qpl_rows = self.database_connection.execute(
            "SELECT qpl_number FROM qpl_numbers ORDER BY rowid"
        ).fetchall()  # Read all numbers
        application_logger.debug(
            "DB read qpl_numbers: %d QPL number(s) found.", len(qpl_rows)
        )  # Log the read
        return [
            str(qpl_row["qpl_number"]) for qpl_row in qpl_rows
        ]  # Return a plain list

    @synchronized("state_lock")  # Synchronize the supplier CAGE write
    def save_supplier_cage_codes(
        self, qpl_number: str, cage_codes: list[str], source_file_path: Path
    ) -> None:  # Store one supplier report
        """Store cage_codes for qpl_number in cage_codes and qpl_cage_links, and mark the supplier report as parsed."""  # Method docstring
        if self._closed:  # Skip when the database is closed
            return  # Exit early
        current_timestamp_text = (
            self.get_current_timestamp_text()
        )  # Timestamp for the batch
        with self.database_connection:  # Commit atomically
            self.database_connection.execute(
                "DELETE FROM qpl_cage_links WHERE qpl_number = ?", (qpl_number,)
            )  # Drop stale links
            self.database_connection.executemany(  # Insert every distinct CAGE code
                "INSERT OR IGNORE INTO cage_codes (cage_code, updated_at) VALUES (?, ?)",  # SQL insert
                [
                    (cage_code, current_timestamp_text) for cage_code in cage_codes
                ],  # One tuple per CAGE code
            )  # End of the CAGE insert
            self.database_connection.executemany(  # Insert every QPL-to-CAGE link
                "INSERT OR REPLACE INTO qpl_cage_links (qpl_number, cage_code, source_file_path, updated_at) VALUES (?, ?, ?, ?)",  # SQL insert
                [
                    (
                        qpl_number,
                        cage_code,
                        str(source_file_path),
                        current_timestamp_text,
                    )
                    for cage_code in cage_codes
                ],  # One tuple per link
            )  # End of the link insert
            self.database_connection.execute(  # Remember this supplier report was parsed, even with no CAGE codes
                "INSERT OR REPLACE INTO qpl_supplier_status (qpl_number, source_file_path, cage_count, updated_at) VALUES (?, ?, ?, ?)",  # SQL upsert
                (
                    qpl_number,
                    str(source_file_path),
                    len(cage_codes),
                    current_timestamp_text,
                ),  # Bind values
            )  # End of the status upsert
        application_logger.debug(
            "DB write qpl_cage_links: QPL %s has %d CAGE code(s) (from %s).",
            qpl_number,
            len(cage_codes),
            source_file_path.name,
        )  # Log the write

    @synchronized("state_lock")  # Synchronize the supplier CAGE read
    def get_cage_codes_for_qpl(
        self, qpl_number: str
    ) -> list[str] | None:  # Read the CAGE codes stored for one QPL number
        """Return the stored CAGE codes for qpl_number ([] if parsed with none), or None if never parsed."""  # Method docstring
        if self._closed:  # A closed database cannot answer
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
        link_rows = self.database_connection.execute(  # Read the linked CAGE codes
            "SELECT cage_code FROM qpl_cage_links WHERE qpl_number = ? ORDER BY rowid",
            (qpl_number,),  # SQL select
        ).fetchall()  # Fetch all rows
        application_logger.debug(
            "DB hit qpl_cage_links: QPL %s has %d CAGE code(s).",
            qpl_number,
            len(link_rows),
        )  # Log the hit
        return [
            str(link_row["cage_code"]) for link_row in link_rows
        ]  # Return a plain list of CAGE codes

    @synchronized("state_lock")  # Synchronize the supplier status lookup
    def is_supplier_parsed(
        self, qpl_number: str
    ) -> bool:  # Check whether a supplier report was parsed into the DB
        """Return True when qpl_number has a qpl_supplier_status record."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return False  # Not parsed
        status_row = self.database_connection.execute(  # Look up the status row
            "SELECT 1 FROM qpl_supplier_status WHERE qpl_number = ?",
            (qpl_number,),  # SQL select
        ).fetchone()  # Fetch the row
        return status_row is not None  # True when a record exists

    @synchronized("state_lock")  # Synchronize the data source log write
    def record_data_source(
        self, stage_name: str, item_label: str, data_source: str, detail: str = ""
    ) -> None:  # Record where data came from
        """Record in data_source_log whether an item came from the 'db', a 'local_file', or the 'server'."""  # Method docstring
        application_logger.debug(
            "DATA SOURCE [%s] %s -> %s %s", stage_name, item_label, data_source, detail
        )  # Always log the decision
        if self._closed:  # Skip the DB write when closed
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
                        self.get_current_timestamp_text(),
                    ),  # Bind values
                )  # End of the insert
        except sqlite3.Error as source_log_error:  # Log and continue
            application_logger.error(
                "Could not write data_source_log: %s", source_log_error
            )  # Report the failure

    @staticmethod  # Pure helper without instance state
    def is_lock_holder_alive(
        process_id: int, host_name: str, heartbeat_epoch: float
    ) -> bool:  # Decide whether a lock row is live
        """Return True when the lock holder looks alive: fresh heartbeat and (on this host) an existing process."""  # Method docstring
        if (
            time.time() - heartbeat_epoch > RUN_LOCK_STALE_SECONDS
        ):  # The heartbeat stopped, so the holder died
            return False  # Stale
        if (
            host_name == socket.gethostname()
            and sys.platform != "win32"
            and process_id != os.getpid()
        ):  # Same machine: ask the OS
            try:  # Signal 0 only checks existence
                os.kill(process_id, 0)  # Raises when the process is gone
            except ProcessLookupError:  # No such process
                return False  # The holder crashed or was killed
            except OSError:  # Exists but belongs to another user, or cannot be checked
                return True  # Assume alive
        return True  # Fresh heartbeat and no evidence of death

    @synchronized("state_lock")  # Synchronize the lock acquisition
    def acquire_db_run_lock(
        self, lock_name: str
    ) -> None:  # Take the DB run lock atomically before the run starts
        """Write the 'locked' row, or raise PreflightError when a live run already holds the lock."""  # Method docstring
        if self._closed:  # Skip when the database is closed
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
                if self.is_lock_holder_alive(
                    int(existing_row["process_id"]),
                    str(existing_row["host_name"]),
                    float(existing_row["heartbeat_epoch"]),
                ):  # The holder is still alive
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
                    self.get_current_timestamp_text(),
                    time.time(),
                ),  # Bind values
            )  # End of the upsert
            connection.commit()  # Publish the lock to other processes
        except BaseException:  # Includes PreflightError and Ctrl+C
            connection.rollback()  # Leave the database unchanged
            raise  # Propagate the error
        self.run_lock_name = lock_name  # Remember that this process holds the lock
        self.lock_stop_event = (
            threading.Event()
        )  # Event that stops the heartbeat thread
        self.lock_heartbeat_thread = threading.Thread(  # Daemon thread refreshing the lock row while the run lives
            target=self._run_lock_heartbeat_loop,
            args=(lock_name, self.lock_stop_event),
            name="db-lock-heartbeat",
            daemon=True,
        )  # End of the Thread
        self.lock_heartbeat_thread.start()  # Start refreshing
        application_logger.debug(
            "DB write run_lock: LOCKED %s by pid %d.", lock_name, os.getpid()
        )  # Log the write

    def _run_lock_heartbeat_loop(
        self, lock_name: str, stop_event: threading.Event
    ) -> None:  # Refresh the lock row until stopped
        """Update the lock heartbeat every RUN_LOCK_HEARTBEAT_SECONDS until stop_event is set."""  # Method docstring
        while not stop_event.wait(
            RUN_LOCK_HEARTBEAT_SECONDS
        ):  # Sleep, waking early when stopped
            try:  # Never let the heartbeat thread die
                self.touch_db_run_lock(lock_name)  # Refresh the row
            except sqlite3.Error as heartbeat_error:  # Log and keep trying
                application_logger.warning(
                    "Could not refresh the DB lock heartbeat: %s", heartbeat_error
                )  # Report the failure

    @synchronized("state_lock")  # Synchronize the heartbeat write
    def touch_db_run_lock(
        self, lock_name: str
    ) -> None:  # Refresh this process's lock row
        """Set heartbeat_epoch to now for our own lock row, recreating the row if the DB was replaced."""  # Method docstring
        if self._closed:  # Nothing to do when closed
            return  # Exit early
        with self.database_connection:  # Commit atomically
            cursor = self.database_connection.execute(  # Refresh only our own row
                "UPDATE run_lock SET heartbeat_epoch = ? WHERE lock_name = ? AND process_id = ?",  # SQL update
                (time.time(), lock_name, os.getpid()),  # Bind values
            )  # End of the update
            if cursor.rowcount == 0:  # The row vanished (database replaced)
                self.database_connection.execute(  # Recreate it unless somebody else now owns the lock
                    "INSERT OR IGNORE INTO run_lock (lock_name, process_id, host_name, locked_at, heartbeat_epoch) VALUES (?, ?, ?, ?, ?)",  # SQL insert
                    (
                        lock_name,
                        os.getpid(),
                        socket.gethostname(),
                        self.get_current_timestamp_text(),
                        time.time(),
                    ),  # Bind values
                )  # End of the insert
        application_logger.debug(
            "DB write run_lock: heartbeat refreshed for %s.", lock_name
        )  # Log the heartbeat

    def release_db_run_lock(
        self, lock_name: str
    ) -> None:  # Stop the heartbeat and remove the lock row at the end of the run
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

    @synchronized("state_lock")  # Synchronize the lock row removal
    def _delete_run_lock_row(self, lock_name: str) -> None:  # Delete our own lock row
        """Delete the run_lock row for lock_name if it belongs to this process."""  # Method docstring
        if self._closed:  # Nothing to do when the database is closed
            return  # Exit early
        try:  # Removal problems must not mask the real outcome of the run
            with self.database_connection:  # Commit atomically
                self.database_connection.execute(  # Delete only our own row
                    "DELETE FROM run_lock WHERE lock_name = ? AND process_id = ?",
                    (lock_name, os.getpid()),  # SQL delete
                )  # End of the delete
            application_logger.debug(
                "DB write run_lock: UNLOCKED %s (row removed).", lock_name
            )  # Log the removal
        except sqlite3.Error as delete_error:  # Log and continue
            application_logger.error(
                "Could not remove the run_lock row: %s", delete_error
            )  # Report the failure

    @synchronized("state_lock")  # Synchronize the designation status read
    def is_designation_file_parsed(
        self, xlsx_file_path: Path
    ) -> bool:  # Check whether a CAGE report was parsed for designations
        """Return True when designation_file_status matches the file's current size and modification time."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return False  # Not parsed
        status_row = self.database_connection.execute(  # Look up the file's status row
            "SELECT file_size_bytes, file_mtime FROM designation_file_status WHERE source_file_path = ?",  # SQL select
            (str(xlsx_file_path.resolve()),),  # Bind the resolved path
        ).fetchone()  # Fetch the row
        if status_row is None:  # Never parsed
            return False  # Parse it
        try:  # The file may have disappeared
            stat_result = xlsx_file_path.stat()  # Current size and modification time
        except OSError:  # Missing file
            return False  # Parse (and fail) later
        return (
            int(status_row["file_size_bytes"]) == int(stat_result.st_size)
            and abs(float(status_row["file_mtime"]) - float(stat_result.st_mtime))
            < 1e-6
        )  # Unchanged since parsing

    @synchronized("state_lock")  # Synchronize the designation write
    def save_designation_entries(
        self,
        xlsx_file_path: Path,
        file_status: str,
        status_detail: str,
        cage_code: str,
        qpl_label: str,
        file_entries: list[tuple[str, "DesignationEntry"]],
    ) -> None:  # Store every designation/NSN entry of one CAGE report file
        """Replace this file's sources, insert new distinct designation/NSN records, drop orphans, and mark the file parsed."""  # Method docstring
        if self._closed:  # Skip when the database is closed
            return  # Exit early
        resolved_path_text = str(
            xlsx_file_path.resolve()
        )  # Canonical path used as the DB key
        stat_result = (
            xlsx_file_path.stat()
        )  # Size and modification time recorded with the status
        current_timestamp_text = (
            self.get_current_timestamp_text()
        )  # Timestamp for all rows
        with self.database_connection:  # One transaction per file
            self.database_connection.execute(
                "DELETE FROM designation_nsn_sources WHERE source_file_path = ?",
                (resolved_path_text,),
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
                        resolved_path_text,
                        current_timestamp_text,
                    ),  # Bind values
                )  # End of the record insert
                self.database_connection.execute(  # Record where this occurrence came from
                    "INSERT OR IGNORE INTO designation_nsn_sources (designation_key, nsn_key, cage_code, qpl_label, source_file_path, sheet_name, row_number, designation_cell_original, nsn_cell_original) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",  # SQL insert
                    (
                        designation_key,
                        nsn_key,
                        cage_code,
                        qpl_label,
                        resolved_path_text,
                        sheet_name,
                        entry.row_number,
                        entry.designation_cell,
                        entry.nsn_cell,
                    ),  # Bind values
                )  # End of the source insert
            self.database_connection.execute(  # Remove pairs no file supports any more
                "DELETE FROM designation_nsn_records WHERE NOT EXISTS (SELECT 1 FROM designation_nsn_sources source_row WHERE source_row.designation_key = designation_nsn_records.designation_key AND source_row.nsn_key = designation_nsn_records.nsn_key)"  # SQL delete
            )  # End of the orphan cleanup
            self.database_connection.execute(  # Mark the file as parsed for its current size and modification time
                "INSERT OR REPLACE INTO designation_file_status (source_file_path, file_size_bytes, file_mtime, status, record_count, detail, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?)",  # SQL upsert
                (
                    resolved_path_text,
                    int(stat_result.st_size),
                    float(stat_result.st_mtime),
                    file_status,
                    len(file_entries),
                    status_detail,
                    current_timestamp_text,
                ),  # Bind values
            )  # End of the status upsert
        application_logger.debug(
            "DB write designation_nsn: %s -> %s (%d entries).",
            xlsx_file_path.name,
            file_status,
            len(file_entries),
        )  # Log the write

    @synchronized("state_lock")  # Synchronize the designation totals read
    def get_designation_summary(
        self,
    ) -> dict[str, Any]:  # Totals of the compiled designation/NSN data
        """Return counts of distinct designations, distinct NSNs, pairs, and files per status."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return {
                "designations": 0,
                "nsns": 0,
                "pairs": 0,
                "files_by_status": {},
            }  # Empty summary
        totals_row = self.database_connection.execute(  # Count distinct values in one query
            "SELECT COUNT(DISTINCT designation_key) AS designations, COUNT(DISTINCT CASE WHEN nsn_key <> '' THEN nsn_key END) AS nsns, COUNT(*) AS pairs FROM designation_nsn_records"  # SQL select
        ).fetchone()  # Fetch the totals
        status_rows = self.database_connection.execute(  # Count files per parse status
            "SELECT status, COUNT(*) AS file_count FROM designation_file_status GROUP BY status ORDER BY status"  # SQL select
        ).fetchall()  # Fetch the rows
        return {  # Assemble the summary
            "designations": int(totals_row["designations"]),  # Distinct designations
            "nsns": int(totals_row["nsns"]),  # Distinct NSNs
            "pairs": int(totals_row["pairs"]),  # Distinct designation and NSN pairs
            "files_by_status": {
                str(status_row["status"]): int(status_row["file_count"])
                for status_row in status_rows
            },  # Files per status
        }  # End of the summary

    @synchronized("state_lock")  # Synchronize the NSN list rebuild
    def rebuild_nsn_list(
        self,
    ) -> int:  # Rebuild the nsn_numbers list from the parsed designation/NSN records
        """Replace nsn_numbers with every distinct valid 13-digit NSN in designation_nsn_records (first-seen order); return the count."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return 0  # Nothing stored
        candidate_rows = self.database_connection.execute(  # One row per distinct NSN key, in first-seen order
            """
            SELECT nsn_key, MIN(nsn) AS nsn_text, MIN(first_seen_file) AS first_seen_file
            FROM designation_nsn_records
            WHERE nsn_key <> ''
            GROUP BY nsn_key
            ORDER BY MIN(rowid)
            """  # End of the select SQL
        ).fetchall()  # Fetch all distinct NSN rows
        valid_rows = [
            candidate_row
            for candidate_row in candidate_rows
            if re.fullmatch(r"\d{13}", str(candidate_row["nsn_key"]))
        ]  # Keep real 13-digit NSNs
        skipped_count = len(candidate_rows) - len(
            valid_rows
        )  # Odd values that are not NSNs
        current_timestamp_text = (
            self.get_current_timestamp_text()
        )  # Timestamp for the batch
        with self.database_connection:  # Commit atomically
            self.database_connection.execute(
                "DELETE FROM nsn_numbers"
            )  # Drop the previous list so removed NSNs disappear
            self.database_connection.executemany(  # Insert every NSN in one batch
                "INSERT OR REPLACE INTO nsn_numbers (nsn_key, nsn, first_seen_file, updated_at) VALUES (?, ?, ?, ?)",  # SQL insert
                [
                    (
                        str(valid_row["nsn_key"]),
                        str(valid_row["nsn_text"]),
                        str(valid_row["first_seen_file"]),
                        current_timestamp_text,
                    )
                    for valid_row in valid_rows
                ],  # One tuple per NSN
            )  # End of the batch insert
        application_logger.debug(
            "DB write nsn_numbers: %d NSN(s) stored.", len(valid_rows)
        )  # Log the write
        if skipped_count:  # Mention values that were not valid NSNs
            application_logger.warning(
                "%d designation NSN value(s) are not 13-digit NSNs and were left out of the NSN list.",
                skipped_count,
            )  # Warn
        return len(valid_rows)  # Return the number of stored NSNs

    @synchronized("state_lock")  # Synchronize the NSN list read
    def get_all_nsn_numbers(self) -> list[str]:  # Read the stored NSN list
        """Return every NSN (13 digits, no dashes) stored in SQLite in first-seen order ([] when none)."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return []  # Empty list
        nsn_rows = self.database_connection.execute(
            "SELECT nsn_key FROM nsn_numbers ORDER BY rowid"
        ).fetchall()  # Read all NSNs
        application_logger.debug(
            "DB read nsn_numbers: %d NSN(s) found.", len(nsn_rows)
        )  # Log the read
        return [str(nsn_row["nsn_key"]) for nsn_row in nsn_rows]  # Return a plain list

    @synchronized("state_lock")  # Synchronize the designation list rebuild
    def rebuild_government_designation_list(
        self,
    ) -> int:  # Rebuild the government_designations list from the parsed records
        """Replace government_designations with every unique designation (first-seen order, original text); return the count."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return 0  # Nothing stored
        first_seen_rows = self.database_connection.execute(  # The first-seen row of every distinct designation key
            """
            SELECT designation_key, government_designation, first_seen_file
            FROM designation_nsn_records
            WHERE designation_key <> ''
              AND rowid IN (SELECT MIN(rowid) FROM designation_nsn_records GROUP BY designation_key)
            ORDER BY rowid
            """  # End of the select SQL
        ).fetchall()  # Fetch the distinct designation rows
        token_usage_count: dict[str, int] = (
            {}
        )  # How many designations share each file name token
        for (
            first_seen_row
        ) in first_seen_rows:  # Count the sanitized, case-insensitive tokens
            token_text = sanitize_filename_segment(
                str(first_seen_row["government_designation"])
            ).upper()  # Token of this designation
            token_usage_count[token_text] = (
                token_usage_count.get(token_text, 0) + 1
            )  # Count it
        stored_rows: list[tuple[str, str, str, str]] = (
            []
        )  # (key, designation, file token, first seen file)
        for first_seen_row in first_seen_rows:  # Build one stored row per designation
            designation_text = str(
                first_seen_row["government_designation"]
            )  # Original designation text
            file_token = sanitize_filename_segment(designation_text)  # File name token
            if (
                not file_token or token_usage_count[file_token.upper()] > 1
            ):  # Empty or shared token: make the file name unique
                file_token = f"{file_token}_{hashlib.sha1(str(first_seen_row['designation_key']).encode('utf-8')).hexdigest()[:8]}".strip(
                    "_"
                )  # Add a short hash
            stored_rows.append(
                (
                    str(first_seen_row["designation_key"]),
                    designation_text,
                    file_token,
                    str(first_seen_row["first_seen_file"]),
                )
            )  # Keep the row
        current_timestamp_text = (
            self.get_current_timestamp_text()
        )  # Timestamp for the batch
        with self.database_connection:  # Commit atomically
            self.database_connection.execute(
                "DELETE FROM government_designations"
            )  # Drop the previous list so removed designations disappear
            self.database_connection.executemany(  # Insert every designation in one batch
                "INSERT OR REPLACE INTO government_designations (designation_key, designation, file_token, first_seen_file, updated_at) VALUES (?, ?, ?, ?, ?)",  # SQL insert
                [
                    (
                        key_text,
                        designation_text,
                        file_token,
                        first_seen_file,
                        current_timestamp_text,
                    )
                    for key_text, designation_text, file_token, first_seen_file in stored_rows
                ],  # One tuple per designation
            )  # End of the batch insert
        application_logger.debug(
            "DB write government_designations: %d designation(s) stored.",
            len(stored_rows),
        )  # Log the write
        return len(stored_rows)  # Return the number of stored designations

    @synchronized("state_lock")  # Synchronize the designation list read
    def get_all_government_designations(
        self,
    ) -> list[tuple[str, str]]:  # Read the stored designation list
        """Return [(designation, file name token)] in first-seen order ([] when none)."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return []  # Empty list
        designation_rows = self.database_connection.execute(
            "SELECT designation, file_token FROM government_designations ORDER BY rowid"
        ).fetchall()  # Read all designations
        application_logger.debug(
            "DB read government_designations: %d designation(s) found.",
            len(designation_rows),
        )  # Log the read
        return [
            (str(designation_row["designation"]), str(designation_row["file_token"]))
            for designation_row in designation_rows
        ]  # Plain list

    @synchronized("state_lock")  # Synchronize the CAGE and QPL export check
    def has_cage_qpl_in_db(
        self, target_cage_code: str, qpl_option_label: str
    ) -> bool:  # Check the DB for valid CAGE and QPL exports
        """Return True if a valid file for every required export format exists for this exact CAGE code and QPL."""  # Method docstring
        if self._closed:  # A closed database cannot answer
            return False  # Not found
        clean_cage_token = sanitize_filename_segment(
            target_cage_code
        ).upper()  # Sanitize the CAGE token
        if not clean_cage_token or not sanitize_filename_segment(
            qpl_option_label
        ):  # Reject blank identifiers
            return False  # Invalid inputs
        candidate_rows = self.database_connection.execute(  # Query valid files containing the CAGE code
            "SELECT file_path FROM exported_files WHERE file_status = 'valid' AND UPPER(file_path) LIKE ?",  # SQL select
            (f"%{clean_cage_token}%",),  # Wildcard filter on the CAGE token
        ).fetchall()  # Fetch candidate rows
        found_extensions: set[str] = set()  # Matched file extensions (.xlsx, .pdf)
        for candidate_row in candidate_rows:  # Visit candidate file paths
            candidate_path = Path(
                str(candidate_row["file_path"])
            )  # Convert the text to a Path
            if candidate_path.exists() and is_cage_report_stem_match(
                candidate_path.stem, target_cage_code, qpl_option_label
            ):  # The file exists and matches the exact CAGE and QPL
                found_extensions.add(
                    candidate_path.suffix.lower()
                )  # Record the normalized extension
        has_every_required_format = all(
            export_format.file_extension in found_extensions
            for export_format in REQUIRED_FORMATS_TO_SKIP_SERVER
        )  # Every required format must be present
        application_logger.debug(
            "DB lookup CAGE %s / %s: required formats present=%s",
            target_cage_code,
            qpl_option_label,
            has_every_required_format,
        )  # Log the lookup
        return has_every_required_format  # Return the verdict

    @synchronized("state_lock")  # Synchronize the database shutdown
    def close_connection(
        self, compact: bool = True
    ) -> None:  # Compact (optionally) and close the database cleanly
        """Run VACUUM to compact the single database file and close cleanly."""  # Method docstring
        if self._closed:  # Guard against duplicate close calls
            return  # Exit early
        self._closed = True  # Mark the store as closed
        try:  # Compact the database in place (skipped when another run owns it)
            if compact:  # Only compact when this process held the run lock
                self.database_connection.execute(
                    "VACUUM;"
                )  # Rebuild and compact the SQLite file
                application_logger.debug(
                    "SQLite database compacted with VACUUM."
                )  # Log the compaction
        except sqlite3.Error as vacuum_error:  # Log but do not fail on a VACUUM error
            application_logger.debug(
                "Ignored error during SQLite VACUUM: %s", vacuum_error
            )  # Log the ignored error
        try:  # Close the SQLite connection
            self.database_connection.close()  # Close the handle
            application_logger.debug("SQLite connection closed.")  # Log the closing
        except sqlite3.Error as close_error:  # Ignore close errors during teardown
            application_logger.debug(
                "Ignored error closing SQLite connection: %s", close_error
            )  # Log the ignored error


sqlite_state_store: SqliteStateStore | None = (
    None  # Global reference to the active SqliteStateStore
)


# ------------------------------------------------------------------------------
# In-memory progress tracking
# ------------------------------------------------------------------------------
@dataclass  # Dataclass holding the counters of one workflow stage
class StageProgress:  # Tracks total, completed, skipped, failed, and ongoing items of a stage
    """Track item counts and active item state for a single workflow stage."""  # Class docstring

    stage_name: str  # Human-readable stage title
    total_items: int | None = None  # Total items in the stage once known
    completed_count: int = 0  # Items newly exported in this run
    skipped_count: int = 0  # Items satisfied from the DB or local disk
    failed_count: int = 0  # Items that failed after all retries
    ongoing_item_labels: set[str] = field(
        default_factory=set
    )  # Items currently being processed
    failed_item_labels: list[str] = field(
        default_factory=list
    )  # Ordered labels of failed items

    @property  # Computed property for the number of active items
    def ongoing_count(self) -> int:  # Return the number of items running now
        return len(self.ongoing_item_labels)  # Size of the ongoing set

    @property  # Computed property for successfully finished items
    def successful_count(self) -> int:  # Return completed plus skipped items
        return self.completed_count + self.skipped_count  # Sum of both counters

    @property  # Computed property for items not yet started
    def pending_count(self) -> int | None:  # Return the number of items not yet started
        if (
            self.total_items is None
        ):  # The total is unknown until the previous stage finishes
            return None  # Unknown pending count
        accounted_items = (
            self.successful_count + self.failed_count + self.ongoing_count
        )  # Items already accounted for
        return max(
            self.total_items - accounted_items, 0
        )  # Clamp the pending count at zero


class ProgressTracker:  # Thread-safe progress aggregator and console summary printer
    """Maintain progress across all workflow stages and print summaries to the console."""  # Class docstring

    def __init__(self) -> None:  # Initialize the stage map and start the timer
        self.progress_lock = (
            threading.RLock()
        )  # Re-entrant lock protecting the counters
        self.stage_progress_map = {
            stage_name: StageProgress(stage_name=stage_name)
            for stage_name in PROGRESS_STAGE_NAMES
        }  # One entry per stage
        self.workflow_start_time = (
            time.monotonic()
        )  # Monotonic start timestamp for the estimate
        self.workflow_state = "STARTING"  # Current high-level workflow state text
        self.current_stage_name = ""  # Stage being processed right now
        self.stage_start_times: dict[str, float] = {}  # Monotonic start time per stage
        self.report_stop_event: threading.Event | None = (
            None  # Stops the periodic progress reporter
        )
        self.report_thread: threading.Thread | None = (
            None  # Daemon thread logging the progress line regularly
        )

    @synchronized("progress_lock")  # Synchronize the state update
    def set_workflow_state(
        self, workflow_state: str
    ) -> None:  # Update the overall workflow state banner
        """Set the overall workflow state text."""  # Method docstring
        application_logger.debug(
            "Workflow state: %s", workflow_state
        )  # Log the new state
        self.workflow_state = workflow_state  # Assign the new state

    @synchronized("progress_lock")  # Synchronize the total assignment
    def set_stage_total(
        self, stage_name: str, total_items: int
    ) -> None:  # Set the expected item count of a stage
        """Set the total number of items of a stage."""  # Method docstring
        application_logger.debug(
            "Stage total: [%s] %d item(s).", stage_name, total_items
        )  # Log the total
        self.stage_progress_map[stage_name].total_items = (
            total_items  # Store the total on the stage
        )

    @synchronized("progress_lock")  # Synchronize the item start recording
    def begin_stage_item(
        self, stage_name: str, item_label: str
    ) -> None:  # Mark an item as ongoing in memory and DB
        """Mark an item as ongoing."""  # Method docstring
        self.stage_progress_map[stage_name].ongoing_item_labels.add(
            item_label
        )  # Add to the ongoing set
        if sqlite_state_store is not None:  # Persist the ongoing status in SQLite
            sqlite_state_store.record_item_status(
                stage_name, item_label, "ongoing"
            )  # Update the DB row

    @synchronized("progress_lock")  # Synchronize the item completion recording
    def finish_stage_item(
        self,
        stage_name: str,
        outcome_label: str,
        item_label: str,
        attempt_count: int = 0,
        error_message: str = "",
    ) -> None:  # Mark an item completed, skipped, or failed in memory and SQLite
        """Record the final outcome ('completed', 'skipped', or 'failed') of an item."""  # Method docstring
        stage_entry = self.stage_progress_map[
            stage_name
        ]  # Look up the StageProgress record
        stage_entry.ongoing_item_labels.discard(
            item_label
        )  # Remove from the ongoing set
        if outcome_label == "completed":  # The item was newly exported from the server
            stage_entry.completed_count += 1  # Increment the completed counter
        elif (
            outcome_label == "skipped"
        ):  # The item was served from the DB or local disk
            stage_entry.skipped_count += 1  # Increment the skipped counter
        else:  # The item failed after all retries
            stage_entry.failed_count += 1  # Increment the failed counter
            stage_entry.failed_item_labels.append(
                item_label
            )  # Remember the failed label
        application_logger.debug(
            "Item finished: [%s] %s -> %s %s",
            stage_name,
            item_label,
            outcome_label,
            error_message,
        )  # Log the outcome
        if (
            sqlite_state_store is not None and item_label
        ):  # Persist the final item state in SQLite
            normalized_status = (
                outcome_label if outcome_label in ("completed", "skipped") else "failed"
            )  # Map unknown labels to failed
            sqlite_state_store.record_item_status(
                stage_name,
                item_label,
                normalized_status,
                attempt_count=attempt_count,
                error_message=error_message,
            )  # Upsert the status in SQLite

    @synchronized("progress_lock")  # Synchronize the failure sum
    def total_failed_count(
        self,
    ) -> int:  # Return the number of failed items across all stages
        """Return the total number of failed items."""  # Method docstring
        return sum(
            stage_entry.failed_count for stage_entry in self.stage_progress_map.values()
        )  # Sum the failures of every stage

    @synchronized("progress_lock")  # Synchronize the percentage calculation
    def compute_overall_percent(
        self,
    ) -> float:  # Compute the percentage of known work finished
        """Return the percentage of known work that is processed (failed items count as processed)."""  # Method docstring
        known_total_items = sum(
            stage_entry.total_items
            for stage_entry in self.stage_progress_map.values()
            if stage_entry.total_items is not None
        )  # Sum the totals of stages whose total is known
        if known_total_items == 0:  # Avoid division by zero
            return 0.0  # Zero percent
        finished_items = sum(
            stage_entry.successful_count + stage_entry.failed_count
            for stage_entry in self.stage_progress_map.values()
        )  # Processed items, failed ones included
        return 100.0 * finished_items / known_total_items  # Return the percentage

    @synchronized("progress_lock")  # Synchronize the estimate
    def estimate_remaining_seconds(
        self,
    ) -> float | None:  # Estimate remaining time from the current stage's speed
        """Estimate remaining seconds from this stage's own export speed, else from the whole run's speed."""  # Method docstring
        current_entry = self.stage_progress_map.get(
            self.current_stage_name
        )  # Progress of the running stage
        if (
            current_entry is not None
            and current_entry.completed_count > 0
            and self.current_stage_name in self.stage_start_times
        ):  # The stage has its own speed
            seconds_per_item = (
                time.monotonic() - self.stage_start_times[self.current_stage_name]
            ) / current_entry.completed_count  # Stage speed
        else:  # Fall back to the whole run
            newly_exported_count = sum(
                stage_entry.completed_count
                for stage_entry in self.stage_progress_map.values()
            )  # Items downloaded this run
            if newly_exported_count == 0:  # No speed known yet
                return None  # Unknown estimate
            seconds_per_item = (
                time.monotonic() - self.workflow_start_time
            ) / newly_exported_count  # Run speed
        remaining_items_count = sum(
            (stage_entry.pending_count or 0) + stage_entry.ongoing_count
            for stage_entry in self.stage_progress_map.values()
        )  # Pending plus active items
        return seconds_per_item * remaining_items_count  # Extrapolate

    @synchronized("progress_lock")  # Synchronize the line formatting
    def render_progress_line(
        self,
    ) -> str:  # Render the whole progress as one console line
        """Return one line: state, overall percent, per-stage counts and percents, ongoing items, speed, elapsed time, and the estimate."""  # Method docstring
        stage_parts: list[str] = []  # One short text per stage
        for stage_entry in self.stage_progress_map.values():  # Visit every stage
            processed_count = (
                stage_entry.successful_count + stage_entry.failed_count
            )  # Finished items of the stage
            if stage_entry.total_items is None:  # Total not known yet
                count_text = f"{processed_count}/?"  # Unknown total
            else:  # Known total
                stage_percent = (
                    100.0
                    if stage_entry.total_items == 0
                    else 100.0 * processed_count / stage_entry.total_items
                )  # Stage percentage
                count_text = f"{processed_count}/{stage_entry.total_items} ({stage_percent:.0f}%)"  # Count with percent
            marker_text = (
                "*" if stage_entry.stage_name == self.current_stage_name else ""
            )  # Mark the running stage
            failed_suffix = (
                f" [{stage_entry.failed_count} failed]"
                if stage_entry.failed_count
                else ""
            )  # Failures of this stage
            stage_parts.append(
                f"{marker_text}{stage_entry.stage_name} {count_text}{failed_suffix}"
            )  # Stage text
        total_processed = sum(
            stage_entry.successful_count + stage_entry.failed_count
            for stage_entry in self.stage_progress_map.values()
        )  # All processed items
        total_known = sum(
            stage_entry.total_items
            for stage_entry in self.stage_progress_map.values()
            if stage_entry.total_items is not None
        )  # All known totals
        ongoing_labels = sorted(
            label
            for stage_entry in self.stage_progress_map.values()
            for label in stage_entry.ongoing_item_labels
        )  # Items running now
        ongoing_text = ", ".join(label[:30] for label in ongoing_labels[:3]) + (
            " ..." if len(ongoing_labels) > 3 else ""
        )  # A few ongoing labels
        elapsed_seconds = time.monotonic() - self.workflow_start_time  # Elapsed runtime
        newly_exported_count = sum(
            stage_entry.completed_count
            for stage_entry in self.stage_progress_map.values()
        )  # Items downloaded this run
        speed_text = (
            f"{newly_exported_count / (elapsed_seconds / 60.0):.1f}/min"
            if elapsed_seconds > 0 and newly_exported_count
            else "n/a"
        )  # Download speed
        remaining_seconds = (
            self.estimate_remaining_seconds()
        )  # Estimated remaining seconds
        remaining_display = (
            "n/a"
            if remaining_seconds is None
            else format_duration_hms(remaining_seconds)
        )  # Estimate text
        ongoing_suffix = (
            f" ({ongoing_text})" if ongoing_text else ""
        )  # Ongoing labels in brackets
        return (  # Assemble the complete progress line
            f"PROGRESS [{self.workflow_state}] {self.compute_overall_percent():.1f}% ({total_processed}/{total_known}) | "  # State and overall percent
            + " ; ".join(stage_parts)  # Per-stage counts
            + f" | ongoing {len(ongoing_labels)}{ongoing_suffix}"  # Ongoing items
            + f", failed {self.total_failed_count()} | speed {speed_text}"  # Failures and speed
            + f" | elapsed {format_duration_hms(elapsed_seconds)}, est. remaining {remaining_display}"  # Timing
        )  # The complete progress line

    @synchronized("progress_lock")  # Synchronize the stage start
    def begin_stage(self, stage_name: str) -> None:  # Announce the start of a stage
        """Mark stage_name as the running stage and log a banner."""  # Method docstring
        stage_entry = self.stage_progress_map[stage_name]  # Progress of the stage
        self.current_stage_name = stage_name  # Remember the running stage
        self.stage_start_times[stage_name] = time.monotonic()  # Start the stage timer
        self.workflow_state = f"RUNNING: {stage_name}"  # Show the stage in the state
        application_logger.info(
            "===== STAGE START: %s | total %s | already finished %d =====",
            stage_name,
            "?" if stage_entry.total_items is None else stage_entry.total_items,
            stage_entry.successful_count,
        )  # Banner
        self.publish_progress()  # Show the progress line

    @synchronized("progress_lock")  # Synchronize the stage end
    def end_stage(self, stage_name: str) -> None:  # Announce the end of a stage
        """Log how the stage ended: counts, duration, and seconds per newly exported item."""  # Method docstring
        stage_entry = self.stage_progress_map[stage_name]  # Progress of the stage
        stage_seconds = time.monotonic() - self.stage_start_times.get(
            stage_name, time.monotonic()
        )  # Stage duration
        seconds_per_item = (
            f"{stage_seconds / stage_entry.completed_count:.1f}s"
            if stage_entry.completed_count
            else "n/a"
        )  # Average per new item
        application_logger.info(
            "===== STAGE END: %s | exported %d, skipped %d, failed %d of %s | took %s | %s per exported item =====",
            stage_name,
            stage_entry.completed_count,
            stage_entry.skipped_count,
            stage_entry.failed_count,
            "?" if stage_entry.total_items is None else stage_entry.total_items,
            format_duration_hms(stage_seconds),
            seconds_per_item,
        )  # Banner
        self.publish_progress()  # Show the progress line

    @synchronized("progress_lock")  # Synchronize the state restore
    def restore_running_state(
        self,
    ) -> None:  # Return to the running state after an outage
        """Set the state back to RUNNING, keeping the stage name."""  # Method docstring
        self.workflow_state = (
            f"RUNNING: {self.current_stage_name}"
            if self.current_stage_name
            else "RUNNING"
        )  # Restore the banner

    @synchronized("progress_lock")  # Synchronize the final summary
    def log_final_summary(self) -> None:  # Log one line per stage at the very end
        """Log the final counts of every stage."""  # Method docstring
        for stage_entry in self.stage_progress_map.values():  # Every stage
            application_logger.info(
                "FINAL [%s]: total %s, exported %d, skipped %d, failed %d.",
                stage_entry.stage_name,
                "?" if stage_entry.total_items is None else stage_entry.total_items,
                stage_entry.completed_count,
                stage_entry.skipped_count,
                stage_entry.failed_count,
            )  # One line per stage

    def publish_progress(self) -> None:  # Log the one-line progress report
        """Log the progress as a single line."""  # Method docstring
        application_logger.info(self.render_progress_line())  # Emit the line

    def start_periodic_reports(
        self, interval_seconds: float
    ) -> None:  # Start logging the progress line regularly
        """Log the progress line now and then every interval_seconds until stop_periodic_reports() is called."""  # Method docstring
        if self.report_thread is not None:  # Already running
            return  # Nothing to start
        self.report_stop_event = threading.Event()  # Event that stops the reporter
        self.report_thread = threading.Thread(
            target=self._periodic_report_loop,
            args=(self.report_stop_event, interval_seconds),
            name="progress-reporter",
            daemon=True,
        )  # Daemon thread so it can never keep the process alive
        self.report_thread.start()  # Start reporting

    def _periodic_report_loop(
        self, stop_event: threading.Event, interval_seconds: float
    ) -> None:  # Reporter thread body
        """Publish the progress line immediately and then once per interval until stop_event is set."""  # Method docstring
        self.publish_progress()  # First line right away
        while not stop_event.wait(interval_seconds):  # Sleep, waking early when stopped
            try:  # A logging problem must never kill the reporter
                self.publish_progress()  # Emit the line
            except Exception as report_error:  # noqa: BLE001 # Keep reporting
                application_logger.debug(
                    "Progress report failed: %s", report_error
                )  # Log the problem

    def stop_periodic_reports(self) -> None:  # Stop the periodic reporter
        """Stop the periodic progress reporter (safe to call when it is not running)."""  # Method docstring
        if self.report_stop_event is not None:  # The reporter was started
            self.report_stop_event.set()  # Wake the reporter thread
        if self.report_thread is not None:  # Wait for it briefly
            self.report_thread.join(timeout=5.0)  # Bounded join
        self.report_stop_event = None  # Forget the event
        self.report_thread = None  # Forget the thread

    @synchronized("progress_lock")  # Synchronize the failed item summary
    def log_failed_item_summary(
        self,
    ) -> None:  # Log which items failed, once at the end
        """Log the failed item labels of every stage (at most 50 per stage)."""  # Method docstring
        for stage_entry in self.stage_progress_map.values():  # Visit every stage
            if not stage_entry.failed_item_labels:  # Nothing failed here
                continue  # Next stage
            shown_labels = stage_entry.failed_item_labels[:50]  # Cap the list length
            more_suffix = (
                " ..." if len(stage_entry.failed_item_labels) > 50 else ""
            )  # Mark a cut list
            application_logger.warning(
                "Failed in %s (%d): %s%s",
                stage_entry.stage_name,
                len(stage_entry.failed_item_labels),
                ", ".join(shown_labels),
                more_suffix,
            )  # Log the failed labels


progress_tracker = ProgressTracker()  # Global ProgressTracker instance


# ------------------------------------------------------------------------------
# Script-defined settings
# ------------------------------------------------------------------------------
@dataclass(frozen=True)  # Immutable dataclass storing all runtime parameters
class AutomationSettings:  # Central configuration object passed through the workflow functions
    """Immutable container holding all script-defined configuration values."""  # Class docstring

    home_page_url: str  # Root URL of the DLA QPL portal
    published_report_option_value: str  # Option value of the Published QPL report
    supplier_report_option_value: (
        str  # Option value of the Suppliers by QPL Number report
    )
    qpl_header_pattern: str  # Regex matching the QPL number column header in Excel
    cage_report_option_value: (
        str  # Option value of the Manufacturer Designation by CAGE Code report
    )
    nsn_report_option_label: (
        str  # Visible dropdown text of the Government Designation by NSN report
    )
    designation_report_option_label: (
        str  # Visible dropdown text of the Manufacturers by Govt Designation report
    )
    cage_label_pattern: str  # Regex matching CAGE code label cells in Excel
    record_count_label_pattern: (
        str  # Regex matching Total Record Count label cells in Excel
    )
    cage_code_pattern: str  # Regex validating 5-character alphanumeric CAGE codes
    max_qpl_choices_per_cage_code: int  # Cap on QPL options processed per CAGE code
    output_directory: Path  # Folder storing .xlsx, .pdf, and qpl_exporter.sqlite
    date_stamp: str  # Optional date suffix appended to export file names
    navigation_timeout_milliseconds: int  # Page navigation timeout in milliseconds
    element_timeout_milliseconds: int  # Element visibility timeout in milliseconds
    report_render_timeout_milliseconds: (
        int  # ReportViewer rendering timeout in milliseconds
    )
    export_timeout_milliseconds: (
        int  # Export request and download timeout in milliseconds
    )
    export_menu_attempts: int  # Maximum clicks to open the ReportViewer Export dropdown
    export_menu_attempt_timeout_milliseconds: (
        int  # Wait per attempt for the export menu link
    )
    headless: bool  # Whether Chromium runs headless
    browser_launch_timeout_milliseconds: int  # Chromium launch timeout in milliseconds
    proxy_server: str  # Optional HTTP or HTTPS proxy URL
    connectivity_probe_timeout_seconds: (
        int  # Timeout of HTTP and TCP connectivity checks
    )
    max_item_attempts: int  # Maximum attempts per item before it is marked failed
    retry_backoff_base_seconds: float  # Initial exponential backoff delay in seconds
    retry_backoff_cap_seconds: float  # Maximum backoff delay between retries in seconds
    max_item_seconds: int  # Per-item time budget in seconds for Stages 1 and 2
    cage_code_max_seconds: int  # Per-CAGE-code time budget in seconds for Stage 3
    delay_between_items_min_seconds: (
        float  # Minimum polite pause between items per worker
    )
    delay_between_items_max_seconds: (
        float  # Maximum polite pause between items per worker
    )
    outage_poll_initial_seconds: int  # Initial polling interval during a network outage
    outage_poll_cap_seconds: int  # Maximum polling interval during a network outage
    max_outage_wait_seconds: (
        int  # Maximum total time to wait for the network to recover
    )
    outage_recovery_confirmations: (
        int  # Consecutive healthy probes required to resume after an outage
    )
    min_free_disk_megabytes: int  # Minimum required free disk space in megabytes
    console_log_level: str  # Logging verbosity level for the console
    progress_report_interval_seconds: (
        int  # Seconds between the periodic one-line progress reports
    )
    check_pdf_end_marker: bool  # Whether to verify the trailing %%EOF marker in PDFs
    file_load_timeout_seconds: (
        float  # Timeout of local file read and validation operations
    )
    file_load_max_attempts: (
        int  # Maximum attempts of local file read and validation operations
    )
    file_load_retry_delay_seconds: float  # Pause between local file retry attempts
    max_concurrent_workers: int  # Maximum parallel worker threads (1 to 10)
    worker_start_stagger_seconds: float  # Stagger delay between starting worker threads


def build_automation_settings() -> AutomationSettings:  # Construct the default settings
    """Return the script-defined settings."""  # Function docstring
    return AutomationSettings(  # Instantiate the immutable settings
        home_page_url="https://qpldocs.dla.mil/",  # DLA QPL portal URL
        published_report_option_value="ReportPublishedQDS.rdlc",  # Option value of the Published QPL report
        supplier_report_option_value="ReportManufacturersByQpl.rdlc",  # Option value of the Suppliers by QPL report
        qpl_header_pattern=r"QPL\s*(number|no\.?|num|#)?\s*:?",  # Header regex of the QPL column
        cage_report_option_value="ReportMfgPartsByCageCode.rdlc",  # Option value of the CAGE report
        nsn_report_option_label=NSN_REPORT_LABEL,  # Visible dropdown text of the NSN report (its internal value is not needed)
        designation_report_option_label=DESIGNATION_REPORT_LABEL,  # Visible dropdown text of the designation report
        cage_label_pattern=r"(CAGE|Cage)\s*code\s*:?",  # Cell label regex of the CAGE code
        record_count_label_pattern=r"Total\s+Record\s+Count\s*:?",  # Cell label regex of the record count
        cage_code_pattern=r"[A-Z0-9]{5}",  # 5-character alphanumeric CAGE format
        max_qpl_choices_per_cage_code=200,  # Maximum QPL options per CAGE code
        output_directory=Path(__file__).resolve().parent
        / "downloads",  # Downloads folder next to the script
        date_stamp="",  # Empty date stamp for deterministic resume file names
        navigation_timeout_milliseconds=30_000,  # 30 second navigation timeout
        element_timeout_milliseconds=30_000,  # 30 second element visibility timeout
        report_render_timeout_milliseconds=30_000,  # 30 second ReportViewer render timeout
        export_timeout_milliseconds=30_000,  # 30 second export download timeout
        export_menu_attempts=3,  # 3 attempts to open the Export menu
        export_menu_attempt_timeout_milliseconds=5_000,  # 5 second wait per Export menu click
        headless=RUN_CHROME_HEADLESS,  # Headless setting (edit RUN_CHROME_HEADLESS at the top of the file)
        browser_launch_timeout_milliseconds=30_000,  # 30 second Chromium launch timeout
        proxy_server="",  # No proxy by default
        connectivity_probe_timeout_seconds=15,  # 15 second connectivity probe timeout
        max_item_attempts=3,  # Up to 3 attempts per item
        retry_backoff_base_seconds=2.0,  # 2 second initial retry backoff
        retry_backoff_cap_seconds=10.0,  # 10 second maximum retry backoff
        max_item_seconds=90,  # 90 second cap per QPL item
        cage_code_max_seconds=1800,  # 30 minute cap per CAGE code (may span several QPLs)
        delay_between_items_min_seconds=0.5,  # 0.5 second minimum pause between items
        delay_between_items_max_seconds=2.0,  # 2 second maximum pause between items
        outage_poll_initial_seconds=15,  # 15 second initial outage poll interval
        outage_poll_cap_seconds=300,  # 5 minute maximum outage poll interval
        max_outage_wait_seconds=6 * 3600,  # 6 hour maximum outage wait
        outage_recovery_confirmations=2,  # 2 consecutive healthy checks required
        min_free_disk_megabytes=500,  # Require at least 500 MB of free space
        console_log_level="DEBUG",  # Everything is logged to the console at DEBUG level
        progress_report_interval_seconds=10,  # One progress line every 10 seconds
        check_pdf_end_marker=True,  # Verify the %%EOF marker of PDFs
        file_load_timeout_seconds=FILE_LOAD_TIMEOUT_SECONDS,  # Local file load timeout
        file_load_max_attempts=FILE_LOAD_MAX_ATTEMPTS,  # Local file load attempts
        file_load_retry_delay_seconds=2.0,  # 2 second retry delay for local file input/output
        max_concurrent_workers=max(
            1, min(MAX_CONCURRENT_WORKERS, 10)
        ),  # Parallel browsers (edit MAX_CONCURRENT_WORKERS at the top)
        worker_start_stagger_seconds=0.5,  # 0.5 second stagger between worker launches
    )  # End of the settings instance


def configure_console_logging(
    settings: AutomationSettings,
) -> None:  # Set up stdout-only logging (no log files)
    """Configure console-only logging to stdout, honoring settings.console_log_level, with thread names."""  # Function docstring
    logging.raiseExceptions = (
        False  # Prevent logging handler errors from crashing workers
    )
    log_level = getattr(
        logging, settings.console_log_level.upper(), logging.DEBUG
    )  # Resolve the numeric log level
    log_formatter = logging.Formatter(
        "%(asctime)s - %(levelname)s - [%(threadName)s] - %(message)s",
        "%Y-%m-%d %H:%M:%S",
    )  # Timestamp, level, and thread formatter
    stdout_handler = logging.StreamHandler(
        sys.stdout
    )  # Stream logs exclusively to stdout
    stdout_handler.setFormatter(log_formatter)  # Attach the formatter to the handler
    stdout_handler.setLevel(log_level)  # Set the handler level
    application_logger.setLevel(log_level)  # Set the logger level
    application_logger.handlers.clear()  # Remove any existing handlers
    application_logger.addHandler(stdout_handler)  # Attach the stdout handler
    application_logger.propagate = False  # Do not duplicate messages on the root logger
    root_logger = (
        logging.getLogger()
    )  # Third-party libraries (Playwright, openpyxl) log through the root logger
    root_logger.handlers.clear()  # Remove any existing root handlers
    root_logger.addHandler(
        stdout_handler
    )  # Send third-party logs to the same stdout handler
    root_logger.setLevel(log_level)  # Show everything at DEBUG level
    application_logger.debug(
        "Console logging initialized (level=%s).", settings.console_log_level
    )  # Confirm the initialization
    application_logger.debug(
        "Settings: %s", settings
    )  # Log every setting value for traceability


# ------------------------------------------------------------------------------
# File validation and .xlsx indexing (DB first, then local file, then save to DB)
# ------------------------------------------------------------------------------
def run_file_loader_with_retry(
    operation_description: str,
    loader_callable: Callable[[], object],
    timeout_seconds: float = FILE_LOAD_TIMEOUT_SECONDS,
    max_attempts: int = FILE_LOAD_MAX_ATTEMPTS,
    retry_delay_seconds: float = 2.0,
) -> object:  # Run a local file operation with a per-attempt timeout and retries
    """Run loader_callable up to max_attempts times, giving each attempt timeout_seconds."""  # Function docstring
    most_recent_error: Exception | None = (
        None  # Last exception, kept for the final error message
    )
    for attempt_index in range(
        1, max_attempts + 1
    ):  # Loop over attempt numbers 1..max_attempts
        application_logger.debug(
            "Loading %s (attempt %d/%d).",
            operation_description,
            attempt_index,
            max_attempts,
        )  # Log the attempt
        single_thread_executor = ThreadPoolExecutor(
            max_workers=1, thread_name_prefix="file-loader"
        )  # Executor enforcing the timeout
        try:  # Submit the callable and wait up to the timeout
            return single_thread_executor.submit(loader_callable).result(
                timeout=timeout_seconds
            )  # Run and await the result
        except FutureTimeoutError as timeout_exception:  # A hung local disk read
            most_recent_error = ReportAutomationError(
                f"Timed out after {timeout_seconds:.0f}s loading {operation_description} (attempt {attempt_index}/{max_attempts})."
            )  # Wrap the timeout
            most_recent_error.__cause__ = (
                timeout_exception  # Preserve the exception chain
            )
            application_logger.warning(
                "%s", most_recent_error
            )  # Log the timeout warning
        except FILE_ERRORS as file_error:  # A corrupt or unreadable local file
            most_recent_error = file_error  # Record the latest file error
            application_logger.warning(
                "Failed loading %s (attempt %d/%d): %s",
                operation_description,
                attempt_index,
                max_attempts,
                file_error,
            )  # Log the failure
        finally:  # Always tear down the temporary executor without blocking
            single_thread_executor.shutdown(
                wait=False, cancel_futures=True
            )  # Release the executor resources
        if (
            attempt_index < max_attempts
        ):  # Pause before the next attempt when retries remain
            time.sleep(retry_delay_seconds)  # Wait between attempts
    raise ReportAutomationError(
        f"Failed loading {operation_description} after {max_attempts} attempt(s): {most_recent_error}"
    ) from most_recent_error  # Raise the final error after all attempts


def validate_pdf_document(
    pdf_file_path: Path, check_eof_marker: bool = True
) -> None:  # Verify the structure of a local PDF
    """Validate that a PDF exists, is non-empty, starts with %PDF, and optionally ends with %%EOF."""  # Function docstring
    if not pdf_file_path.exists():  # Ensure the file exists
        raise ReportAutomationError(
            f"PDF file not found: {pdf_file_path}"
        )  # Missing file error
    file_byte_size = pdf_file_path.stat().st_size  # Query the size in bytes
    if file_byte_size <= 0:  # Reject empty files
        raise ReportAutomationError(
            f"PDF file is empty (0 bytes): {pdf_file_path}"
        )  # Empty file error
    with pdf_file_path.open(
        "rb"
    ) as pdf_binary_stream:  # Open the PDF in binary read mode
        leading_header = pdf_binary_stream.read(
            len(PDF_EXPORT_FORMAT.file_signature)
        )  # Read the first 4 bytes
        if (
            leading_header != PDF_EXPORT_FORMAT.file_signature
        ):  # Verify the '%PDF' signature
            raise ReportAutomationError(
                f"PDF file has unexpected header {leading_header!r}: {pdf_file_path}"
            )  # Header error
        if check_eof_marker:  # Optionally check the trailer for the %%EOF marker
            pdf_binary_stream.seek(
                max(file_byte_size - 2048, 0)
            )  # Seek to the final 2 KB
            if (
                b"%%EOF" not in pdf_binary_stream.read()
            ):  # Confirm %%EOF exists near the end
                raise ReportAutomationError(
                    f"PDF file missing %%EOF marker: {pdf_file_path}"
                )  # Truncated PDF error
    application_logger.debug(
        "PDF validated: %s (%d bytes).", pdf_file_path.name, file_byte_size
    )  # Log the success


def find_export_file_problem(
    export_file_path: Path, export_format: ExportFormat, settings: AutomationSettings
) -> (
    str | None
):  # Check the DB first; if absent validate the local file and persist the result
    """Return None when the file is valid, or an error description when it is missing or invalid."""  # Function docstring
    if (
        sqlite_state_store is not None
        and sqlite_state_store.is_file_recorded_valid_in_db(export_file_path)
    ):  # Step 1: DB lookup
        return None  # The file is already verified in the DB

    if not export_file_path.exists():  # Step 2a: Check the local disk
        problem_message = f"{export_format.menu_label} file was not saved: {export_file_path}"  # Missing-file message
        application_logger.debug(
            "Local file missing: %s", export_file_path.name
        )  # Log the missing file
        if sqlite_state_store is not None:  # Record the missing status in the DB
            sqlite_state_store.record_exported_file(
                export_file_path, export_format.menu_label, "missing", problem_message
            )  # Upsert
        return (
            problem_message  # Tell the caller the file must be fetched from the server
        )

    def verify_file_integrity() -> (
        None
    ):  # Step 2b: Validate the local file contents and structure
        if export_file_path.stat().st_size <= 0:  # Reject a zero-byte file
            raise ReportAutomationError(
                f"{export_format.menu_label} file is empty (0 bytes): {export_file_path}"
            )  # Empty error
        with export_file_path.open(
            "rb"
        ) as binary_file_handle:  # Open the file to inspect the magic bytes
            actual_header_bytes = binary_file_handle.read(
                len(export_format.file_signature)
            )  # Read the signature bytes
        if (
            actual_header_bytes != export_format.file_signature
        ):  # Compare the magic bytes
            raise ReportAutomationError(
                f"{export_format.menu_label} file has unexpected header {actual_header_bytes!r}: {export_file_path}"
            )  # Header mismatch error
        if (
            export_format.file_extension == ".xlsx"
        ):  # Excel-specific archive and sheet validation
            if not is_zipfile(export_file_path):  # Verify the OOXML ZIP container
                raise ReportAutomationError(
                    f"XLSX file is not a valid ZIP archive: {export_file_path}"
                )  # Invalid ZIP error
            workbook = load_workbook(
                export_file_path, read_only=True, data_only=True
            )  # Open the workbook read-only
            try:  # Access the sheet names to ensure the XML parses cleanly
                _ = workbook.sheetnames  # Force the sheet metadata load
            finally:  # Always close the workbook handle
                workbook.close()  # Release the file descriptor
        elif export_format.file_extension == ".pdf":  # PDF-specific validation
            validate_pdf_document(
                export_file_path, check_eof_marker=settings.check_pdf_end_marker
            )  # Check header and %%EOF

    try:  # Run the integrity check with timeout and retries
        run_file_loader_with_retry(
            f"{export_format.menu_label} file {export_file_path.name}",
            verify_file_integrity,
            timeout_seconds=settings.file_load_timeout_seconds,
            max_attempts=settings.file_load_max_attempts,
            retry_delay_seconds=settings.file_load_retry_delay_seconds,
        )  # Run the bounded validation
    except FILE_ERRORS as validation_error:  # A corrupt local file
        error_text = str(validation_error)  # Convert the exception to text
        application_logger.debug(
            "Local %s file invalid (%s): %s",
            export_format.menu_label,
            error_text,
            export_file_path.name,
        )  # Log
        if sqlite_state_store is not None:  # Persist the failed validation in the DB
            sqlite_state_store.record_exported_file(
                export_file_path,
                export_format.menu_label,
                "failed",
                error_message=error_text,
            )  # Upsert the failed record
        return (
            error_text  # Return the problem so the caller re-downloads from the server
        )
    if (
        sqlite_state_store is not None
    ):  # Persist the valid status so future checks hit the DB directly
        sqlite_state_store.record_exported_file(
            export_file_path, export_format.menu_label, "valid"
        )  # Upsert the valid record
    return None  # The file is valid


def validate_downloaded_export(
    export_file_path: Path, export_format: ExportFormat, settings: AutomationSettings
) -> None:  # Validate a fresh download
    """Validate a newly downloaded export file or raise ReportAutomationError."""  # Function docstring
    detected_problem = find_export_file_problem(
        export_file_path, export_format, settings
    )  # Validate and record the result
    if detected_problem is not None:  # Raise when any defect was detected
        raise ReportAutomationError(detected_problem)  # Raise the automation error


def build_export_file_path(
    settings: AutomationSettings, file_base_name: str, export_format: ExportFormat
) -> Path:  # Build a full export path
    """Return the full destination path for file_base_name and export_format."""  # Function docstring
    return (
        settings.output_directory / f"{file_base_name}{export_format.file_extension}"
    )  # Folder, stem, and extension


def are_all_formats_saved(
    settings: AutomationSettings,
    file_base_name: str,
    required_formats: tuple[ExportFormat, ...] = EXPORT_FORMATS,
) -> bool:  # Check the DB and disk for the given formats
    """Return True when every required format of file_base_name is valid (DB first, then local disk parse)."""  # Function docstring
    return all(  # Require every format to pass validation
        find_export_file_problem(
            build_export_file_path(settings, file_base_name, export_format),
            export_format,
            settings,
        )
        is None
        for export_format in required_formats  # Check each required format
    )  # End of the all() check


def are_all_formats_recorded_in_db(
    settings: AutomationSettings,
    file_base_name: str,
    required_formats: tuple[ExportFormat, ...] = EXPORT_FORMATS,
) -> bool:  # DB-only check that the given formats are recorded valid
    """Return True when the DB alone confirms every required format for file_base_name (no parsing, no browser)."""  # Function docstring
    if sqlite_state_store is None:  # Without a DB nothing can be confirmed
        return False  # Treat as not recorded
    return all(  # Require every format to be recorded valid with a matching size
        sqlite_state_store.is_file_recorded_valid_in_db(
            build_export_file_path(settings, file_base_name, export_format)
        )
        for export_format in required_formats  # Check each required format
    )  # End of the all() check


def are_cage_exports_complete_in_index(
    token_index: dict[str, list[Path]], target_cage_code: str, qpl_labels: list[str]
) -> bool:  # Index check
    """Return True when every label in qpl_labels has a valid file for every required format in token_index."""  # Function docstring
    cage_token = sanitize_filename_segment(
        target_cage_code
    ).upper()  # Sanitized CAGE token as used in file names
    candidate_paths = [
        candidate_path
        for candidate_path in token_index.get(cage_token, [])
        if candidate_path.exists()
    ]  # Valid files on disk
    for qpl_label in qpl_labels:  # Check each QPL option of this CAGE code
        found_extensions = {  # Extensions found for this exact CAGE code and QPL
            candidate_path.suffix.lower()
            for candidate_path in candidate_paths
            if is_cage_report_stem_match(
                candidate_path.stem, target_cage_code, qpl_label
            )
        }  # End of the extension set
        if not all(
            export_format.file_extension in found_extensions
            for export_format in REQUIRED_FORMATS_TO_SKIP_SERVER
        ):  # Missing a format
            return False  # A server fetch is needed
    return True  # Everything is already in the DB (also true when there are no QPL options)


def register_local_exports_in_db(
    settings: AutomationSettings,
) -> int:  # Validate local exports once and record them in SQLite
    """Validate local .xlsx/.pdf files the DB does not yet record as valid; return how many are now recorded valid."""  # Function docstring
    if (
        sqlite_state_store is None or not settings.output_directory.exists()
    ):  # Need both the DB and the output folder
        return 0  # Nothing to register
    unrecorded_files: list[tuple[Path, ExportFormat]] = (
        [  # Local files the DB cannot yet confirm
            (file_path, export_format)
            for export_format in EXPORT_FORMATS  # Excel and PDF formats
            for file_path in sorted(
                settings.output_directory.glob(f"*{export_format.file_extension}")
            )  # Local files of this format
            if not sqlite_state_store.is_file_recorded_valid_in_db(
                file_path
            )  # Skip files already recorded valid
        ]
    )  # End of unrecorded_files
    if not unrecorded_files:  # Everything local is already known to the DB
        application_logger.debug(
            "All local export files are already recorded in SQLite."
        )  # Log the result
        return 0  # No validation needed
    application_logger.info(
        "Validating %d local export file(s) not yet recorded in SQLite.",
        len(unrecorded_files),
    )  # Explain the startup work
    newly_valid_count = 0  # Files that passed validation and were recorded
    with ThreadPoolExecutor(
        max_workers=max(1, min(settings.max_concurrent_workers, len(unrecorded_files))),
        thread_name_prefix="file-check",
    ) as validation_pool:  # Validate files in parallel; each result is written to SQLite by find_export_file_problem
        validation_futures = [
            validation_pool.submit(
                find_export_file_problem, file_path, export_format, settings
            )
            for file_path, export_format in unrecorded_files
        ]  # One validation job per file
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
                )  # Report the error
    application_logger.debug(
        "Local exports newly recorded as valid: %d.", newly_valid_count
    )  # Log the total
    return newly_valid_count  # Number of files newly recorded as valid


# ------------------------------------------------------------------------------
# Government Designation and NSN extraction from Manufacturer_Designation_by_CAGE_Code_*.xlsx
# ------------------------------------------------------------------------------
DESIGNATION_HEADER_REGEX = re.compile(
    r"^\s*(?:govt|gov't|gov|government)\b[\s.]*(?:part\s*)?desig(?:nation)?\b\.?",
    re.IGNORECASE,
)  # Header or label such as "Govt Designation" or "Government Part Designation"
NSN_HEADER_REGEX = re.compile(
    r"^\s*(?:nsn|national\s+stock\s+n(?:umber|o)\b)", re.IGNORECASE
)  # Header or label such as "NSN"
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
)  # "Total Record Count:" line
FOOTER_ROW_REGEX = re.compile(
    r"^\s*(?:total|record\s+count|page\s+\d|report\s+(?:generated|run))", re.IGNORECASE
)  # Footer text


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
    remainder_text = cell_text[
        header_match.end() :
    ].strip()  # Text after the header words
    if re.fullmatch(
        r"\(?s\)?", remainder_text, re.IGNORECASE
    ):  # "Designation(s)" still counts as a bare header
        return ""  # Bare header
    if remainder_text.startswith(":"):  # "Label: value"
        return remainder_text[1:].strip()  # Return the value after the colon
    return (
        "" if not remainder_text else None
    )  # Extra words mean it is a different column


def is_bare_header(
    cell_text: str, header_regex: re.Pattern[str]
) -> bool:  # Recognize a table column header
    """Return True when cell_text is just the column header, e.g. 'Govt Designation' (a 'Label:' cell is not a header)."""  # Function docstring
    return (
        read_label_value(cell_text, header_regex) == "" and ":" not in cell_text
    )  # Header words only


def split_nsn_cell(
    nsn_cell: str,
) -> list[str]:  # Turn an NSN cell into its original NSN strings
    """Return every NSN written in nsn_cell as it appears, or the whole trimmed text when it has no NSN pattern."""  # Function docstring
    found_values = [
        nsn_match.group(0) for nsn_match in NSN_VALUE_REGEX.finditer(nsn_cell)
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


def extract_designation_nsn_entries_legacy(
    sheet_rows: list[tuple[str, ...]],
) -> tuple[list[DesignationEntry], bool]:  # Parse one worksheet
    """Read Government Designation and NSN pairs from a table layout, or from 'Label: value' cells as a fallback."""  # Function docstring
    entries: list[DesignationEntry] = []  # Collected entries
    header_rows: list[tuple[int, list[int], list[int]]] = (
        []
    )  # (row index, designation columns, NSN columns)
    for row_index, row_values in enumerate(sheet_rows):  # Look for header rows
        designation_columns = [
            column_index
            for column_index, cell_text in enumerate(row_values)
            if is_bare_header(cell_text, DESIGNATION_HEADER_REGEX)
        ]  # Columns whose cell is a bare designation header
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
            )  # Next header closes the block
            current_designation = (
                ""  # Designation carried forward for continuation rows
            )
            for row_index in range(
                header_index + 1, block_end
            ):  # Data rows of this block
                row_values = sheet_rows[row_index]  # Cells of this row
                designation_cell = next(
                    (
                        row_values[column_index]
                        for column_index in designation_columns
                        if column_index < len(row_values)
                        and row_values[column_index].strip()
                    ),
                    "",
                )  # First non-empty designation cell
                nsn_cell = next(
                    (
                        row_values[column_index]
                        for column_index in nsn_columns
                        if column_index < len(row_values)
                        and row_values[column_index].strip()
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
        return entries, True  # The header layout was handled
    pending_designation: tuple[str, int, str] | None = (
        None  # (designation, row number, cell text) awaiting its NSNs
    )
    pending_nsns: list[tuple[str, str]] = (
        []
    )  # (NSN, NSN cell text) found after that designation

    def flush_pending_designation() -> (
        None
    ):  # Turn the pending designation into entries
        if pending_designation is None:  # Nothing pending
            return  # Done
        designation_text, designation_row, designation_cell_text = (
            pending_designation  # Unpack the pending designation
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
                )  # Record
        else:  # A designation without NSN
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
                flush_pending_designation()  # Close the previous designation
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
    flush_pending_designation()  # Close the last designation
    return entries, found_label  # Entries and whether labels existed


def locate_designation_header_rows(
    sheet_rows: list[tuple[str, ...]],
) -> list[
    tuple[int, list[int], list[int]]
]:  # Find every table header row of a worksheet
    """Return (row index, designation columns, NSN columns) for each header row that has a bare Govt Designation header."""  # Function docstring
    header_rows: list[tuple[int, list[int], list[int]]] = []  # Collected header blocks
    for row_index, row_values in enumerate(sheet_rows):  # Visit every row
        designation_columns = [  # Columns holding a bare designation header
            column_index  # The column number of a matching header cell
            for column_index, cell_text in enumerate(
                row_values
            )  # Visit every cell of the row
            if is_bare_header(
                cell_text, DESIGNATION_HEADER_REGEX
            )  # Keep only designation headers
        ]  # End of the designation column list
        if not designation_columns:  # Not a header row
            continue  # Next row
        nsn_columns: list[int] = []  # NSN header columns of this block
        for nearby_index in (
            row_index,
            row_index - 1,
            row_index + 1,
        ):  # Same row first, then the rows around it
            if 0 <= nearby_index < len(sheet_rows):  # Stay inside the sheet
                nsn_columns = [  # Bare NSN headers of the nearby row
                    column_index  # The column number of a matching header cell
                    for column_index, cell_text in enumerate(
                        sheet_rows[nearby_index]
                    )  # Visit every cell of the nearby row
                    if is_bare_header(
                        cell_text, NSN_HEADER_REGEX
                    )  # Keep only NSN headers
                ]  # End of the NSN column list
            if nsn_columns:  # Found them
                break  # Stop looking
        header_rows.append(
            (row_index, designation_columns, nsn_columns)
        )  # Remember this header block
    return header_rows  # Return every header block


def find_cell_near_column(
    row_values: tuple[str, ...],
    header_column: int,
    other_header_columns: set[int],
    maximum_column_drift: int,
    rejected_value_regex: re.Pattern[str] | None = None,
) -> str:  # Read a data cell that may sit a few columns away from its header
    """Return the cell under header_column, or the closest non-empty cell within maximum_column_drift columns."""  # Function docstring
    candidate_columns = [header_column]  # The exact column is always tried first
    for drift_offset in range(
        1, maximum_column_drift + 1
    ):  # Then columns further and further away
        candidate_columns.extend(
            [header_column + drift_offset, header_column - drift_offset]
        )  # Right then left
    for candidate_column in candidate_columns:  # Try each candidate column in order
        if candidate_column < 0 or candidate_column >= len(
            row_values
        ):  # Outside the row
            continue  # Next candidate
        if (
            candidate_column != header_column
            and candidate_column in other_header_columns
        ):  # Column belongs to another header
            continue  # Never steal another header's cell
        cell_text = row_values[candidate_column].strip()  # Trimmed candidate text
        if not cell_text:  # Empty cell
            continue  # Next candidate
        if rejected_value_regex is not None and rejected_value_regex.fullmatch(
            cell_text
        ):  # Value of the wrong kind
            continue  # Next candidate
        return row_values[candidate_column]  # Found the cell
    return ""  # Nothing found near the header


def extract_table_layout_entries(
    sheet_rows: list[tuple[str, ...]],
    header_rows: list[tuple[int, list[int], list[int]]],
    column_drift: int,
) -> list[
    DesignationEntry
]:  # Parse every header block of a worksheet with a given column tolerance
    """Read designation/NSN pairs under each header block, allowing data cells to sit column_drift columns away."""  # Function docstring
    entries: list[DesignationEntry] = []  # Collected entries
    for block_number, (header_index, designation_columns, nsn_columns) in enumerate(
        header_rows
    ):  # Each header block
        block_end = (
            header_rows[block_number + 1][0]
            if block_number + 1 < len(header_rows)
            else len(sheet_rows)
        )  # Next header closes the block
        header_column_set = set(designation_columns) | set(
            nsn_columns
        )  # Every header column of the block
        current_designation = ""  # Designation carried forward to continuation rows
        for row_index in range(header_index + 1, block_end):  # Data rows of this block
            row_values = sheet_rows[row_index]  # Cells of this row
            designation_cell = ""  # Designation cell of this row
            for (
                designation_column
            ) in designation_columns:  # Try each designation header column
                designation_cell = find_cell_near_column(
                    row_values,
                    designation_column,
                    header_column_set - {designation_column},
                    column_drift,
                    NSN_VALUE_REGEX,
                )  # Never accept an NSN as a designation
                if designation_cell.strip():  # Found one
                    break  # Stop searching
            nsn_cell = ""  # NSN cell of this row
            for nsn_column in nsn_columns:  # Try each NSN header column
                nsn_cell = find_cell_near_column(
                    row_values,
                    nsn_column,
                    header_column_set - {nsn_column},
                    column_drift,
                )  # Nearest NSN cell
                if nsn_cell.strip():  # Found one
                    break  # Stop searching
            if not NSN_VALUE_REGEX.search(
                nsn_cell
            ):  # The header-based NSN cell holds no real NSN
                pattern_cell = next(
                    (
                        cell_text
                        for cell_text in row_values
                        if NSN_VALUE_REGEX.search(cell_text)
                        and cell_text != designation_cell
                    ),
                    "",
                )  # An NSN is recognisable by its pattern alone
                if pattern_cell:  # Found an NSN somewhere in the row
                    nsn_cell = pattern_cell  # Use it
            if nsn_cell and is_bare_header(
                nsn_cell, NSN_HEADER_REGEX
            ):  # A repeated NSN header line is not data
                continue  # Skip it
            if designation_cell and FOOTER_ROW_REGEX.match(
                designation_cell
            ):  # Footer or total line
                continue  # Skip it
            if designation_cell.strip():  # A designation starts (or restarts) the group
                current_designation = (
                    designation_cell.strip()
                )  # Preserve the original text, trimmed
            elif not (
                nsn_cell and current_designation
            ):  # Nothing that can attach to a designation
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
    return entries  # Every entry of the worksheet


def extract_designation_nsn_entries(
    sheet_rows: list[tuple[str, ...]],
) -> tuple[
    list[DesignationEntry], bool
]:  # Parse one worksheet, tolerating shifted data columns
    """Parse designation/NSN pairs; try exact columns first, then allow 1 and 2 columns of drift, then the label layout."""  # Function docstring
    header_rows = locate_designation_header_rows(sheet_rows)  # Find the table headers
    if not header_rows:  # No table layout
        return extract_designation_nsn_entries_legacy(
            sheet_rows
        )  # Use the 'Label: value' parser
    for column_drift in (0, 1, 2):  # Exact columns first, then growing tolerance
        table_entries = extract_table_layout_entries(
            sheet_rows, header_rows, column_drift
        )  # Parse with this tolerance
        if table_entries:  # Something was found
            if column_drift:  # Only report when drift was needed
                application_logger.warning(
                    "Designation columns were offset from their headers; parsed with a drift of %d column(s).",
                    column_drift,
                )  # Explain
            return table_entries, True  # Done
    application_logger.warning(
        "Designation header found at row(s) %s but no data rows could be read.",
        [header_row[0] + 1 for header_row in header_rows],
    )  # Explain the empty result
    return [], True  # Headers existed, rows did not


def log_sheet_sample_rows(
    file_name: str, named_sheets: list[tuple[str, list[tuple[str, ...]]]]
) -> None:  # Show what a workbook really contains when nothing could be parsed
    """Log the first non-empty rows of every worksheet, with column numbers, so the layout can be seen."""  # Function docstring
    for sheet_name, sheet_rows in named_sheets:  # Every worksheet
        application_logger.warning(
            "SAMPLE of %s, sheet %r (%d row(s)):",
            file_name,
            sheet_name,
            len(sheet_rows),
        )  # Heading
        shown_row_count = 0  # Rows shown so far
        for row_number, row_values in enumerate(sheet_rows, start=1):  # Every row
            non_empty_cells = [
                (column_index, cell_text)
                for column_index, cell_text in enumerate(row_values)
                if cell_text
            ]  # Non-empty cells with their column numbers
            if not non_empty_cells:  # Blank row
                continue  # Skip it
            application_logger.warning(
                "  row %d: %s",
                row_number,
                " | ".join(
                    f"[{column_index}]{cell_text[:40]}"
                    for column_index, cell_text in non_empty_cells
                ),
            )  # Show the cells
            shown_row_count += 1  # Count the shown row
            if shown_row_count >= MAX_DIAGNOSTIC_ITEMS:  # Enough shown
                break  # Next worksheet


def read_report_context(
    sheet_rows: list[tuple[str, ...]],
) -> tuple[str, str, int | None]:  # Read CAGE code, QPL, and record count
    """Return (CAGE code, QPL, Total Record Count) written in the first rows of a CAGE report worksheet."""  # Function docstring
    cage_code = ""  # CAGE code found in the sheet
    qpl_number = ""  # QPL found in the sheet
    reported_count: int | None = None  # Total Record Count printed by the report
    for row_values in sheet_rows[:30]:  # The report header block sits at the top
        for column_index, cell_text in enumerate(row_values):  # Each cell of the row
            cage_match = CAGE_CONTEXT_REGEX.match(cell_text)  # "CAGE Code: xxxxx"?
            if cage_match and not cage_code:  # The first one wins
                cage_code = cage_match.group(1)  # Keep the CAGE code as written
            qpl_match = QPL_CONTEXT_REGEX.match(cell_text)  # "QPL: xxxxx"?
            if qpl_match and not qpl_number:  # The first one wins
                qpl_number = qpl_match.group(1)  # Keep the QPL as written
            count_match = RECORD_COUNT_REGEX.match(
                cell_text
            )  # "Total Record Count: n"?
            if count_match and reported_count is None:  # The first one wins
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
) -> tuple[str, str]:  # Read the CAGE code and QPL label from a file name
    """Return (CAGE code, QPL label) from Manufacturer_Designation_by_CAGE_Code_<CAGE>_<QPL...>."""  # Function docstring
    file_name_prefix = (
        sanitize_filename_segment(CAGE_REPORT_LABEL) + "_"
    )  # File name prefix
    remainder_text = (
        file_stem[len(file_name_prefix) :]
        if file_stem.startswith(file_name_prefix)
        else file_stem
    )  # Part after the prefix
    cage_code, _separator, qpl_label = remainder_text.partition(
        "_"
    )  # The first token is the CAGE code
    return cage_code, qpl_label  # Return both parts


def extract_designations_and_nsns(
    settings: AutomationSettings,
) -> tuple[int, int]:  # Parse every unparsed local CAGE report into the DB
    """Parse each Manufacturer_Designation_by_CAGE_Code_*.xlsx (rows read from SQLite) and store designation/NSN records."""  # Function docstring
    if (
        sqlite_state_store is None or not settings.output_directory.exists()
    ):  # Need the DB and the folder
        return 0, 0  # Nothing to do
    file_name_prefix = (
        sanitize_filename_segment(CAGE_REPORT_LABEL) + "_"
    )  # Same prefix the exporter uses for file names
    report_files = sorted(
        settings.output_directory.glob(f"{file_name_prefix}*.xlsx")
    )  # Every CAGE report workbook on disk
    files_to_parse = [
        report_file
        for report_file in report_files
        if not sqlite_state_store.is_designation_file_parsed(report_file)
    ]  # The DB says which are new or changed
    application_logger.info(
        "Designation/NSN extraction: %d CAGE report file(s) found, %d to parse (the rest are already in SQLite).",
        len(report_files),
        len(files_to_parse),
    )  # Report the work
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
            headers_found = headers_found or sheet_has_headers  # Combine the flags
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
                for _sheet_name, entry in file_entries
                if entry.designation_cell
            }
        )  # Rows with a designation
        if file_entries:  # Something was found
            file_status = "parsed"  # Success status
            status_detail = f"{len(file_entries)} entr{'y' if len(file_entries) == 1 else 'ies'}"  # Success detail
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
        ):  # The report states a different number of records
            status_detail += f"; report says {reported_count} record(s) but {designation_row_count} were read"  # Keep the discrepancy in the DB
            application_logger.warning(
                "%s: Total Record Count is %d but %d designation row(s) were read.",
                report_file.name,
                reported_count,
                designation_row_count,
            )  # Tell the user
        elif reported_count is not None:  # The counts agree
            status_detail += f"; matches the report's Total Record Count ({reported_count})"  # Record the confirmation
        if not file_entries:  # Nothing was parsed from this file
            log_sheet_sample_rows(
                report_file.name, named_sheets
            )  # Show the real layout so the parser can be fixed
        else:  # Entries were parsed
            application_logger.info(
                "%s: %d entr%s, %d distinct designation(s), %d distinct NSN(s).",
                report_file.name,
                len(file_entries),
                "y" if len(file_entries) == 1 else "ies",
                len(
                    {
                        normalize_designation_key(entry.designation)
                        for _sheet_name, entry in file_entries
                    }
                ),
                len(
                    {
                        normalize_nsn_key(entry.nsn)
                        for _sheet_name, entry in file_entries
                        if entry.nsn
                    }
                ),
            )  # Per-file result
        sqlite_state_store.save_designation_entries(
            report_file, file_status, status_detail, cage_code, qpl_label, file_entries
        )  # Store everything in one transaction
        total_entries += len(file_entries)  # Count the entries
    if files_to_parse:  # Show the totals after real work
        summary = sqlite_state_store.get_designation_summary()  # Read the DB totals
        application_logger.info(
            "Designation/NSN totals in SQLite: %d distinct designation(s), %d distinct NSN(s), %d designation+NSN pair(s); files by status: %s.",
            summary["designations"],
            summary["nsns"],
            summary["pairs"],
            summary["files_by_status"],
        )  # Log the compiled totals
    nsn_count = (
        sqlite_state_store.rebuild_nsn_list()
    )  # Refresh the NSN list that Stage 4 exports
    application_logger.info(
        "NSN list in SQLite: %d distinct NSN(s).", nsn_count
    )  # Log the list size
    designation_count = (
        sqlite_state_store.rebuild_government_designation_list()
    )  # Refresh the designation list that Stage 5 exports
    application_logger.info(
        "Government designation list in SQLite: %d unique designation(s).",
        designation_count,
    )  # Log the list size
    for (
        preview_designation,
        preview_token,
    ) in sqlite_state_store.get_all_government_designations()[
        :10
    ]:  # First few designations of the list
        application_logger.debug(
            "Designation list preview: %r (file token %s).",
            preview_designation,
            preview_token,
        )  # Show them
    return len(files_to_parse), total_entries  # Files parsed and entries stored


# ------------------------------------------------------------------------------
# Excel parsing, .xlsx DB indexing, and CAGE code collection
# ------------------------------------------------------------------------------
def normalize_cell_value(
    cell_value: object,
) -> str:  # Convert a raw openpyxl cell value into clean trimmed text
    """Convert an openpyxl cell value into trimmed text, formatting whole floats as integers."""  # Function docstring
    if cell_value is None:  # Convert empty cells to an empty string
        return ""  # Empty string
    if (
        isinstance(cell_value, float) and cell_value.is_integer()
    ):  # Format whole numbers like 12345.0 as '12345'
        return str(int(cell_value))  # Integer text
    return str(cell_value).strip()  # Convert to text and strip surrounding whitespace


def iterate_worksheet_rows(
    worksheet: object,
) -> Iterable[tuple[object, ...]]:  # Yield worksheet rows safely
    """Iterate worksheet rows as value tuples, ignoring a wrong <dimension> tag in the file."""  # Function docstring
    reset_dimensions_method = getattr(
        worksheet, "reset_dimensions", None
    )  # Look up reset_dimensions when available
    if callable(
        reset_dimensions_method
    ):  # Let openpyxl scan all rows regardless of the XML dimension tag
        reset_dimensions_method()  # Reset the cached sheet bounds
    return worksheet.iter_rows(values_only=True)  # type: ignore[attr-defined] # Stream row tuples of cell values


def open_excel_workbook_with_retry(
    excel_file_path: Path, settings: AutomationSettings
) -> Workbook:  # Open an .xlsx file read-only
    """Open an XLSX workbook read-only with timeout and retry."""  # Function docstring

    def open_read_only_workbook() -> Workbook:  # Inner callable opening the workbook
        try:  # Attempt the openpyxl load
            return load_workbook(
                excel_file_path, read_only=True, data_only=True
            )  # Open read-only with evaluated values
        except (
            FILE_ERRORS
        ) as workbook_error:  # Wrap file errors into ReportAutomationError
            raise ReportAutomationError(
                f"Could not open Excel file {excel_file_path}: {workbook_error}"
            ) from workbook_error  # Standard error

    loaded_object = run_file_loader_with_retry(
        f"workbook {excel_file_path.name}",
        open_read_only_workbook,
        timeout_seconds=settings.file_load_timeout_seconds,
        max_attempts=settings.file_load_max_attempts,
        retry_delay_seconds=settings.file_load_retry_delay_seconds,
    )  # Run the opener with the retry wrapper
    assert isinstance(loaded_object, Workbook)  # Narrow the return type to Workbook
    return loaded_object  # Return the open workbook


def index_all_xlsx_files_to_sqlite(
    settings: AutomationSettings,
) -> int:  # Store every row of each not-yet-indexed .xlsx file
    """Check the DB first; read and save every row of only the .xlsx files not yet indexed in SQLite."""  # Function docstring
    if (
        sqlite_state_store is None or not settings.output_directory.exists()
    ):  # Need both the DB and the output folder
        return 0  # Nothing to index
    indexed_file_count = 0  # Count of indexed (new or already known) workbooks
    for xlsx_file_path in sorted(
        settings.output_directory.glob("*.xlsx")
    ):  # Visit local workbooks in a stable order
        send_run_heartbeat()  # Honor aborts
        if sqlite_state_store.is_xlsx_already_indexed(
            xlsx_file_path
        ):  # The DB already holds every row of this file
            indexed_file_count += 1  # Count it
            continue  # Skip re-reading the workbook
        application_logger.debug(
            "Indexing workbook into SQLite: %s", xlsx_file_path.name
        )  # Log the start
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
                for sheet_name in sheet_names_list:  # Visit worksheets
                    sheet_rows: list[list[str]] = (
                        []
                    )  # Normalized cell text per row of this worksheet
                    for row_tuple in iterate_worksheet_rows(
                        workbook_instance[sheet_name]
                    ):  # Visit every row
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
                            )  # Join the cells of this row
                            row_snippets.append(row_text)  # Append to the summary lines
                            summary_length += (
                                len(row_text) + 1
                            )  # Track the summary size
                    while sheet_rows and not sheet_rows[-1]:  # Trim trailing empty rows
                        sheet_rows.pop()  # Remove one empty row
                    stored_sheets.append(
                        (sheet_name, sheet_rows)
                    )  # Remember this worksheet
                extracted_summary = "\n".join(row_snippets)[
                    :50_000
                ]  # Capped summary text
                sqlite_state_store.upsert_xlsx_file_contents(
                    xlsx_file_path, sheet_names_list, extracted_summary, stored_sheets
                )  # Save the summary and every row in one transaction
                indexed_file_count += 1  # Count the newly indexed file
            finally:  # Close the workbook handle
                workbook_instance.close()  # Release the file handle
        except FILE_ERRORS as xlsx_index_error:  # A corrupt or unreadable workbook
            application_logger.warning(
                "Skipping .xlsx indexing for %s: %s",
                xlsx_file_path.name,
                xlsx_index_error,
            )  # Warn and continue
    return indexed_file_count  # Return the number of indexed workbooks


def collect_distinct_column_values(
    worksheet_rows: Iterable[tuple[object, ...]], compiled_header_regex: re.Pattern[str]
) -> list[str]:  # Extract unique ordered values beneath a matching column header
    """Return distinct non-empty values under a matching column header in appearance order."""  # Function docstring
    matched_column_index: int | None = (
        None  # Index of the matched header column once located
    )
    extracted_values: dict[str, None] = (
        {}
    )  # Insertion-ordered dict acting as an ordered set
    for row_tuple in worksheet_rows:  # Scan rows top to bottom
        if matched_column_index is None:  # Search for the header row until matched
            for column_index, cell_value in enumerate(
                row_tuple
            ):  # Check each cell of the row
                if compiled_header_regex.fullmatch(
                    normalize_cell_value(cell_value)
                ):  # The header pattern matches
                    matched_column_index = column_index  # Record the column index
                    break  # Stop scanning the header row
            continue  # Move on to the first data row after the header
        if matched_column_index >= len(
            row_tuple
        ):  # Skip short rows lacking the target column
            continue  # Next row
        normalized_text = normalize_cell_value(
            row_tuple[matched_column_index]
        )  # Extract and normalize the cell value
        if not normalized_text or compiled_header_regex.fullmatch(
            normalized_text
        ):  # Skip empty cells and repeated page headers
            continue  # Next row
        extracted_values[normalized_text] = (
            None  # Record the distinct value preserving first-seen order
        )
    return list(extracted_values)  # Return the ordered list of unique values


def collect_distinct_labelled_values(
    worksheet_rows: Iterable[tuple[object, ...]], compiled_label_regex: re.Pattern[str]
) -> list[str]:  # Extract distinct values next to or above matching label cells
    """Return distinct non-empty values associated with cells matching compiled_label_regex."""  # Function docstring
    ordered_unique_values: dict[str, None] = {}  # Ordered deduplication map
    previous_row_values: tuple[object, ...] | None = (
        None  # Previous row for the stacked-layout fallback
    )
    field_label_pattern = re.compile(
        r"^[A-Za-z0-9 ]+:\s*$"
    )  # Pattern identifying another field label ending with ':'
    for row_tuple in worksheet_rows:  # Visit worksheet rows
        for column_index, cell_value in enumerate(
            row_tuple
        ):  # Inspect each cell in the row
            normalized_label_text = normalize_cell_value(
                cell_value
            )  # Normalize the cell text
            if not compiled_label_regex.fullmatch(
                normalized_label_text
            ):  # Check whether the cell is a target label
                continue  # Not a target label cell
            resolved_value_text = ""  # Placeholder for the matched value
            for right_cell_value in row_tuple[
                column_index + 1 :
            ]:  # Scan cells to the right on the same row
                right_cell_text = normalize_cell_value(
                    right_cell_value
                )  # Normalize the candidate cell
                if not right_cell_text:  # Skip merged or blank spacer cells
                    continue  # Keep scanning right
                if field_label_pattern.fullmatch(
                    right_cell_text
                ):  # Stop when another 'Field:' label is reached
                    break  # The value was not to the right
                resolved_value_text = (
                    right_cell_text  # Found the value cell to the right
                )
                break  # Stop scanning right
            if (
                not resolved_value_text
                and previous_row_values is not None
                and column_index < len(previous_row_values)
            ):  # Fallback: cell above
                fallback_cell_text = normalize_cell_value(
                    previous_row_values[column_index]
                )  # Read the cell directly above the label
                if fallback_cell_text and not compiled_label_regex.fullmatch(
                    fallback_cell_text
                ):  # Non-empty and not the label itself
                    resolved_value_text = fallback_cell_text  # Use the fallback value
            if resolved_value_text:  # Record a non-empty resolved value
                ordered_unique_values[resolved_value_text] = (
                    None  # Add to the ordered set
                )
        previous_row_values = (
            row_tuple  # Remember the current row for the next iteration
        )
    return list(ordered_unique_values)  # Return unique values in discovery order


def load_stored_sheet_rows(
    excel_file_path: Path,
) -> list[list[tuple[str, ...]]] | None:  # Read a workbook's rows from SQLite
    """Return the workbook rows stored in SQLite for an unchanged file, or None when not indexed."""  # Function docstring
    if sqlite_state_store is None:  # Without a DB nothing is stored
        return None  # The caller falls back to the workbook
    return sqlite_state_store.get_indexed_xlsx_rows(
        excel_file_path
    )  # Rows per worksheet from the DB, or None


def extract_distinct_column_values(
    excel_file_path: Path,
    header_pattern: str,
    field_description: str,
    settings: AutomationSettings,
) -> list[
    str
]:  # Check the DB cache first; otherwise parse the Excel column and save it to SQLite
    """Check the DB cache first; otherwise parse the Excel file and persist extracted values to the DB."""  # Function docstring
    if sqlite_state_store is not None:  # Step 1: Query the SQLite cache first
        cached_values = sqlite_state_store.get_cached_qpl_numbers(
            excel_file_path
        )  # Look up the cached list
        if cached_values is not None:  # Cache hit in SQLite
            application_logger.debug(
                "Using cached %s list from SQLite for %s.",
                field_description,
                excel_file_path.name,
            )  # Log the hit
            return cached_values  # Return the cached list without re-parsing Excel

    compiled_header_regex = re.compile(
        header_pattern, re.IGNORECASE
    )  # Step 2: Compile the header pattern for the local parse
    stored_sheet_rows = load_stored_sheet_rows(
        excel_file_path
    )  # Step 2a: Prefer rows already stored in SQLite (no workbook read)
    if stored_sheet_rows is not None:  # The DB holds every row of this file
        for stored_rows_of_sheet in stored_sheet_rows:  # Visit worksheets in order
            database_sheet_values = collect_distinct_column_values(
                stored_rows_of_sheet, compiled_header_regex
            )  # Values under the header
            if database_sheet_values:  # The first worksheet with matches wins
                if sqlite_state_store is not None:  # Persist the parsed list
                    sqlite_state_store.save_cached_qpl_numbers(
                        excel_file_path, database_sheet_values
                    )  # Save to the cache table
                return database_sheet_values  # Return values parsed from DB rows

    def extract_from_worksheets() -> (
        list[str]
    ):  # Inner callable parsing the local Excel file
        workbook_instance = open_excel_workbook_with_retry(
            excel_file_path, settings
        )  # Open the workbook read-only
        try:  # Ensure the workbook closes after parsing
            for worksheet_item in workbook_instance.worksheets:  # Visit worksheets
                sheet_values = collect_distinct_column_values(
                    iterate_worksheet_rows(worksheet_item), compiled_header_regex
                )  # Collect values under the matched header
                if sheet_values:  # Return the first worksheet that yields values
                    return sheet_values  # Return the extracted values
            raise ReportAutomationError(
                f"No {field_description} values found in {excel_file_path} (pattern {header_pattern!r})."
            )  # No worksheet contained matching values
        finally:  # Always close the workbook
            workbook_instance.close()  # Release the file handle

    extracted_result = run_file_loader_with_retry(
        f"{field_description} column from {excel_file_path.name}",
        extract_from_worksheets,
        timeout_seconds=settings.file_load_timeout_seconds,
        max_attempts=settings.file_load_max_attempts,
        retry_delay_seconds=settings.file_load_retry_delay_seconds,
    )  # Run the local parse with timeout and retries
    assert isinstance(extracted_result, list)  # Confirm the list return type
    if sqlite_state_store is not None:  # Step 3: Save the extracted list into SQLite
        sqlite_state_store.save_cached_qpl_numbers(
            excel_file_path, extracted_result
        )  # Persist in extracted_qpl_records
    return extracted_result  # Return the extracted values


def extract_distinct_labelled_values(
    excel_file_path: Path,
    label_pattern: str,
    field_description: str,
    settings: AutomationSettings,
) -> list[
    str
]:  # Extract unique labelled values across all worksheets of a local Excel file
    """Extract distinct labelled values across all worksheets (timeout and retry)."""  # Function docstring
    compiled_label_regex = re.compile(
        label_pattern, re.IGNORECASE
    )  # Compile the case-insensitive label regex
    stored_sheet_rows = load_stored_sheet_rows(
        excel_file_path
    )  # Prefer rows already stored in SQLite (no workbook read)
    if stored_sheet_rows is not None:  # The DB holds every row of this file
        database_collected_map: dict[str, None] = (
            {}
        )  # Ordered deduplication map across worksheets
        for stored_rows_of_sheet in stored_sheet_rows:  # Visit worksheets in order
            for matched_value in collect_distinct_labelled_values(
                stored_rows_of_sheet, compiled_label_regex
            ):  # Collect from DB rows
                database_collected_map[matched_value] = None  # Add to the ordered set
        return list(database_collected_map)  # Return values parsed from DB rows

    def extract_labels_across_sheets() -> (
        list[str]
    ):  # Inner callable scanning all sheets
        workbook_instance = open_excel_workbook_with_retry(
            excel_file_path, settings
        )  # Open the workbook read-only
        try:  # Ensure the workbook closes cleanly
            collected_map: dict[str, None] = (
                {}
            )  # Ordered deduplication map across sheets
            for worksheet_item in workbook_instance.worksheets:  # Visit all worksheets
                for matched_value in collect_distinct_labelled_values(
                    iterate_worksheet_rows(worksheet_item), compiled_label_regex
                ):  # Extract values from the current sheet
                    collected_map[matched_value] = None  # Record the distinct value
            return list(collected_map)  # Return the ordered list of unique values
        finally:  # Close the workbook
            workbook_instance.close()  # Release the file descriptor

    extracted_result = run_file_loader_with_retry(
        f"{field_description} labels from {excel_file_path.name}",
        extract_labels_across_sheets,
        timeout_seconds=settings.file_load_timeout_seconds,
        max_attempts=settings.file_load_max_attempts,
        retry_delay_seconds=settings.file_load_retry_delay_seconds,
    )  # Run the extraction with timeout and retries
    assert isinstance(extracted_result, list)  # Narrow the type to list[str]
    return extracted_result  # Return the extracted list


def verify_reported_record_count(
    excel_file_path: Path, settings: AutomationSettings, parsed_item_count: int
) -> None:  # Cross-check the record count
    """Warn if the workbook reports a record count different from parsed_item_count."""  # Function docstring
    try:  # Attempt to read the record count label from the workbook
        reported_counts = extract_distinct_labelled_values(
            excel_file_path,
            settings.record_count_label_pattern,
            "record count",
            settings,
        )  # Extract the labelled count value
    except (
        ReportAutomationError
    ):  # Ignore an unreadable workbook for this optional check
        application_logger.debug(
            "Could not read a record count from %s.", excel_file_path.name
        )  # Log the skip
        return  # Exit the helper
    if (
        not reported_counts
    ):  # Ignore when the report template omits the record count footer
        application_logger.debug(
            "No record count label found in %s.", excel_file_path.name
        )  # Log the skip
        return  # Exit the helper
    reported_text = (
        reported_counts[0].replace(",", "").strip()
    )  # Strip thousands commas and whitespace
    if reported_text != str(
        parsed_item_count
    ):  # Compare the reported count against the parsed count
        application_logger.warning(
            "Record count mismatch in %s: reported=%s, parsed=%d.",
            excel_file_path.name,
            reported_text,
            parsed_item_count,
        )  # Warn about the discrepancy
    else:  # The counts match
        application_logger.debug(
            "Record count verified in %s: count=%d.",
            excel_file_path.name,
            parsed_item_count,
        )  # Log the confirmation


def collect_cage_codes_for_qpls(
    qpl_numbers: list[str], settings: AutomationSettings
) -> list[str]:  # Gather CAGE codes per QPL
    """For each QPL use stored CAGE codes; else parse its local supplier Excel and store the result; return distinct codes."""  # Function docstring
    compiled_cage_regex = re.compile(
        settings.cage_code_pattern
    )  # Compile the 5-character alphanumeric CAGE regex
    distinct_cage_codes: dict[str, None] = (
        {}
    )  # Ordered deduplication map across all QPLs
    for qpl_number in qpl_numbers:  # Visit every QPL number
        send_run_heartbeat()  # Honor aborts
        stored_cage_codes = (
            sqlite_state_store.get_cage_codes_for_qpl(qpl_number)
            if sqlite_state_store is not None
            else None
        )  # Step 1: DB lookup
        if (
            stored_cage_codes is not None
        ):  # The DB already holds this supplier report's CAGE codes
            for (
                stored_code
            ) in stored_cage_codes:  # Merge the stored codes into the overall set
                distinct_cage_codes[stored_code] = None  # Add the CAGE code
            continue  # No local parsing needed
        supplier_excel_path = build_export_file_path(
            settings,
            build_export_base_name(
                SUPPLIER_REPORT_LABEL, settings.date_stamp, qpl_number
            ),
            EXCEL_EXPORT_FORMAT,
        )  # Step 2: Expected local supplier Excel path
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
            raw_cage_values = extract_distinct_labelled_values(
                supplier_excel_path, settings.cage_label_pattern, "CAGE code", settings
            )  # Extract raw CAGE code strings
        except (
            ReportAutomationError
        ) as extraction_error:  # An unreadable or corrupt supplier file
            application_logger.warning(
                "Skipping supplier file %s: %s",
                supplier_excel_path.name,
                extraction_error,
            )  # Log and continue
            if sqlite_state_store is not None:  # Record the file failure in SQLite
                sqlite_state_store.record_exported_file(
                    supplier_excel_path,
                    EXCEL_EXPORT_FORMAT.menu_label,
                    "failed",
                    error_message=str(extraction_error),
                )  # Upsert the failed file status
            continue  # Move to the next QPL
        valid_cage_codes_of_file: list[str] = (
            []
        )  # Valid CAGE codes of this supplier report
        for raw_cage_value in raw_cage_values:  # Validate each extracted CAGE string
            normalized_cage_code = (
                raw_cage_value.strip().upper()
            )  # Normalize to upper case
            if not compiled_cage_regex.fullmatch(
                normalized_cage_code
            ):  # Validate against the CAGE pattern
                application_logger.warning(
                    "Ignored invalid CAGE code %r from %s.",
                    raw_cage_value,
                    supplier_excel_path.name,
                )  # Warn
                continue  # Skip the invalid token
            valid_cage_codes_of_file.append(
                normalized_cage_code
            )  # Keep for the DB record
            distinct_cage_codes[normalized_cage_code] = (
                None  # Add to the global ordered set
            )
        if (
            sqlite_state_store is not None
        ):  # Step 3: Persist the parsed CAGE codes (also when empty)
            sqlite_state_store.save_supplier_cage_codes(
                qpl_number, valid_cage_codes_of_file, supplier_excel_path
            )  # Save codes, links, status
            sqlite_state_store.record_data_source(
                SUPPLIER_STAGE,
                qpl_number,
                "local_file",
                f"parsed {len(valid_cage_codes_of_file)} CAGE code(s) into SQLite",
            )  # Source = local file
        if (
            not valid_cage_codes_of_file
        ):  # Warn when the supplier report contained zero CAGE codes
            application_logger.warning(
                "No valid CAGE code values found in %s; skipping.",
                supplier_excel_path.name,
            )  # Emit the warning
    return list(
        distinct_cage_codes
    )  # Return the ordered list of unique valid CAGE codes


# ------------------------------------------------------------------------------
# Playwright browser launch, tab guard, and export interception
# ------------------------------------------------------------------------------
def is_report_viewer_export_url(
    request_url: str, target_format: ExportFormat | None = None
) -> bool:  # Is this an SSRS export URL?
    """Return True if request_url is a ReportViewer export URL (optionally matching target_format)."""  # Function docstring
    if not EXPORT_REQUEST_URL_PATTERN.search(
        request_url
    ):  # Require the Reserved.ReportViewerWebControl.axd path
        return False  # Not a ReportViewer handler URL
    lowercased_query_map = {  # Parse the query string keys case-insensitively
        parameter_key.lower(): parameter_values
        for parameter_key, parameter_values in parse_qs(
            urlparse(request_url).query
        ).items()
    }  # End of the query map
    operation_type_values = [
        value.lower() for value in lowercased_query_map.get("optype", [])
    ]  # Extract the OpType values
    if (
        "export" not in operation_type_values
        and EXPORT_OPERATION_MARKER not in request_url.lower()
    ):  # Not an export operation
        return (
            False  # Ignore other ReportViewer requests (images, keepalive, and so on)
        )
    if target_format is None:  # With no specific format any export URL matches
        return True  # Valid export URL
    requested_format_values = [
        value.upper() for value in lowercased_query_map.get("format", [])
    ]  # Format values in upper case
    return (
        target_format.url_format_value.upper() in requested_format_values
    )  # Match EXCELOPENXML or PDF


def intercept_export_route(
    route_handler: Route,
) -> None:  # Intercept browser export navigation with HTTP 204
    """Fulfill ReportViewer export requests with HTTP 204 so the script can download them itself."""  # Function docstring
    if not is_report_viewer_export_url(
        route_handler.request.url
    ):  # Let normal page assets and postbacks proceed
        route_handler.continue_()  # Continue the non-export request
        return  # Exit the handler
    application_logger.debug(
        "Intercepted export request: %s", route_handler.request.url
    )  # Log the interception
    try:  # Fulfill the export request with an empty 204 so Playwright can fetch the payload cleanly
        route_handler.fulfill(status=204, body="")  # Return HTTP 204 No Content
    except (
        PlaywrightError
    ) as route_error:  # Ignore race errors if the page navigated or closed
        application_logger.debug(
            "Ignored route fulfill error: %s", route_error
        )  # Log the ignored error


class SingleTabGuard:  # Enforces single-tab hygiene by closing stray popups and tabs
    """Ensure only the primary browser tab remains open in the browser context."""  # Class docstring

    def __init__(
        self, browser_context: BrowserContext, primary_page: Page
    ) -> None:  # Attach listeners to context and page
        self.browser_context = browser_context  # Store the BrowserContext
        self.primary_page = primary_page  # Store the primary Page
        self.suspended = (
            False  # Flag pausing the guard during an intentional tab replacement
        )
        browser_context.on(
            "page", self.handle_unexpected_tab
        )  # Close any new page opened in the context
        primary_page.on(
            "popup", self.handle_unexpected_tab
        )  # Close any popup spawned by the primary page

    def _resolve_primary_tab(
        self,
    ) -> Page:  # Return the active primary tab or fall back to the first open page
        if (
            not self.primary_page.is_closed()
        ):  # Prefer the tracked primary page while it is open
            return self.primary_page  # Return the primary page
        open_pages = [
            page for page in self.browser_context.pages if not page.is_closed()
        ]  # Remaining open pages
        return (
            open_pages[0] if open_pages else self.primary_page
        )  # First open page or the primary page

    def adopt_primary_page(
        self, new_primary_page: Page
    ) -> None:  # Switch the primary tab to a replacement page
        """Make new_primary_page the tracked primary tab."""  # Method docstring
        self.primary_page = new_primary_page  # Update the primary page
        new_primary_page.on(
            "popup", self.handle_unexpected_tab
        )  # Bind the popup guard to the new page

    def handle_unexpected_tab(
        self, opened_page: Page
    ) -> None:  # Event callback closing unexpected tabs immediately
        """Close opened_page unless the guard is suspended or the page is the primary tab."""  # Method docstring
        if (
            self.suspended
            or opened_page.is_closed()
            or opened_page is self._resolve_primary_tab()
        ):  # Nothing to close
            return  # Exit the callback
        application_logger.debug(
            "Closing an unexpected browser tab."
        )  # Log the closing
        try:  # Close the stray tab
            opened_page.close()  # Close the unexpected page
        except PlaywrightError as close_error:  # Ignore if the page closed concurrently
            application_logger.debug(
                "Ignored error closing unexpected tab: %s", close_error
            )  # Log the ignored error

    def close_all_extra_tabs(
        self,
    ) -> None:  # Sweep the context and close any non-primary tabs
        """Close every tab except the primary one."""  # Method docstring
        primary_tab = self._resolve_primary_tab()  # Identify the current primary tab
        for open_page in list(
            self.browser_context.pages
        ):  # Visit a snapshot of all pages in the context
            if (
                open_page is primary_tab or open_page.is_closed()
            ):  # Skip the primary tab and closed pages
                continue  # Next page
            try:  # Close the extra tab
                open_page.close()  # Close the tab
            except PlaywrightError as close_error:  # Ignore close errors
                application_logger.debug(
                    "Ignored error closing extra tab: %s", close_error
                )  # Log the ignored error


def close_browser_resource_quietly(
    closable_resource: Browser | BrowserContext | None, resource_label: str
) -> None:  # Close without raising
    """Close a Playwright Browser or BrowserContext without raising on shutdown errors."""  # Function docstring
    if closable_resource is None:  # Nothing to close
        return  # Exit early
    try:  # Attempt the close
        closable_resource.close()  # Close the browser or context
        application_logger.debug("Closed %s.", resource_label)  # Log the closing
    except PlaywrightError as close_error:  # Swallow teardown errors
        application_logger.debug(
            "Failed to close %s: %s", resource_label, close_error
        )  # Log the debug note


def minimize_browser_window(
    browser_context: BrowserContext, browser_page: Page
) -> None:  # Minimize Chromium through the DevTools protocol
    """Minimize the Chromium window of browser_page; failures are logged and ignored."""  # Function docstring
    try:  # Use a short-lived DevTools session
        devtools_session = browser_context.new_cdp_session(
            browser_page
        )  # Open a DevTools session for the page
        try:  # Always detach the session
            window_information = devtools_session.send(
                "Browser.getWindowForTarget"
            )  # Look up the window id
            devtools_session.send(
                "Browser.setWindowBounds",
                {
                    "windowId": window_information["windowId"],
                    "bounds": {"windowState": "minimized"},
                },
            )  # Ask Chromium to minimize that window
        finally:  # Detach even when minimizing failed
            devtools_session.detach()  # Close the DevTools session
        application_logger.debug("Chromium window minimized.")  # Log the success
    except (
        PlaywrightError
    ) as minimize_error:  # Not fatal: the browser still works unminimized
        application_logger.debug(
            "Could not minimize Chromium window: %s", minimize_error
        )  # Log the debug note


def build_regular_chrome_user_agent(
    browser_version: str,
) -> str:  # Build the user agent a normal Chrome would send
    """Return a normal Chrome user agent string, because headless Chromium announces itself as 'HeadlessChrome'."""  # Function docstring
    if sys.platform == "win32":  # Windows
        platform_token = "Windows NT 10.0; Win64; x64"  # Windows platform part
    elif sys.platform == "darwin":  # macOS
        platform_token = "Macintosh; Intel Mac OS X 10_15_7"  # macOS platform part
    else:  # Linux and everything else
        platform_token = "X11; Linux x86_64"  # Linux platform part
    return f"Mozilla/5.0 ({platform_token}) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/{browser_version} Safari/537.36"  # Full user agent


def launch_chromium_session(
    playwright_driver: Playwright, settings: AutomationSettings
) -> tuple[
    Browser, BrowserContext, Page, SingleTabGuard
]:  # Launch Chromium with context, routes, and the tab guard
    """Launch Chromium, a context, the primary page, export interception, and the tab guard."""  # Function docstring
    chromium_launch_arguments = [
        "--disable-dev-shm-usage"
    ]  # Prevent /dev/shm exhaustion in containers and multi-worker runs
    if not settings.headless:  # Window flags only matter when a window exists
        chromium_launch_arguments.extend(
            [
                "--start-minimized",  # Ask Chromium to open its window minimized
                "--disable-backgrounding-occluded-windows",  # Keep a covered or minimized window running at full speed
                "--disable-renderer-backgrounding",  # Keep renderer processes at normal priority
                "--disable-background-timer-throttling",  # Keep timers firing in a minimized window
            ]
        )  # End of the window flags
    chromium_launch_arguments.extend(
        [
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
    )  # End of the memory flags
    if (
        hasattr(os, "geteuid") and os.geteuid() == 0
    ):  # Add --no-sandbox when running as root on Linux
        chromium_launch_arguments.append("--no-sandbox")  # Append the sandbox flag
    chromium_launch_options: dict[str, Any] = (
        {  # Keyword arguments for chromium.launch()
            "headless": settings.headless,  # Headless mode flag
            "timeout": settings.browser_launch_timeout_milliseconds,  # Launch timeout
            "args": chromium_launch_arguments,  # Command line flags
        }
    )  # End of the launch options
    if settings.proxy_server:  # Configure the proxy when provided
        parsed_proxy = urlparse(settings.proxy_server)  # Parse the proxy URL components
        proxy_configuration: dict[str, str] = {
            "server": f"{parsed_proxy.scheme or 'http'}://{parsed_proxy.hostname}:{parsed_proxy.port or 80}"
        }  # Playwright proxy dictionary
        if parsed_proxy.username:  # Include proxy credentials when present
            proxy_configuration["username"] = parsed_proxy.username  # Proxy user name
            proxy_configuration["password"] = (
                parsed_proxy.password or ""
            )  # Proxy password
        chromium_launch_options["proxy"] = (
            proxy_configuration  # Attach the proxy configuration
        )
    application_logger.debug(
        "Launching Chromium (headless=%s).", settings.headless
    )  # Log the launch
    browser_instance = playwright_driver.chromium.launch(
        **chromium_launch_options
    )  # Launch the Chromium process
    try:  # Configure the context and primary page, closing the browser on any setup error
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
        )  # Create an isolated browser context
        browser_context.set_default_timeout(
            settings.element_timeout_milliseconds
        )  # Default locator timeout
        browser_context.set_default_navigation_timeout(
            settings.navigation_timeout_milliseconds
        )  # Default navigation timeout
        browser_context.add_init_script(
            PREVENT_POPUP_SCRIPT
        )  # Inject the popup-to-iframe script
        browser_context.route(
            "**/*",
            lambda route: (
                route.abort()
                if route.request.resource_type in ("media", "font")
                else route.fallback()
            ),
        )  # Skip media and fonts: the report pages do not need them and they cost RAM
        browser_context.route(
            EXPORT_REQUEST_URL_PATTERN, intercept_export_route
        )  # Intercept ReportViewer export URLs
        primary_page = browser_context.new_page()  # Open the single primary page
        single_tab_guard = SingleTabGuard(
            browser_context, primary_page
        )  # Attach the single-tab guard
        single_tab_guard.close_all_extra_tabs()  # Ensure no extra tabs exist
        if (
            not settings.headless
        ):  # Minimize the real window (the flag alone is ignored by some window managers)
            minimize_browser_window(
                browser_context, primary_page
            )  # Best-effort minimize
    except (
        BaseException
    ):  # Clean up the launched browser when context or page setup fails
        close_browser_resource_quietly(browser_instance, "browser")  # Close the browser
        raise  # Re-raise the setup exception
    application_logger.debug("Chromium session ready.")  # Log the readiness
    return (
        browser_instance,
        browser_context,
        primary_page,
        single_tab_guard,
    )  # Return the initialized session objects


# ------------------------------------------------------------------------------
# Resilience: heartbeat, retries, connectivity diagnostics
# ------------------------------------------------------------------------------
def send_run_heartbeat() -> None:  # Check the global abort flag
    """Stop this thread if the run was aborted by another worker or a signal."""  # Function docstring
    if (
        abort_event.is_set()
    ):  # Abort immediately when another thread or a signal halted the run
        raise WorkerAbortedError(
            "Run aborted by another worker or signal."
        )  # Raise WorkerAbortedError


def sleep_with_heartbeat(
    sleep_seconds: float,
) -> None:  # Interruptible sleep that periodically checks the abort event
    """Sleep in short slices while checking the abort status."""  # Function docstring
    sleep_deadline = time.monotonic() + max(
        sleep_seconds, 0.0
    )  # Target wake-up timestamp
    while True:  # Loop in slices of at most 5 seconds until the deadline
        seconds_remaining = sleep_deadline - time.monotonic()  # Remaining sleep time
        if seconds_remaining <= 0:  # The deadline is reached
            return  # Exit the sleep
        time.sleep(min(seconds_remaining, 5.0))  # Sleep at most 5 seconds per slice
        send_run_heartbeat()  # Check the abort flag


def compute_jittered_backoff_seconds(
    attempt_number: int, base_seconds: float, cap_seconds: float
) -> float:  # Exponential backoff with jitter
    """Compute exponential backoff with +/-25% jitter capped at cap_seconds."""  # Function docstring
    exponential_delay = min(
        cap_seconds, base_seconds * (2 ** max(attempt_number - 1, 0))
    )  # Capped exponential delay
    return exponential_delay * random.uniform(0.75, 1.25)  # Apply +/-25% random jitter


def pause_between_items(
    settings: AutomationSettings,
) -> None:  # Pause briefly between consecutive server requests
    """Pause briefly between exported items (per worker) when configured."""  # Function docstring
    if settings.delay_between_items_max_seconds <= 0:  # Skip the pause when disabled
        return  # Exit immediately
    pause_seconds = random.uniform(
        settings.delay_between_items_min_seconds,
        settings.delay_between_items_max_seconds,
    )  # Random pause
    application_logger.debug(
        "Pausing %.1fs between items.", pause_seconds
    )  # Log the pause
    sleep_with_heartbeat(pause_seconds)  # Sleep with abort checks


def probe_dla_website(
    settings: AutomationSettings,
) -> tuple[bool, str]:  # Test HTTP(S) reachability of the DLA portal
    """Probe the DLA QPL home page over HTTP(S) and return (is_reachable, status_detail)."""  # Function docstring
    probe_tls_context = ssl.create_default_context()  # TLS context for the HTTPS probe
    probe_tls_context.check_hostname = False  # Allow the probe even if the government root certificate is not in the local bundle
    probe_tls_context.verify_mode = (
        ssl.CERT_NONE
    )  # Skip certificate verification for a reachability probe
    proxy_mapping = (
        {"http": settings.proxy_server, "https": settings.proxy_server}
        if settings.proxy_server
        else {}
    )  # Proxy endpoints
    url_opener = urllib.request.build_opener(
        urllib.request.ProxyHandler(proxy_mapping),
        urllib.request.HTTPSHandler(context=probe_tls_context),
    )  # Opener with proxy and TLS handlers
    probe_request = urllib.request.Request(
        settings.home_page_url, headers={"User-Agent": PROBE_USER_AGENT}
    )  # GET request to the home page
    try:  # Perform the HTTP request with a timeout
        with url_opener.open(
            probe_request, timeout=settings.connectivity_probe_timeout_seconds
        ) as probe_response:  # Open the connection
            probe_response.read(1024)  # Read the first 1 KB to confirm the body streams
            return True, f"HTTP {probe_response.status}"  # The site is reachable
    except urllib.error.HTTPError as http_error:  # An HTTP error status code
        if http_error.code >= 500:  # Treat 5xx server errors as a site outage
            return False, f"HTTP {http_error.code}"  # Server unavailable
        return (
            True,
            f"HTTP {http_error.code} (server reachable)",
        )  # A 4xx status means the server responded
    except (
        urllib.error.URLError,
        http.client.HTTPException,
        OSError,
        ValueError,
    ) as network_error:  # Network, DNS, TLS, and socket errors
        return (
            False,
            f"{type(network_error).__name__}: {network_error}",
        )  # Return the failure reason


def test_tcp_endpoint(
    target_host: str, target_port: int, timeout_seconds: float
) -> bool:  # Attempt a raw TCP handshake
    """Return True if a TCP connection to target_host:target_port succeeds within timeout_seconds."""  # Function docstring
    try:  # Open a TCP socket
        with socket.create_connection(
            (target_host, target_port), timeout=timeout_seconds
        ):  # Attempt the connection
            return True  # The endpoint is reachable
    except OSError:  # Connection refused, timed out, or unreachable
        return False  # The endpoint is unreachable


def diagnose_network_state(
    settings: AutomationSettings,
) -> tuple[str, str]:  # Classify an outage
    """Classify connectivity as 'ok', 'internet_down', 'dns_down', or 'site_down'."""  # Function docstring
    website_reachable, status_detail = probe_dla_website(
        settings
    )  # Probe the DLA website first
    if website_reachable:  # The site responded normally
        application_logger.debug(
            "Connectivity check: ok (%s).", status_detail
        )  # Log the result
        return "ok", status_detail  # Healthy connectivity
    short_probe_timeout = min(
        5.0, float(settings.connectivity_probe_timeout_seconds)
    )  # Cap the raw TCP probe timeout at 5 seconds
    if not any(
        test_tcp_endpoint(host_name, port_number, short_probe_timeout)
        for host_name, port_number in INTERNET_PROBE_TARGETS
    ):  # No public IP answers
        application_logger.debug(
            "Connectivity check: internet_down (%s).", status_detail
        )  # Log the result
        return "internet_down", status_detail  # The local internet link is down
    try:  # Test DNS resolution of the DLA portal host name
        socket.getaddrinfo(
            urlparse(settings.home_page_url).hostname or "", 443
        )  # Resolve the host name
    except OSError:  # DNS resolution failed
        application_logger.debug(
            "Connectivity check: dns_down (%s).", status_detail
        )  # Log the result
        return "dns_down", status_detail  # The DNS service is down
    application_logger.debug(
        "Connectivity check: site_down (%s).", status_detail
    )  # Log the result
    return (
        "site_down",
        status_detail,
    )  # Internet and DNS work, but the DLA server is down


def wait_for_network_recovery_unlocked(
    settings: AutomationSettings,
) -> float:  # Poll until connectivity recovers or the wait expires
    """Wait until connectivity recovers across consecutive checks; return seconds waited."""  # Function docstring
    send_run_heartbeat()  # Check the abort status before probing
    connectivity_state, status_detail = diagnose_network_state(
        settings
    )  # Run the initial diagnosis
    if connectivity_state == "ok":  # Return immediately when healthy
        return 0.0  # Zero seconds waited
    outage_start_time = time.monotonic()  # Record the outage start
    application_logger.warning(
        "Connectivity issue: %s (%s). Waiting up to %s to recover.",
        CONNECTIVITY_DESCRIPTIONS[connectivity_state],
        status_detail,
        format_duration_hms(settings.max_outage_wait_seconds),
    )  # Log the initial outage warning
    progress_tracker.set_workflow_state(
        f"WAITING: {CONNECTIVITY_DESCRIPTIONS[connectivity_state]}"
    )  # Update the status banner
    poll_interval_seconds = float(
        settings.outage_poll_initial_seconds
    )  # Start with the initial poll interval
    consecutive_healthy_checks = 0  # Counter of consecutive successful recovery checks
    while True:  # Loop until recovered or the maximum wait is exceeded
        if (
            time.monotonic() - outage_start_time > settings.max_outage_wait_seconds
        ):  # Check the maximum outage budget
            progress_tracker.set_workflow_state(
                "ABORTED: outage lasted too long"
            )  # Update the workflow state
            raise OutageAbortError(
                f"Gave up after waiting {format_duration_hms(time.monotonic() - outage_start_time)}: "
                f"{CONNECTIVITY_DESCRIPTIONS[connectivity_state]} ({status_detail})."
            )  # Abort the run after a prolonged outage
        sleep_with_heartbeat(poll_interval_seconds)  # Wait before the next probe
        connectivity_state, status_detail = diagnose_network_state(
            settings
        )  # Probe connectivity again
        if connectivity_state == "ok":  # The probe succeeded
            consecutive_healthy_checks += 1  # Increment the healthy streak
            if (
                consecutive_healthy_checks >= settings.outage_recovery_confirmations
            ):  # Require N consecutive passes
                break  # Connectivity is confirmed restored
            poll_interval_seconds = 5.0  # Use a short interval for confirmation probes
            continue  # Run the next confirmation check
        consecutive_healthy_checks = 0  # Reset the healthy streak on a failed probe
        poll_interval_seconds = min(
            float(settings.outage_poll_cap_seconds), poll_interval_seconds * 1.6
        )  # Back off up to the cap
        application_logger.warning(
            "Still waiting: %s (%s). Waited %s; next check in %.0fs.",
            CONNECTIVITY_DESCRIPTIONS[connectivity_state],
            status_detail,
            format_duration_hms(time.monotonic() - outage_start_time),
            poll_interval_seconds,
        )  # Log the ongoing outage status
    total_waited_seconds = time.monotonic() - outage_start_time  # Total outage wait
    application_logger.info(
        "Connectivity restored after %s.", format_duration_hms(total_waited_seconds)
    )  # Log the recovery
    progress_tracker.restore_running_state()  # Restore the RUNNING banner
    return total_waited_seconds  # Return the seconds waited


def wait_for_network_recovery(
    settings: AutomationSettings,
) -> float:  # Coordinate outage waiting across worker threads
    """Serialize outage waits so one worker polls while the others wait; return seconds this caller was blocked."""  # Function docstring
    wait_started_at = time.monotonic()  # Record when the caller entered the wait
    lock_was_free = network_recovery_lock.acquire(
        blocking=False
    )  # Try a non-blocking acquire to see if another worker is polling
    if not lock_was_free:  # Another worker is already polling connectivity
        network_recovery_lock.acquire()  # Block until the polling worker finishes recovery
    try:  # Verify connectivity inside the lock
        waited_seconds = wait_for_network_recovery_unlocked(
            settings
        )  # Poll or confirm the healthy state
    finally:  # Always release the lock
        network_recovery_lock.release()  # Release network_recovery_lock
    if (
        waited_seconds > 0 or not lock_was_free
    ):  # Report the total time the caller was delayed
        return time.monotonic() - wait_started_at  # Elapsed wait duration
    return 0.0  # No outage occurred


def verify_available_disk_space(
    settings: AutomationSettings,
) -> None:  # Ensure enough free disk space before downloading
    """Verify output_directory is accessible and has at least min_free_disk_megabytes free."""  # Function docstring
    try:  # Query the file system usage statistics
        disk_usage_statistics = shutil.disk_usage(
            settings.output_directory
        )  # Read total, used, and free bytes
    except (
        OSError
    ) as disk_error:  # Abort when the output directory becomes inaccessible
        progress_tracker.set_workflow_state(
            "ABORTED: output folder unavailable"
        )  # Update the workflow state
        raise DiskSpaceError(
            f"Cannot read disk usage of {settings.output_directory}: {disk_error}"
        ) from disk_error  # Fatal error
    free_megabytes = disk_usage_statistics.free / (
        1024 * 1024
    )  # Convert free bytes to megabytes
    application_logger.debug(
        "Free disk space: %.0f MB (minimum %d MB).",
        free_megabytes,
        settings.min_free_disk_megabytes,
    )  # Log the space
    if (
        free_megabytes < settings.min_free_disk_megabytes
    ):  # Enforce the minimum free space
        progress_tracker.set_workflow_state(
            "ABORTED: disk space low"
        )  # Update the workflow state
        raise DiskSpaceError(
            f"Only {free_megabytes:.0f} MB free in {settings.output_directory}; at least {settings.min_free_disk_megabytes} MB required."
        )  # Fatal error


def verify_output_directory_writable(
    settings: AutomationSettings,
) -> None:  # Verify the output folder has read/write/traverse access
    """Verify output_directory exists and is writable without creating probe files."""  # Function docstring
    if (
        not settings.output_directory.exists() or not settings.output_directory.is_dir()
    ):  # Check the directory exists
        raise PreflightError(
            f"Output folder does not exist ({settings.output_directory})."
        )  # Missing folder
    if not os.access(
        settings.output_directory, os.R_OK | os.W_OK | os.X_OK
    ):  # Verify read, write, and traverse permissions
        raise PreflightError(
            f"Output folder is not writable ({settings.output_directory})."
        )  # Not writable
    application_logger.debug(
        "Output folder is readable and writable: %s", settings.output_directory
    )  # Log the check


# ------------------------------------------------------------------------------
# Browser session management (one ManagedBrowserSession per worker thread)
# ------------------------------------------------------------------------------
class ManagedBrowserSession:  # Manages on-demand Chromium startup, health checks, and immediate shutdown
    """Manage a Chromium browser's lifecycle, health checks, and crash recovery."""  # Class docstring

    def __init__(
        self, driver_provider: Callable[[], Playwright], settings: AutomationSettings
    ) -> None:  # Prepare a session without starting anything
        self.driver_provider = (
            driver_provider  # Starts (once) and returns the worker's Playwright driver
        )
        self.settings = settings  # Runtime settings
        self.browser_instance: Browser | None = (
            None  # Active Chromium Browser, or None when closed
        )
        self.browser_context: BrowserContext | None = (
            None  # Active BrowserContext, or None when closed
        )
        self.primary_page: Page | None = (
            None  # Active primary Page, or None when closed
        )
        self.single_tab_guard: SingleTabGuard | None = (
            None  # Active SingleTabGuard, or None when closed
        )

    def start_browser(
        self,
    ) -> None:  # Launch Chromium and attach the context, page, and tab guard
        """Launch Chromium and store the browser, context, primary page, and tab guard."""  # Method docstring
        try:  # Launch the Chromium session
            (
                self.browser_instance,
                self.browser_context,
                self.primary_page,
                self.single_tab_guard,
            ) = launch_chromium_session(
                self.driver_provider(), self.settings
            )  # Start the driver if needed, then launch the browser
        except (
            PlaywrightError
        ) as launch_error:  # Clean up and wrap the Playwright launch error
            self.stop_browser()  # Ensure partial resources are closed
            raise ReportAutomationError(
                f"Could not launch Chromium: {launch_error}"
            ) from launch_error  # Standard error

    def stop_browser(
        self,
    ) -> None:  # Close the browser context and Chromium process immediately
        """Close the browser context and browser without raising."""  # Method docstring
        close_browser_resource_quietly(
            self.browser_context, "browser context"
        )  # Close the context
        close_browser_resource_quietly(
            self.browser_instance, "browser"
        )  # Close the browser
        self.browser_instance = None  # Clear the browser reference
        self.browser_context = None  # Clear the context reference
        self.primary_page = None  # Clear the page reference
        self.single_tab_guard = None  # Clear the tab guard reference

    def restart_browser(
        self, restart_reason: str
    ) -> None:  # Stop and relaunch Chromium cleanly
        """Stop the current browser and start a fresh one."""  # Method docstring
        application_logger.warning(
            "Restarting browser: %s.", restart_reason
        )  # Log the restart reason
        self.stop_browser()  # Close the existing browser
        self.start_browser()  # Launch the replacement browser

    def is_browser_healthy(
        self,
    ) -> bool:  # Check whether Chromium is connected and the primary tab is open
        """Return True if the browser is connected and the primary page is open."""  # Method docstring
        try:  # Inspect the connection and page status
            return (
                self.browser_instance is not None
                and self.browser_instance.is_connected()
                and self.primary_page is not None
                and not self.primary_page.is_closed()
            )  # Browser exists and is connected; page exists and is open
        except PlaywrightError:  # Treat Playwright communication errors as unhealthy
            return False  # The browser is unhealthy

    def ensure_browser_healthy(self) -> None:  # Restart the browser when it crashed
        """Restart the browser if unhealthy; there is no restart cap because every item has its own retry limit."""  # Method docstring
        if self.is_browser_healthy():  # Return immediately when healthy
            return  # Healthy
        self.restart_browser(
            "browser or primary tab closed unexpectedly"
        )  # Relaunch the browser


def ensure_browser_started(
    browser_session: ManagedBrowserSession, settings: AutomationSettings
) -> ManagedBrowserSession:  # Start Chromium on demand
    """Start Chrome only when needed (after confirming connectivity) and return the session."""  # Function docstring
    if (
        not browser_session.is_browser_healthy()
    ):  # Launch only when not already open and healthy
        wait_for_network_recovery(
            settings
        )  # Confirm network reachability before launching Chromium
        browser_session.stop_browser()  # Clean up any stale handles
        browser_session.start_browser()  # Launch Chromium
    return browser_session  # Return the active session


def close_browser_when_not_needed(
    browser_session: ManagedBrowserSession | None,
) -> None:  # Close Chromium right after the server request
    """Close Chrome immediately when no web requests are pending."""  # Function docstring
    if browser_session is not None:  # Close the browser when a session exists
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
        )  # The session starts the driver only when Chrome is needed

    def get_driver(self) -> Playwright:  # Start the Playwright driver on first use
        """Return this slot's Playwright driver, starting it (a Node process) only the first time."""  # Method docstring
        if self.playwright_driver is None:  # Not started yet
            application_logger.debug(
                "Starting Playwright driver (a report must be fetched from the server)."
            )  # Log the start
            self.playwright_driver = (
                sync_playwright().start()
            )  # Launch a dedicated Playwright driver
        return self.playwright_driver  # Return the running driver

    def shutdown(
        self,
    ) -> None:  # Close the browser and stop the Playwright driver on thread exit
        """Close this slot's browser and stop its Playwright driver."""  # Method docstring
        self.browser_session.stop_browser()  # Ensure Chromium is closed
        if (
            self.playwright_driver is None
        ):  # No driver was ever started, so there is nothing else to stop
            return  # Done
        try:  # Stop the Playwright driver subprocess
            self.playwright_driver.stop()  # Terminate the Playwright driver
            application_logger.debug("Playwright driver stopped.")  # Log the stop
        except Exception as stop_error:  # Swallow shutdown errors
            application_logger.debug(
                "Ignored error stopping Playwright: %s", stop_error
            )  # Log the ignored error


def replace_frozen_browser_tab(
    browser_session: ManagedBrowserSession, settings: AutomationSettings
) -> Page | None:  # Replace an unresponsive tab
    """Close the unresponsive tab, open a new tab in the same context, and return it."""  # Function docstring
    if (
        browser_session.browser_context is None
    ):  # A tab cannot be opened without an active context
        return None  # Nothing to replace
    previous_browser_page = (
        browser_session.primary_page
    )  # Old tab to close after the replacement opens
    tab_guard = browser_session.single_tab_guard  # Reference to the SingleTabGuard
    if tab_guard is not None:  # Suspend the guard so it does not auto-close the new tab
        tab_guard.suspended = True  # Suspend the guard
    try:  # Open the new tab and adopt it as the primary page
        new_browser_page = (
            browser_session.browser_context.new_page()
        )  # Create a fresh Page
        new_browser_page.set_default_timeout(
            settings.element_timeout_milliseconds
        )  # Apply the element timeout
        new_browser_page.set_default_navigation_timeout(
            settings.navigation_timeout_milliseconds
        )  # Apply the navigation timeout
        if tab_guard is not None:  # Update the guard's primary page pointer
            tab_guard.adopt_primary_page(new_browser_page)  # Adopt the new page
        browser_session.primary_page = (
            new_browser_page  # Update the session's primary page
        )
        application_logger.debug(
            "Replaced the browser tab with a fresh one."
        )  # Log the replacement
    except PlaywrightError as new_tab_error:  # Tab creation failed
        application_logger.warning(
            "Could not open replacement browser tab: %s", new_tab_error
        )  # Log the warning
        return None  # No replacement available
    finally:  # Always re-enable the SingleTabGuard
        if tab_guard is not None:  # Resume the guard
            tab_guard.suspended = False  # Unsuspend the guard
    if (
        previous_browser_page is not None and not previous_browser_page.is_closed()
    ):  # Close the old unresponsive tab
        try:  # Close without running beforeunload handlers
            previous_browser_page.close(
                run_before_unload=False
            )  # Force-close the old tab
        except PlaywrightError as close_tab_error:  # Ignore errors closing a frozen tab
            application_logger.debug(
                "Ignored error closing previous tab: %s", close_tab_error
            )  # Log the ignored error
    return new_browser_page  # Return the fresh Page


def reset_stuck_page_to_home(
    browser_session: ManagedBrowserSession, settings: AutomationSettings
) -> None:  # Recover by loading the home page in a clean tab
    """Open a fresh tab (closing the frozen one) and navigate to the DLA home page."""  # Function docstring
    if not browser_session.is_browser_healthy():  # Ensure the browser process is alive
        try:  # Restart the browser if it crashed
            browser_session.ensure_browser_healthy()  # Check and restart the browser
        except (
            ReportAutomationError
        ):  # A failed restart during cleanup must not stop the run
            application_logger.debug(
                "Browser restart during page reset failed; skipping the reset."
            )  # Log the skip
            return  # Exit the cleanup
    target_page = (
        replace_frozen_browser_tab(browser_session, settings)
        or browser_session.primary_page
    )  # Fresh tab or the existing page
    if target_page is None:  # Exit when no page is available
        return  # Exit the helper
    try:  # Navigate the fresh tab back to the DLA home page
        navigate_to_dla_home_page(target_page, settings)  # Load the home page
    except (
        ReportAutomationError
    ) as home_navigation_error:  # Warn when the home navigation fails
        application_logger.warning(
            "Failed returning to home page after last attempt: %s",
            home_navigation_error,
        )  # Log the warning


def execute_with_recovery(
    stage_name: str,
    item_label: str,
    operation_description: str,
    action_callable: Callable[[], object],
    browser_session: ManagedBrowserSession,
    settings: AutomationSettings,
    item_time_cap_seconds: float | None = None,
) -> tuple[
    object, int
]:  # Run an item action with retries, outage recovery, and a time budget
    """Run action_callable with retries inside a per-item time budget; return (result, attempts_used)."""  # Function docstring
    item_start_time = time.monotonic()  # Record the item start time
    attempt_counter = 0  # Attempt counter
    most_recent_error: Exception | None = None  # Latest retryable exception
    if (
        item_time_cap_seconds is None
    ):  # Default to max_item_seconds (capped at 90 seconds)
        item_time_cap_seconds = min(
            float(settings.max_item_seconds), 90.0
        )  # Default cap

    while attempt_counter < settings.max_item_attempts:  # Loop up to max_item_attempts
        elapsed_item_seconds = time.monotonic() - item_start_time  # Elapsed item time
        if (
            attempt_counter > 0 and elapsed_item_seconds >= item_time_cap_seconds
        ):  # Enforce the per-item time budget
            application_logger.warning(
                "%s: exceeded %.0fs limit; skipping to next item.",
                operation_description,
                item_time_cap_seconds,
            )  # Warn
            break  # Stop retrying this item
        send_run_heartbeat()  # Check the abort flag
        attempt_counter += 1  # Increment the attempt index
        single_attempt_start = time.monotonic()  # Start the attempt timer
        application_logger.debug(
            "%s: attempt %d/%d started.",
            operation_description,
            attempt_counter,
            settings.max_item_attempts,
        )  # Log
        try:  # Execute a single attempt
            browser_session.ensure_browser_healthy()  # Verify the browser is alive
            if browser_session.single_tab_guard is not None:  # Close any stray tabs
                browser_session.single_tab_guard.close_all_extra_tabs()  # Sweep the tabs
            action_result = action_callable()  # Run the export operation
            if sqlite_state_store is not None:  # Log the successful attempt in SQLite
                sqlite_state_store.record_attempt_result(
                    stage_name,
                    item_label,
                    attempt_counter,
                    "success",
                    time.monotonic() - single_attempt_start,
                )  # Insert the success row
            return action_result, attempt_counter  # Return the result and attempt count
        except FatalAutomationError:  # Propagate fatal errors immediately
            raise  # Re-raise the fatal error
        except (
            ReportAutomationError,
            PlaywrightError,
        ) as retryable_error:  # Retryable automation or browser errors
            most_recent_error = retryable_error  # Save the latest error
            if sqlite_state_store is not None:  # Log the failed attempt in SQLite
                sqlite_state_store.record_attempt_result(
                    stage_name,
                    item_label,
                    attempt_counter,
                    "failed",
                    time.monotonic() - single_attempt_start,
                    error_message=str(retryable_error),
                )  # Insert the failed attempt row
            application_logger.warning(
                "%s failed (attempt %d/%d): %s",
                operation_description,
                attempt_counter,
                settings.max_item_attempts,
                retryable_error,
            )  # Log the retryable failure
            if isinstance(
                retryable_error, LocalStorageError
            ):  # Check disk space after a failed local save
                verify_available_disk_space(settings)  # Verify free disk space
            if (
                time.monotonic() - item_start_time >= item_time_cap_seconds
            ):  # Stop when the item time cap is reached
                break  # Exit the retry loop
            waited_outage_seconds = wait_for_network_recovery(
                settings
            )  # Pause when the internet or the site is down
            if waited_outage_seconds > 0:  # An outage occurred and recovered
                item_start_time += waited_outage_seconds  # Exclude the outage from the item time budget
                replace_frozen_browser_tab(
                    browser_session, settings
                )  # Open a fresh tab after the outage
                continue  # Retry immediately after recovery
            if (
                attempt_counter < settings.max_item_attempts
            ):  # Prepare the backoff before the next retry
                remaining_budget_seconds = item_time_cap_seconds - (
                    time.monotonic() - item_start_time
                )  # Remaining time budget
                if (
                    remaining_budget_seconds <= 3.0
                ):  # Skip the retry when less than 3 seconds remain
                    break  # Exit the retry loop
                replace_frozen_browser_tab(
                    browser_session, settings
                )  # Replace a potentially stuck tab
                backoff_pause_seconds = min(
                    compute_jittered_backoff_seconds(
                        attempt_counter,
                        settings.retry_backoff_base_seconds,
                        settings.retry_backoff_cap_seconds,
                    ),
                    max(remaining_budget_seconds - 1.0, 0.5),
                )  # Jittered backoff bounded by the remaining budget
                application_logger.info(
                    "Retrying %s in %.0fs.",
                    operation_description,
                    backoff_pause_seconds,
                )  # Log the retry pause
                sleep_with_heartbeat(backoff_pause_seconds)  # Sleep with abort checks

    if (
        browser_session.is_browser_healthy()
    ):  # Reset the tab before moving on after exhausted retries
        reset_stuck_page_to_home(
            browser_session, settings
        )  # Navigate a clean tab to the home page
    raise ReportAutomationError(
        f"{operation_description} failed after {attempt_counter} attempt(s): {most_recent_error}"
    ) from most_recent_error  # Raise the final item failure


def process_workflow_item(
    stage_name: str,
    item_label: str,
    already_available_in_db_or_disk: bool,
    export_action: Callable[[], object],
    browser_session: ManagedBrowserSession,
    settings: AutomationSettings,
    item_time_cap_seconds: float | None = None,
) -> (
    bool
):  # Gatekeeper: check DB and disk first, launch the browser only when both lack the item
    """Skip the item when the DB or disk has it; otherwise fetch it from the server. Returns True on success, False on failure."""  # Function docstring
    send_run_heartbeat()  # Check the abort status
    if (
        already_available_in_db_or_disk
    ):  # Steps 1 and 2: satisfied from the SQLite DB or local files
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
        )  # Record the skipped status
        return True  # Succeed without touching the network

    if sqlite_state_store is not None:  # Record that the server is needed for this item
        sqlite_state_store.record_data_source(
            stage_name, item_label, "server", "not in SQLite and no valid local file"
        )  # Source = server
    verify_available_disk_space(
        settings
    )  # Step 3: verify disk space before the server request (fatal by design)
    progress_tracker.begin_stage_item(stage_name, item_label)  # Mark the item ongoing
    try:  # Execute the server export with the retry and recovery wrapper
        ensure_browser_started(
            browser_session, settings
        )  # Launch Chromium only now; a launch failure counts as a failed item
        _export_result, attempts_used = execute_with_recovery(
            stage_name,
            item_label,
            f"{stage_name} {item_label}",
            export_action,
            browser_session,
            settings,
            item_time_cap_seconds,
        )  # Run the export action
    except FatalAutomationError:  # Close the browser and propagate a fatal abort
        close_browser_when_not_needed(browser_session)  # Close Chromium immediately
        raise  # Re-raise the fatal error
    except (
        ReportAutomationError,
        PlaywrightError,
    ) as item_failure_error:  # Any other failure only fails this item
        close_browser_when_not_needed(browser_session)  # Close Chromium immediately
        application_logger.warning(
            "Skipping failed %s %s: %s", stage_name, item_label, item_failure_error
        )  # Log the skipped item
        progress_tracker.finish_stage_item(
            stage_name,
            "failed",
            item_label=item_label,
            error_message=str(item_failure_error),
        )  # Persist the failed status in SQLite
        return False  # Report the item failure and let the worker continue with the next item

    progress_tracker.finish_stage_item(
        stage_name, "completed", item_label=item_label, attempt_count=attempts_used
    )  # Persist completion
    close_browser_when_not_needed(
        browser_session
    )  # Close Chromium immediately after the export finishes
    pause_between_items(settings)  # Brief polite delay before the next item
    return True  # Report success


# ------------------------------------------------------------------------------
# Browser navigation and ReportViewer export operations
# ------------------------------------------------------------------------------
def wait_for_element_visible(
    target_locator: Locator, element_description: str, timeout_milliseconds: int
) -> Locator:  # Wait for visibility
    """Wait for the first matching element to become visible or raise ReportAutomationError."""  # Function docstring
    application_logger.debug(
        "Waiting for element: %s", element_description
    )  # Log the wait
    try:  # Wait for the element to become visible
        target_locator.first.wait_for(
            state="visible", timeout=timeout_milliseconds
        )  # Await the visible state
    except (
        PlaywrightTimeoutError
    ) as visibility_timeout_error:  # Wrap the timeout into ReportAutomationError
        raise ReportAutomationError(
            f"Element not visible within timeout: {element_description}"
        ) from visibility_timeout_error  # Raise
    return target_locator.first  # Return the matched Locator


def wait_for_ajax_postback_idle(
    browser_page: Page, settings: AutomationSettings
) -> None:  # Wait for an ASP.NET UpdatePanel postback
    """Wait briefly for an ASP.NET AJAX postback to start and finish."""  # Function docstring
    browser_page.wait_for_timeout(
        300
    )  # Allow the postback flag 300 ms to switch to true
    try:  # Poll the PageRequestManager until it reports idle
        browser_page.wait_for_function(
            ASYNC_POSTBACK_IDLE_SCRIPT, timeout=settings.navigation_timeout_milliseconds
        )  # Wait for the predicate
    except PlaywrightTimeoutError as postback_timeout_error:  # The postback hangs
        raise ReportAutomationError(
            "ASP.NET AJAX postback timed out."
        ) from postback_timeout_error  # Raise the automation error
    application_logger.debug("ASP.NET postback idle.")  # Log the idle state


def navigate_to_dla_home_page(
    browser_page: Page, settings: AutomationSettings
) -> None:  # Open the DLA home page and verify the Reports tab
    """Navigate to the DLA QPL home page and verify the Reports tab is visible."""  # Function docstring
    application_logger.debug(
        "Navigating to %s", settings.home_page_url
    )  # Log the navigation
    try:  # Navigate to the home page URL
        navigation_response = browser_page.goto(
            settings.home_page_url,
            wait_until="commit",
            timeout=settings.navigation_timeout_milliseconds,
        )  # Return once the response headers arrive
        if (
            navigation_response is not None and navigation_response.status >= 400
        ):  # Check for an HTTP error status
            raise ReportAutomationError(
                f"{settings.home_page_url} returned HTTP {navigation_response.status}."
            )  # HTTP failure
    except PlaywrightError as navigation_error:  # Wrap Playwright navigation errors
        raise ReportAutomationError(
            f"Failed to load {settings.home_page_url}: {navigation_error}"
        ) from navigation_error  # Raise
    wait_for_element_visible(
        browser_page.locator(f"#{REPORTS_TAB_LINK_ELEMENT_ID}"),
        "Reports tab link",
        settings.element_timeout_milliseconds,
    )  # Wait for the Reports tab link to confirm the home page rendered


def open_dla_reports_page(
    browser_page: Page, settings: AutomationSettings
) -> None:  # Click the Reports tab and wait for the page load
    """Click the Reports tab link and wait until the Reports page finishes loading."""  # Function docstring
    reports_tab_locator = browser_page.locator(
        f"#{REPORTS_TAB_LINK_ELEMENT_ID}"
    )  # Locate the Reports tab link
    expected_href_path = (
        reports_tab_locator.get_attribute("href") or ""
    ).lower()  # Read the expected destination
    application_logger.debug(
        "Opening the Reports page (expected path %r).", expected_href_path
    )  # Log the click
    try:  # Click the link and await the full navigation
        with browser_page.expect_navigation(
            wait_until="domcontentloaded",
            timeout=settings.navigation_timeout_milliseconds,
        ):  # Expect a navigation
            reports_tab_locator.click()  # Click the Reports tab
    except (
        PlaywrightTimeoutError
    ) as navigation_timeout_error:  # The navigation timed out
        raise ReportAutomationError(
            "Timed out navigating to Reports page."
        ) from navigation_timeout_error  # Raise
    browser_page.wait_for_load_state(
        "load", timeout=settings.navigation_timeout_milliseconds
    )  # Wait for the subresources to load
    if (
        expected_href_path and expected_href_path not in browser_page.url.lower()
    ):  # Confirm the URL matches the Reports page
        raise ReportAutomationError(
            f"Unexpected Reports URL: {browser_page.url}"
        )  # Unexpected URL error


def locate_report_selector_dropdown(
    browser_page: Page, report_option_value: str, settings: AutomationSettings
) -> Locator:  # Find the report <select>
    """Locate and wait for the report selection dropdown containing report_option_value."""  # Function docstring
    return wait_for_element_visible(
        browser_page.locator(f"select:has(option[value='{report_option_value}'])"),
        "report selection dropdown",
        settings.element_timeout_milliseconds,
    )  # Wait for the matching <select> element


def select_report_option(
    browser_page: Page, report_option_value: str, settings: AutomationSettings
) -> str:  # Select a report and return its label
    """Select report_option_value, wait for the postback, and return the selected option's label."""  # Function docstring
    dropdown_locator = locate_report_selector_dropdown(
        browser_page, report_option_value, settings
    )  # Locate the report dropdown
    application_logger.debug(
        "Selecting report option %s.", report_option_value
    )  # Log the selection
    try:  # Select the target option value
        dropdown_locator.select_option(
            value=report_option_value
        )  # Trigger the option selection
    except PlaywrightError as selection_error:  # Wrap the selection error
        raise ReportAutomationError(
            f"Could not select report '{report_option_value}': {selection_error}"
        ) from selection_error  # Raise
    wait_for_ajax_postback_idle(
        browser_page, settings
    )  # Wait for the postback to update the form controls
    dropdown_locator = locate_report_selector_dropdown(
        browser_page, report_option_value, settings
    )  # Re-locate after the DOM replacement
    if (
        dropdown_locator.input_value() != report_option_value
    ):  # Verify the selection persisted after the postback
        raise ReportAutomationError(
            f"Report selection mismatch for '{report_option_value}'."
        )  # Mismatch error
    selected_label = (
        dropdown_locator.locator("option:checked").inner_text().strip()
    )  # Selected option label
    application_logger.debug("Report selected: %s", selected_label)  # Log the label
    return selected_label  # Return the selected option's label


def submit_search_criteria_and_continue(
    browser_page: Page, criteria_value: str, settings: AutomationSettings
) -> None:  # Fill the search box and continue
    """Enter criteria_value into txtCriteria, click Next Step, and wait for the postback."""  # Function docstring
    search_input_locator = wait_for_element_visible(
        browser_page.locator(f"#{SEARCH_BOX_ELEMENT_ID}"),
        "search box (txtCriteria)",
        settings.element_timeout_milliseconds,
    )  # Wait for the txtCriteria input box
    application_logger.debug(
        "Submitting search criteria %r.", criteria_value
    )  # Log the criteria
    search_input_locator.fill(criteria_value)  # Enter the QPL number or CAGE code
    next_step_locator = (
        browser_page.locator(f"#{NEXT_STEP_BUTTON_ELEMENT_ID}")
        .or_(
            browser_page.get_by_role(
                "button", name=re.compile(r"next\s*step", re.IGNORECASE)
            )
        )
        .or_(browser_page.locator("input[value*='Next' i]"))
    )  # Resilient locator for the Next Step button
    wait_for_element_visible(
        next_step_locator, "Next Step button", settings.element_timeout_milliseconds
    ).click()  # Click Next Step
    wait_for_ajax_postback_idle(
        browser_page, settings
    )  # Wait for the postback to populate the results


def normalize_label_for_matching(
    label_text: str,
) -> str:  # Make near-identical labels compare equal
    """Lower-case the text, expand 'govt' to 'government', and collapse punctuation and spacing."""  # Function docstring
    expanded_text = (
        label_text.lower().replace("gov't", "government").replace("govt", "government")
    )  # Expand the abbreviations
    return re.sub(
        r"[^a-z0-9]+", " ", expanded_text
    ).strip()  # Collapse everything that is not a letter or digit


def log_page_diagnostics(
    browser_page: Page | None, failure_reason: str
) -> None:  # Explain a failure with the page's real state
    """Log the URL, title, visible text, inputs, dropdowns and links of the page."""  # Function docstring
    if browser_page is None or browser_page.is_closed():  # No page to inspect
        application_logger.warning(
            "PAGE DIAGNOSTICS (%s): no open page.", failure_reason
        )  # Say so
        return  # Nothing else to do
    try:  # Reading the page can fail when the browser is dying
        page_summary = browser_page.evaluate(
            PAGE_DIAGNOSTICS_SCRIPT
        )  # Collect the page state
        application_logger.warning(
            "PAGE DIAGNOSTICS (%s): url=%s title=%r",
            failure_reason,
            browser_page.url,
            browser_page.title(),
        )  # Where we are
        application_logger.warning(
            "PAGE DIAGNOSTICS visible text: %r", page_summary["text"]
        )  # What the page says
        for input_summary in page_summary["inputs"][
            :MAX_DIAGNOSTIC_ITEMS
        ]:  # The first inputs
            application_logger.warning(
                "PAGE DIAGNOSTICS input: %s", input_summary
            )  # Show one input
        for select_summary in page_summary["selects"][
            :MAX_DIAGNOSTIC_ITEMS
        ]:  # The first dropdowns
            application_logger.warning(
                "PAGE DIAGNOSTICS dropdown: %s", select_summary
            )  # Show one dropdown
        application_logger.warning(
            "PAGE DIAGNOSTICS links: %s", page_summary["links"]
        )  # Show the links
    except PlaywrightError as diagnostics_error:  # Diagnostics must never raise
        application_logger.warning(
            "PAGE DIAGNOSTICS (%s) failed: %s", failure_reason, diagnostics_error
        )  # Report the problem


def select_report_option_by_label(
    browser_page: Page, report_option_label: str, settings: AutomationSettings
) -> str:  # Select a report by its text, tolerating spelling differences
    """Select the dropdown option whose normalized text equals report_option_label (or contains all its words)."""  # Function docstring
    wanted_key = normalize_label_for_matching(
        report_option_label
    )  # Normalized wanted text
    wanted_words = set(wanted_key.split())  # Individual words for the fallback match
    wait_for_element_visible(
        browser_page.locator("select"),
        "any dropdown on the Reports page",
        settings.element_timeout_milliseconds,
    )  # Wait for a dropdown
    option_entries = browser_page.locator("select").evaluate_all(
        LIST_ALL_SELECT_OPTIONS_SCRIPT
    )  # Every option of every dropdown
    application_logger.debug(
        "The page offers %d dropdown option(s); looking for %r.",
        len(option_entries),
        report_option_label,
    )  # Log the search
    matching_entry = next(
        (
            entry
            for entry in option_entries
            if normalize_label_for_matching(entry["label"]) == wanted_key
        ),
        None,
    )  # Exact normalized match
    if matching_entry is None:  # No exact match
        matching_entry = next(
            (
                entry
                for entry in option_entries
                if wanted_words
                and wanted_words
                <= set(normalize_label_for_matching(entry["label"]).split())
            ),
            None,
        )  # Option containing every wanted word
        if matching_entry is not None:  # The fallback worked
            application_logger.warning(
                "Report %r matched loosely to dropdown text %r.",
                report_option_label,
                matching_entry["label"],
            )  # Tell the user
    if matching_entry is None:  # Still nothing
        application_logger.error(
            "Report %r not found. All dropdown options: %s",
            report_option_label,
            [entry["label"] for entry in option_entries],
        )  # Show what exists
        log_page_diagnostics(
            browser_page, f"report {report_option_label!r} missing from the dropdown"
        )  # Dump the page
        raise ReportAutomationError(
            f"Report '{report_option_label}' is not in any dropdown."
        )  # Fail the item
    dropdown_locator = browser_page.locator("select").nth(
        int(matching_entry["selectIndex"])
    )  # The dropdown holding the report
    try:  # Select by value when it has one, otherwise by text
        if matching_entry["value"]:  # The option has a value
            dropdown_locator.select_option(
                value=matching_entry["value"]
            )  # Select by value
        else:  # No value attribute
            dropdown_locator.select_option(
                label=matching_entry["label"]
            )  # Select by text
    except PlaywrightError as selection_error:  # Wrap the selection error
        raise ReportAutomationError(
            f"Could not select report '{matching_entry['label']}': {selection_error}"
        ) from selection_error  # Raise
    wait_for_ajax_postback_idle(
        browser_page, settings
    )  # Wait for the postback to update the form
    selected_text = (
        browser_page.locator("select")
        .nth(int(matching_entry["selectIndex"]))
        .locator("option:checked")
        .inner_text()
        .strip()
    )  # What is selected now
    if normalize_label_for_matching(selected_text) != normalize_label_for_matching(
        matching_entry["label"]
    ):  # The selection did not stick
        raise ReportAutomationError(
            f"Report selection mismatch for '{report_option_label}' (selected '{selected_text}')."
        )  # Raise
    application_logger.debug("Report selected: %s", selected_text)  # Log the result
    return selected_text  # Return the selected text


def select_dropdown_option_matching_text(
    browser_page: Page, wanted_text: str, settings: AutomationSettings
) -> bool:  # Pick a dropdown option equal to wanted_text if one exists
    """Select the option whose normalized text equals wanted_text in any dropdown; return True when one was selected."""  # Function docstring
    wanted_key = normalize_label_for_matching(wanted_text)  # Normalized wanted text
    if not wanted_key:  # Nothing to look for
        return False  # No match possible
    option_entries = browser_page.locator("select").evaluate_all(
        LIST_ALL_SELECT_OPTIONS_SCRIPT
    )  # Every option of every dropdown
    matching_entry = next(
        (
            entry
            for entry in option_entries
            if normalize_label_for_matching(entry["label"]) == wanted_key
        ),
        None,
    )  # Exact normalized match
    if matching_entry is None:  # No such option
        return False  # Not found
    application_logger.debug(
        "Choosing dropdown option %r.", matching_entry["label"]
    )  # Log the choice
    dropdown_locator = browser_page.locator("select").nth(
        int(matching_entry["selectIndex"])
    )  # The dropdown holding it
    try:  # Select by value when possible
        if matching_entry["value"]:  # The option has a value
            dropdown_locator.select_option(
                value=matching_entry["value"]
            )  # Select by value
        else:  # No value attribute
            dropdown_locator.select_option(
                label=matching_entry["label"]
            )  # Select by text
    except PlaywrightError as selection_error:  # Wrap the error
        raise ReportAutomationError(
            f"Could not choose '{wanted_text}' from a dropdown: {selection_error}"
        ) from selection_error  # Raise
    wait_for_ajax_postback_idle(browser_page, settings)  # Wait for the postback
    return True  # Selected


def submit_designation_criteria_and_continue(
    browser_page: Page, designation_text: str, settings: AutomationSettings
) -> None:  # Enter a Government Designation in whatever control the page offers
    """Type the designation into its field (or choose it from a dropdown), click Next Step if present, and wait."""  # Function docstring
    candidate_fields = [  # Controls tried in order
        (
            "box labelled Government Designation",
            browser_page.get_by_label(
                re.compile(r"gov(?:ernmen)?t\.?\s+designation", re.IGNORECASE)
            ).and_(
                browser_page.locator("input[type='text'], input:not([type]), textarea")
            ),
        ),  # Labelled text box
        (
            f"txtCriteria (#{SEARCH_BOX_ELEMENT_ID})",
            browser_page.locator(f"#{SEARCH_BOX_ELEMENT_ID}"),
        ),  # The usual criteria box
        (
            "first visible text box",
            browser_page.locator(
                "input[type='text']:visible, input:not([type]):visible"
            ),
        ),  # Any visible text box
    ]  # End of the candidate list
    entered_designation = False  # Whether the designation was entered
    chosen_from_dropdown = False  # Whether it came from a dropdown
    for field_description, field_locator in candidate_fields:  # Try each control
        try:  # A missing control only moves on to the next one
            field_locator.first.wait_for(
                state="visible",
                timeout=settings.export_menu_attempt_timeout_milliseconds,
            )  # Wait briefly
            field_locator.first.fill(designation_text)  # Type the designation
            application_logger.debug(
                "Designation %r entered in the %s.", designation_text, field_description
            )  # Log where
            entered_designation = True  # Success
            break  # Stop trying
        except PlaywrightError as field_error:  # Not usable
            application_logger.debug(
                "The %s is not usable: %s",
                field_description,
                str(field_error).splitlines()[0],
            )  # Log why
    if not entered_designation:  # No text control worked
        chosen_from_dropdown = select_dropdown_option_matching_text(
            browser_page, designation_text, settings
        )  # Maybe it is a dropdown
        entered_designation = chosen_from_dropdown  # Success when chosen
    if not entered_designation:  # Nothing worked
        log_page_diagnostics(
            browser_page, f"no field accepts designation {designation_text!r}"
        )  # Dump the page
        raise ReportAutomationError(
            f"No field or dropdown accepted the designation {designation_text!r}."
        )  # Fail the item
    next_step_locator = (  # Resilient locator for the Next Step button
        browser_page.locator(f"#{NEXT_STEP_BUTTON_ELEMENT_ID}")  # By element id
        .or_(
            browser_page.get_by_role(
                "button", name=re.compile(r"next\s*step", re.IGNORECASE)
            )
        )  # Or by button text
        .or_(browser_page.locator("input[value*='Next' i]"))  # Or by input value
    )  # End of the locator
    try:  # This report may go straight to Show Report
        next_step_locator.first.wait_for(
            state="visible", timeout=settings.export_menu_attempt_timeout_milliseconds
        )  # Wait briefly
    except PlaywrightTimeoutError:  # No Next Step button
        application_logger.debug(
            "No Next Step button; continuing straight to Show Report."
        )  # Log the skip
        return  # Show Report comes next
    next_step_locator.first.click()  # Click Next Step
    wait_for_ajax_postback_idle(browser_page, settings)  # Wait for the postback
    if not chosen_from_dropdown and select_dropdown_option_matching_text(
        browser_page, designation_text, settings
    ):  # A second-step dropdown listed the designation
        application_logger.debug(
            "Designation %r chosen from the second-step dropdown.", designation_text
        )  # Log it


def submit_report_criteria_and_continue(
    browser_page: Page,
    criteria_value: str,
    field_description: str,
    settings: AutomationSettings,
) -> None:  # Enter the criteria
    """Type criteria_value into the report's criteria box and click Next Step when the page has that button."""  # Function docstring
    try:  # Prefer the same criteria box the other reports use
        search_input_locator = wait_for_element_visible(
            browser_page.locator(f"#{SEARCH_BOX_ELEMENT_ID}"),
            f"{field_description} search box (txtCriteria)",
            settings.export_menu_attempt_timeout_milliseconds,
        )  # Wait for txtCriteria
    except ReportAutomationError:  # This report may name its box differently
        application_logger.debug(
            "txtCriteria not found; falling back to the first visible text box."
        )  # Log the fallback
        search_input_locator = wait_for_element_visible(
            browser_page.locator("input[type='text']"),
            f"{field_description} search box (first text box)",
            settings.element_timeout_milliseconds,
        )  # Wait for any text box
    application_logger.debug(
        "Submitting %s %r.", field_description, criteria_value
    )  # Log the criteria
    search_input_locator.fill(criteria_value)  # Enter the criteria
    next_step_locator = (
        browser_page.locator(f"#{NEXT_STEP_BUTTON_ELEMENT_ID}")
        .or_(
            browser_page.get_by_role(
                "button", name=re.compile(r"next\s*step", re.IGNORECASE)
            )
        )
        .or_(browser_page.locator("input[value*='Next' i]"))
    )  # Resilient locator for the Next Step button
    try:  # This report may go straight to Show Report
        next_step_locator.first.wait_for(
            state="visible", timeout=settings.export_menu_attempt_timeout_milliseconds
        )  # Wait briefly
    except PlaywrightTimeoutError:  # No Next Step button on this page
        application_logger.debug(
            "No Next Step button; continuing straight to Show Report."
        )  # Log the skip
        return  # Show Report comes next
    next_step_locator.first.click()  # Click Next Step
    wait_for_ajax_postback_idle(browser_page, settings)  # Wait for the postback


def locate_viewer_export_menu_button(
    browser_page: Page,
) -> Locator:  # Locate the ReportViewer Export dropdown button
    """Locate the ReportViewer export dropdown button by element id or title attribute."""  # Function docstring
    return browser_page.locator(f"#{EXPORT_MENU_BUTTON_ELEMENT_ID}").or_(
        browser_page.locator(f"a[title='{EXPORT_MENU_BUTTON_TITLE}']")
    )  # Match by id or by the title attribute


def trigger_and_wait_for_report_render(
    browser_page: Page, settings: AutomationSettings
) -> None:  # Click Show Report and wait for rendering
    """Click Show Report and wait until ReportViewer finishes rendering."""  # Function docstring
    application_logger.debug("Clicking Show Report.")  # Log the click
    wait_for_element_visible(
        browser_page.locator(f"#{SHOW_REPORT_BUTTON_ELEMENT_ID}"),
        "Show Report button",
        settings.element_timeout_milliseconds,
    ).click()  # Click Show Report
    try:  # Wait for the report page load state
        browser_page.wait_for_load_state(
            "load", timeout=settings.navigation_timeout_milliseconds
        )  # Wait for the 'load' event
    except (
        PlaywrightTimeoutError
    ) as load_timeout_error:  # The report page load timed out
        raise ReportAutomationError(
            "Timed out loading report page after Show Report."
        ) from load_timeout_error  # Raise
    export_dropdown_locator = wait_for_element_visible(
        locate_viewer_export_menu_button(browser_page),
        "report viewer export dropdown",
        settings.report_render_timeout_milliseconds,
    )  # Wait for the ReportViewer toolbar export button
    try:  # Wait for the async loading spinner to become hidden
        browser_page.locator(REPORT_VIEWER_ASYNC_WAIT_SELECTOR).first.wait_for(
            state="hidden", timeout=settings.report_render_timeout_milliseconds
        )  # Wait until the spinner is hidden
    except (
        PlaywrightTimeoutError
    ) as spinner_timeout_error:  # The loading indicator is stuck
        raise ReportAutomationError(
            "Report viewer loading indicator remained visible."
        ) from spinner_timeout_error  # Raise
    if (
        not export_dropdown_locator.is_visible()
    ):  # Confirm the export button stayed visible after the spinner hid
        raise ReportAutomationError(
            "Report viewer export button disappeared."
        )  # Raise when it is missing
    application_logger.debug("Report rendered.")  # Log the rendering


def locate_export_format_link(
    browser_page: Page, export_format: ExportFormat
) -> Locator:  # Locate the Excel or PDF menu link
    """Locate the export menu link for export_format by link text or title attribute."""  # Function docstring
    return browser_page.get_by_role(
        "link", name=export_format.menu_label, exact=True
    ).or_(
        browser_page.locator(f"a[title='{export_format.menu_label}']")
    )  # Match the exact link text or the title attribute


def wait_for_report_viewer_api_ready(
    browser_page: Page, settings: AutomationSettings
) -> None:  # Wait until exportReport() exists
    """Wait until the ReportViewer client control exposes exportReport()."""  # Function docstring
    try:  # Poll VIEWER_READY_SCRIPT until it returns true
        browser_page.wait_for_function(
            VIEWER_READY_SCRIPT, timeout=settings.report_render_timeout_milliseconds
        )  # Wait for readiness
    except (
        PlaywrightTimeoutError
    ) as viewer_ready_timeout_error:  # The viewer JavaScript is not initialized
        raise ReportAutomationError(
            "Report viewer JavaScript did not initialize."
        ) from viewer_ready_timeout_error  # Raise


def open_export_format_menu(
    browser_page: Page, export_format: ExportFormat, settings: AutomationSettings
) -> Locator | None:  # Open the menu
    """Click the export dropdown up to 3 times until the format link is visible; return None after 3 failures."""  # Function docstring
    format_link_locator = locate_export_format_link(
        browser_page, export_format
    ).first  # Target format link
    maximum_menu_tries = min(
        settings.export_menu_attempts, 3
    )  # Bound the attempts to at most 3
    for menu_attempt_index in range(
        1, maximum_menu_tries + 1
    ):  # Loop 1..maximum_menu_tries
        application_logger.debug(
            "Opening export menu for %s (attempt %d).",
            export_format.menu_label,
            menu_attempt_index,
        )  # Log
        wait_for_element_visible(
            locate_viewer_export_menu_button(browser_page),
            "export dropdown button",
            settings.element_timeout_milliseconds,
        ).click()  # Open the dropdown menu
        try:  # Wait briefly for the format link to become visible
            format_link_locator.wait_for(
                state="visible",
                timeout=settings.export_menu_attempt_timeout_milliseconds,
            )  # Wait for the option
            return format_link_locator  # Return the visible format link
        except PlaywrightTimeoutError:  # Log a warning and click the dropdown again
            application_logger.warning(
                "Export menu option '%s' not visible (attempt %d/%d).",
                export_format.menu_label,
                menu_attempt_index,
                maximum_menu_tries,
            )  # Warn
    return None  # The menu failed to open after all attempts


def export_single_report_format(
    browser_page: Page,
    browser_context: BrowserContext,
    single_tab_guard: SingleTabGuard,
    settings: AutomationSettings,
    export_format: ExportFormat,
    destination_file_path: Path,
) -> None:  # Capture the export URL and download the payload to disk
    """Export one format directly to destination_file_path (.xlsx or .pdf)."""  # Function docstring
    single_tab_guard.close_all_extra_tabs()  # Close any stray tabs before exporting
    wait_for_report_viewer_api_ready(
        browser_page, settings
    )  # Confirm the ReportViewer JavaScript API is ready
    format_link_locator = open_export_format_menu(
        browser_page, export_format, settings
    )  # Open the Export menu
    if format_link_locator is None:  # The menu failed to open after all clicks
        application_logger.warning(
            "Export menu did not load after 3 attempts for %s; returning to home page.",
            export_format.menu_label,
        )  # Warn before resetting to the home page
        navigate_to_dla_home_page(
            browser_page, settings
        )  # Reset the page state to the home page
        raise ReportAutomationError(
            f"Export menu failed to load after 3 attempts for {export_format.menu_label}."
        )  # Retryable error
    single_tab_guard.close_all_extra_tabs()  # Sweep any stray tabs
    download_response = None  # Response handle for the cleanup block
    try:  # Capture the intercepted export URL and download the binary response through the context
        with browser_context.expect_event(
            "request",
            predicate=lambda intercepted_request: is_report_viewer_export_url(
                intercepted_request.url, export_format
            ),
            timeout=settings.export_timeout_milliseconds,
        ) as captured_request_info:  # Listen for the intercepted ReportViewer export request
            format_link_locator.click()  # Click the Excel or PDF export link
        captured_request: Request = (
            captured_request_info.value
        )  # The intercepted Request object
        application_logger.debug(
            "Downloading %s export from %s",
            export_format.menu_label,
            captured_request.url,
        )  # Log the URL
        single_tab_guard.close_all_extra_tabs()  # Close any stray tabs
        download_response = browser_context.request.get(
            captured_request.url, timeout=settings.export_timeout_milliseconds
        )  # Fetch the payload using the authenticated context cookies
        if not download_response.ok:  # Verify an HTTP 2xx status
            raise ReportAutomationError(
                f"{export_format.menu_label} export failed with HTTP {download_response.status}."
            )  # HTTP error
        response_payload_bytes = (
            download_response.body()
        )  # Read the complete binary payload
        declared_content_length = download_response.headers.get(
            "content-length"
        )  # Content-Length header when present
        if (
            declared_content_length
            and declared_content_length.isdigit()
            and not download_response.headers.get("content-encoding")
            and int(declared_content_length) != len(response_payload_bytes)
        ):  # A truncated download was detected
            raise ReportAutomationError(
                f"{export_format.menu_label} download truncated: expected {declared_content_length}, got {len(response_payload_bytes)}."
            )  # Truncation error
        destination_file_path.write_bytes(
            response_payload_bytes
        )  # Write the binary file (.xlsx or .pdf) to disk
        application_logger.debug(
            "Saved %d bytes to %s",
            len(response_payload_bytes),
            destination_file_path.name,
        )  # Log the save
    except PlaywrightTimeoutError as export_timeout_error:  # The export timed out
        destination_file_path.unlink(missing_ok=True)  # Delete any partial file
        raise ReportAutomationError(
            f"Timed out exporting {export_format.menu_label}."
        ) from export_timeout_error  # Raise
    except OSError as storage_os_error:  # A disk write failure
        destination_file_path.unlink(missing_ok=True)  # Remove the partial file
        if storage_os_error.errno in DISK_FULL_ERRNOS:  # Detect a disk full condition
            progress_tracker.set_workflow_state(
                "ABORTED: disk full"
            )  # Update the workflow state
            raise DiskSpaceError(
                f"Disk full while saving {destination_file_path}: {storage_os_error}"
            ) from storage_os_error  # Fatal
        raise LocalStorageError(
            f"Failed saving {destination_file_path}: {storage_os_error}"
        ) from storage_os_error  # Retryable error
    except Exception:  # Clean up the partial file on any unexpected exception
        destination_file_path.unlink(missing_ok=True)  # Delete the partial file
        raise  # Re-raise the exception
    finally:  # Always dispose of the APIResponse and close extra tabs
        if (
            download_response is not None
        ):  # Dispose of the Playwright APIResponse memory
            try:  # Dispose quietly
                download_response.dispose()  # Release the buffer
            except PlaywrightError:  # Ignore dispose errors
                pass  # Nothing to do
        single_tab_guard.close_all_extra_tabs()  # Ensure a single tab remains


def export_all_report_formats(
    browser_page: Page,
    browser_context: BrowserContext,
    single_tab_guard: SingleTabGuard,
    settings: AutomationSettings,
    export_base_name: str,
) -> dict[str, Path]:  # Download and validate every format of a rendered report
    """Export every configured format for export_base_name, skipping formats already in the DB or valid on disk."""  # Function docstring
    saved_paths_by_format: dict[str, Path] = {}  # Map of format label to validated Path
    for export_format in EXPORT_FORMATS:  # Visit the Excel and PDF formats
        destination_path = build_export_file_path(
            settings, export_base_name, export_format
        )  # Destination file Path
        existing_problem = find_export_file_problem(
            destination_path, export_format, settings
        )  # Check the DB first, then the local disk
        if existing_problem is None:  # The format is already valid in the DB or on disk
            saved_paths_by_format[export_format.menu_label] = (
                destination_path  # Record the existing valid path
            )
            continue  # Skip downloading this format
        if destination_path.exists():  # Warn when overwriting an invalid local file
            application_logger.warning(
                "Re-downloading invalid %s export (%s): %s",
                export_format.menu_label,
                existing_problem,
                destination_path.name,
            )  # Emit the warning
        export_single_report_format(
            browser_page,
            browser_context,
            single_tab_guard,
            settings,
            export_format,
            destination_path,
        )  # Download the format from the server
        validate_downloaded_export(
            destination_path, export_format, settings
        )  # Validate the file and persist 'valid' in SQLite
        saved_paths_by_format[export_format.menu_label] = (
            destination_path  # Record the newly saved path
        )
        application_logger.info(
            "Exported %s report: %s", export_format.menu_label, destination_path.name
        )  # Log the export
    single_tab_guard.close_all_extra_tabs()  # Sweep any stray tabs
    return saved_paths_by_format  # Return the saved paths map


# ------------------------------------------------------------------------------
# Stage 1, 2 and 3 export workflows
# ------------------------------------------------------------------------------
def require_open_session(
    browser_session: ManagedBrowserSession,
) -> tuple[Page, BrowserContext, SingleTabGuard]:  # Unpack the open session
    """Return the session's page, context and tab guard, or raise if the browser is not open."""  # Function docstring
    if (
        browser_session.primary_page is None
        or browser_session.browser_context is None
        or browser_session.single_tab_guard is None
    ):  # The session is not open
        raise ReportAutomationError(
            "Browser session is not open."
        )  # Raise the automation error
    return (
        browser_session.primary_page,
        browser_session.browser_context,
        browser_session.single_tab_guard,
    )  # Active handles


def export_published_qpl_report(
    browser_session: ManagedBrowserSession, settings: AutomationSettings
) -> Path:  # Stage 1 export
    """Export the Published QPL report only if not already in the DB or valid locally; close the browser when done."""  # Function docstring
    default_base_name = build_export_base_name(
        PUBLISHED_REPORT_LABEL, settings.date_stamp
    )  # Default Published QPL base name
    default_excel_path = build_export_file_path(
        settings, default_base_name, EXCEL_EXPORT_FORMAT
    )  # Expected local Excel path
    if are_all_formats_saved(
        settings, default_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
    ):  # DB first, then local disk
        application_logger.info(
            "Skipping Published QPL report; valid files already exist in DB/local."
        )  # Log the cache hit
        close_browser_when_not_needed(browser_session)  # Ensure the browser is closed
        return default_excel_path  # Return the local Excel path without opening the browser
    try:  # Launch Chromium, download the missing formats, and always close the browser at the end
        ensure_browser_started(browser_session, settings)  # Start Chromium on demand
        browser_page, browser_context, single_tab_guard = require_open_session(
            browser_session
        )  # Unpack the handles
        navigate_to_dla_home_page(browser_page, settings)  # Load the DLA home page
        open_dla_reports_page(browser_page, settings)  # Open the Reports tab
        selected_report_label = select_report_option(
            browser_page, settings.published_report_option_value, settings
        )  # Select the report
        resolved_base_name = build_export_base_name(
            selected_report_label, settings.date_stamp
        )  # Base name from the dropdown label
        if not are_all_formats_saved(
            settings, resolved_base_name
        ):  # Render the report when not already valid
            trigger_and_wait_for_report_render(
                browser_page, settings
            )  # Click Show Report and wait
        saved_paths = export_all_report_formats(
            browser_page,
            browser_context,
            single_tab_guard,
            settings,
            resolved_base_name,
        )  # Export the missing formats (.xlsx and .pdf)
        return saved_paths[
            EXCEL_EXPORT_FORMAT.menu_label
        ]  # Return the path of the validated Excel file
    finally:  # Always close Chromium immediately when Stage 1 finishes
        close_browser_when_not_needed(browser_session)  # Shut down the browser


def export_suppliers_report_for_qpl(
    browser_session: ManagedBrowserSession,
    settings: AutomationSettings,
    target_qpl_number: str,
) -> Path:  # Stage 2 export for one QPL
    """Export 'Suppliers by QPL Number' only if not in the DB or valid locally; close the browser when done."""  # Function docstring
    initial_base_name = build_export_base_name(
        SUPPLIER_REPORT_LABEL, settings.date_stamp, target_qpl_number
    )  # Expected base name
    if are_all_formats_saved(
        settings, initial_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
    ):  # DB first, then local disk
        close_browser_when_not_needed(browser_session)  # Close the browser if open
        return build_export_file_path(
            settings, initial_base_name, EXCEL_EXPORT_FORMAT
        )  # Return the existing Excel path
    try:  # Launch Chromium, export the missing formats, and always close the browser at the end
        ensure_browser_started(browser_session, settings)  # Start Chromium on demand
        browser_page, browser_context, single_tab_guard = require_open_session(
            browser_session
        )  # Unpack the handles
        navigate_to_dla_home_page(browser_page, settings)  # Load the DLA home page
        open_dla_reports_page(browser_page, settings)  # Open the Reports tab
        selected_report_label = select_report_option(
            browser_page, settings.supplier_report_option_value, settings
        )  # Select the report
        resolved_base_name = build_export_base_name(
            selected_report_label, settings.date_stamp, target_qpl_number
        )  # Resolved base name
        resolved_excel_path = build_export_file_path(
            settings, resolved_base_name, EXCEL_EXPORT_FORMAT
        )  # Resolved Excel path
        if are_all_formats_saved(
            settings, resolved_base_name
        ):  # Re-check the DB and disk under the resolved label
            return resolved_excel_path  # Return the path without rendering the report
        submit_search_criteria_and_continue(
            browser_page, target_qpl_number, settings
        )  # Enter the QPL number and click Next Step
        trigger_and_wait_for_report_render(
            browser_page, settings
        )  # Click Show Report and wait
        export_all_report_formats(
            browser_page,
            browser_context,
            single_tab_guard,
            settings,
            resolved_base_name,
        )  # Export Excel and PDF
        return resolved_excel_path  # Return the path of the validated Excel file
    finally:  # Always close Chromium immediately after this QPL
        close_browser_when_not_needed(browser_session)  # Shut down the browser


def find_matching_local_cage_qpl_files(
    settings: AutomationSettings, target_cage_code: str, qpl_option_label: str
) -> bool:  # Disk scan
    """Return True if valid files of every required format for this exact CAGE code and QPL exist locally."""  # Function docstring
    if not settings.output_directory.exists():  # The downloads folder does not exist
        return False  # Directory missing
    for (
        export_format
    ) in (
        REQUIRED_FORMATS_TO_SKIP_SERVER
    ):  # Verify the formats that make a server call unnecessary
        found_valid_file = False  # Whether the current format was found
        for candidate_path in settings.output_directory.glob(
            f"*{export_format.file_extension}"
        ):  # Scan local files with this extension
            if is_cage_report_stem_match(
                candidate_path.stem, target_cage_code, qpl_option_label
            ):  # The stem matches CAGE and QPL
                if (
                    find_export_file_problem(candidate_path, export_format, settings)
                    is None
                ):  # Validate and persist the status in SQLite
                    found_valid_file = True  # Mark the current format satisfied
                    break  # Move to the next format
        if not found_valid_file:  # Missing or invalid file for this format
            return False  # Not all formats are available locally
    return True  # Every required format exists and is valid


def has_local_cage_qpl_exports(
    settings: AutomationSettings,
    selected_report_label: str,
    target_cage_code: str,
    qpl_option_label: str,
) -> bool:  # DB first, then exact file names, then a glob scan
    """Check the DB first, then the local disk, for the required formats of (CAGE code, QPL label)."""  # Function docstring
    if sqlite_state_store is not None and sqlite_state_store.has_cage_qpl_in_db(
        target_cage_code, qpl_option_label
    ):  # Step 1: DB first
        return True  # Cache hit in SQLite
    primary_base_name = build_export_base_name(
        selected_report_label, settings.date_stamp, target_cage_code, qpl_option_label
    )  # Step 2a: canonical file name under the selected report label
    if are_all_formats_saved(
        settings, primary_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
    ):  # Check the DB and disk
        return True  # Found on disk and recorded in the DB
    fallback_base_name = build_export_base_name(
        CAGE_REPORT_LABEL, settings.date_stamp, target_cage_code, qpl_option_label
    )  # Step 2b: fallback file name under CAGE_REPORT_LABEL
    if fallback_base_name != primary_base_name and are_all_formats_saved(
        settings, fallback_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
    ):  # Check the fallback stem when it differs
        return True  # Found under the fallback name
    return find_matching_local_cage_qpl_files(
        settings, target_cage_code, qpl_option_label
    )  # Step 2c: token-matching scan of local files


def export_cage_reports_for_single_cage_code(
    browser_session: ManagedBrowserSession,
    settings: AutomationSettings,
    target_cage_code: str,
) -> int:  # Stage 3 export for one CAGE code
    """Check the DB and disk first; launch the browser and query the server only for missing QPL exports."""  # Function docstring
    cached_qpl_labels = (
        sqlite_state_store.get_cage_qpl_labels(target_cage_code)
        if sqlite_state_store is not None
        else None
    )  # Step 1: cached QPL dropdown options of this CAGE code
    if (
        cached_qpl_labels is not None
    ):  # The QPL lookup is already in the DB (even an empty one)
        capped_cached_labels = cached_qpl_labels[
            : settings.max_qpl_choices_per_cage_code
        ]  # Apply the per-CAGE cap
        if all(
            has_local_cage_qpl_exports(
                settings, CAGE_REPORT_LABEL, target_cage_code, cached_label
            )
            for cached_label in capped_cached_labels
        ):  # Every QPL option already has its files in the DB or on disk
            application_logger.info(
                "Skipping CAGE code %s; all %d cached QPL exports already exist in DB/local.",
                target_cage_code,
                len(capped_cached_labels),
            )  # Log the complete cache hit
            close_browser_when_not_needed(browser_session)  # Ensure Chromium is closed
            return len(
                capped_cached_labels
            )  # Return the count without opening the browser

    try:  # Step 3: launch Chromium only when the dropdown is uncached or an export is missing
        ensure_browser_started(browser_session, settings)  # Launch Chromium on demand
        browser_page, browser_context, single_tab_guard = require_open_session(
            browser_session
        )  # Unpack the handles

        def open_qpl_dropdown_for_cage_code() -> (
            tuple[str, Locator]
        ):  # Helper navigating to ddlQpl for the target CAGE code
            navigate_to_dla_home_page(browser_page, settings)  # Load the DLA home page
            open_dla_reports_page(browser_page, settings)  # Click the Reports tab
            report_label = select_report_option(
                browser_page, settings.cage_report_option_value, settings
            )  # Select the CAGE report
            submit_search_criteria_and_continue(
                browser_page, target_cage_code, settings
            )  # Enter the CAGE code and click Next Step
            dropdown_locator = wait_for_element_visible(
                browser_page.locator(f"#{QPL_CHOICE_SELECT_ELEMENT_ID}"),
                "QPL dropdown (ddlQpl)",
                settings.element_timeout_milliseconds,
            )  # Wait for the ddlQpl dropdown
            return (
                report_label,
                dropdown_locator,
            )  # Return the report label and the dropdown Locator

        selected_report_label, qpl_dropdown_locator = (
            open_qpl_dropdown_for_cage_code()
        )  # Navigate to the QPL dropdown
        raw_option_entries = qpl_dropdown_locator.evaluate(
            OPTION_DETAILS_SCRIPT
        )  # Read all <option> items of ddlQpl
        selectable_option_entries = [
            option_entry
            for option_entry in raw_option_entries
            if str(option_entry["value"]).strip()
            and not str(option_entry["label"]).startswith("--")
        ][
            : settings.max_qpl_choices_per_cage_code
        ]  # Drop '-- Select --' placeholders and apply the cap
        application_logger.debug(
            "CAGE %s has %d selectable QPL option(s).",
            target_cage_code,
            len(selectable_option_entries),
        )  # Log
        if not selectable_option_entries:  # The CAGE code has no associated QPLs
            application_logger.warning(
                "No QPL entries available for CAGE code %s.", target_cage_code
            )  # Emit the warning
            if (
                sqlite_state_store is not None
            ):  # Remember in the DB that this CAGE code has no QPLs
                sqlite_state_store.save_cage_qpl_labels(
                    target_cage_code, []
                )  # Store the empty lookup so Chrome is not used for it again
            return 0  # Zero QPLs handled
        if (
            sqlite_state_store is not None
        ):  # Persist the QPL dropdown options of this CAGE code
            sqlite_state_store.save_cage_qpl_labels(
                target_cage_code,
                [
                    str(option_entry["label"])
                    for option_entry in selectable_option_entries
                ],
            )  # Save the labels in cage_qpl_options

        handled_qpl_count = 0  # Counter of processed QPL options
        page_is_on_fresh_qpl_dropdown = (
            True  # Whether the browser is on the ddlQpl selection screen
        )
        for (
            option_entry
        ) in selectable_option_entries:  # Visit every QPL option of this CAGE code
            send_run_heartbeat()  # Check the abort status
            qpl_option_label = str(option_entry["label"])  # The QPL label text
            if has_local_cage_qpl_exports(
                settings, selected_report_label, target_cage_code, qpl_option_label
            ):  # DB first, then disk
                handled_qpl_count += 1  # Count the cached QPL
                continue  # Skip the server request for this QPL
            ensure_browser_started(
                browser_session, settings
            )  # Ensure the browser is running
            browser_page, browser_context, single_tab_guard = require_open_session(
                browser_session
            )  # Unpack the handles
            if (
                not page_is_on_fresh_qpl_dropdown
            ):  # Re-open the ddlQpl page after a previous report render
                _, qpl_dropdown_locator = (
                    open_qpl_dropdown_for_cage_code()
                )  # Navigate back to ddlQpl
            page_is_on_fresh_qpl_dropdown = (
                False  # The current iteration consumes the dropdown page
            )
            cage_qpl_base_name = build_export_base_name(
                selected_report_label,
                settings.date_stamp,
                target_cage_code,
                qpl_option_label,
            )  # Deterministic file name stem for (CAGE, QPL)
            qpl_dropdown_locator.select_option(
                value=str(option_entry["value"])
            )  # Select the QPL option in ddlQpl
            wait_for_ajax_postback_idle(
                browser_page, settings
            )  # Wait for the postback after the QPL selection
            trigger_and_wait_for_report_render(
                browser_page, settings
            )  # Click Show Report and wait for the render
            export_all_report_formats(
                browser_page,
                browser_context,
                single_tab_guard,
                settings,
                cage_qpl_base_name,
            )  # Export Excel and PDF
            handled_qpl_count += 1  # Increment the handled QPL count
        return handled_qpl_count  # Return the total QPLs processed for this CAGE code
    finally:  # Always close Chromium immediately when the CAGE code is done
        close_browser_when_not_needed(browser_session)  # Shut down the browser


def export_nsn_report_for_nsn(
    browser_session: ManagedBrowserSession,
    settings: AutomationSettings,
    target_nsn: str,
) -> Path:  # Stage 4 export
    """Export 'Government Designation by NSN' for one NSN only if not in the DB or valid locally; close the browser when done."""  # Function docstring
    nsn_base_name = build_export_base_name(
        NSN_REPORT_LABEL, settings.date_stamp, target_nsn
    )  # Deterministic file name stem
    nsn_excel_path = build_export_file_path(
        settings, nsn_base_name, EXCEL_EXPORT_FORMAT
    )  # Expected Excel path
    if are_all_formats_saved(
        settings, nsn_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
    ):  # DB first, then local disk
        close_browser_when_not_needed(browser_session)  # Close the browser if open
        return nsn_excel_path  # Return the existing Excel path
    try:  # Launch Chromium, export the missing formats, and always close the browser at the end
        ensure_browser_started(browser_session, settings)  # Start Chromium on demand
        browser_page, browser_context, single_tab_guard = require_open_session(
            browser_session
        )  # Unpack the handles
        navigate_to_dla_home_page(browser_page, settings)  # Load the DLA home page
        open_dla_reports_page(browser_page, settings)  # Open the Reports tab
        select_report_option_by_label(
            browser_page, settings.nsn_report_option_label, settings
        )  # Select Government Designation by NSN
        submit_report_criteria_and_continue(
            browser_page, target_nsn, "NSN", settings
        )  # Enter the NSN
        trigger_and_wait_for_report_render(
            browser_page, settings
        )  # Click Show Report and wait
        export_all_report_formats(
            browser_page, browser_context, single_tab_guard, settings, nsn_base_name
        )  # Export Excel and PDF
        return nsn_excel_path  # Return the path of the validated Excel file
    except (
        ReportAutomationError
    ) as export_error:  # Explain the failure before the retry logic sees it
        log_page_diagnostics(
            browser_session.primary_page, f"Stage 4 NSN {target_nsn}: {export_error}"
        )  # Dump the page
        raise  # Let the retry logic decide
    finally:  # Always close Chromium immediately after this NSN
        close_browser_when_not_needed(browser_session)  # Shut down the browser


def export_designation_report_for_designation(
    browser_session: ManagedBrowserSession,
    settings: AutomationSettings,
    target_designation: str,
    file_token: str,
) -> Path:  # Stage 5 export
    """Export 'Manufacturers by Govt Designation' for one designation only if not in the DB or valid locally; close the browser when done."""  # Function docstring
    designation_base_name = build_export_base_name(
        DESIGNATION_REPORT_LABEL, settings.date_stamp, file_token
    )  # Deterministic file name stem
    designation_excel_path = build_export_file_path(
        settings, designation_base_name, EXCEL_EXPORT_FORMAT
    )  # Expected Excel path
    if are_all_formats_saved(
        settings, designation_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
    ):  # DB first, then local disk
        close_browser_when_not_needed(browser_session)  # Close the browser if open
        return designation_excel_path  # Return the existing Excel path
    try:  # Launch Chromium, export the missing formats, and always close the browser at the end
        ensure_browser_started(browser_session, settings)  # Start Chromium on demand
        browser_page, browser_context, single_tab_guard = require_open_session(
            browser_session
        )  # Unpack the handles
        navigate_to_dla_home_page(browser_page, settings)  # Load the DLA home page
        open_dla_reports_page(browser_page, settings)  # Open the Reports tab
        select_report_option_by_label(
            browser_page, settings.designation_report_option_label, settings
        )  # Select Manufacturers by Govt Designation
        submit_designation_criteria_and_continue(
            browser_page, target_designation, settings
        )  # Enter the designation wherever the page wants it
        trigger_and_wait_for_report_render(
            browser_page, settings
        )  # Click Show Report and wait
        export_all_report_formats(
            browser_page,
            browser_context,
            single_tab_guard,
            settings,
            designation_base_name,
        )  # Export Excel and PDF
        return designation_excel_path  # Return the path of the validated Excel file
    except (
        ReportAutomationError
    ) as export_error:  # Explain the failure before the retry logic sees it
        log_page_diagnostics(
            browser_session.primary_page,
            f"Stage 5 designation {target_designation!r}: {export_error}",
        )  # Dump the page
        raise  # Let the retry logic decide
    finally:  # Always close Chromium immediately after this designation
        close_browser_when_not_needed(browser_session)  # Shut down the browser


# ------------------------------------------------------------------------------
# Worker pool
# ------------------------------------------------------------------------------
def run_stage_with_worker_pool(
    stage_name: str,
    item_labels: list[str],
    process_item: Callable[[str, WorkerSlot], bool],
    settings: AutomationSettings,
) -> list[str]:  # Process a list of stage items across isolated worker threads
    """Process item_labels with up to N worker threads (each with its own browser); return failed labels."""  # Function docstring
    if not item_labels:  # Return immediately when the stage has no items
        return []  # No failed items
    pending_items: "queue.Queue[tuple[int, str]]" = (
        queue.Queue()
    )  # Thread-safe first-in-first-out work queue
    for item_position, item_label in enumerate(
        item_labels, start=1
    ):  # Enqueue (1-based position, label) tuples
        pending_items.put((item_position, item_label))  # Push the item onto the queue
    total_items = len(item_labels)  # Total work count
    failed_labels: list[str] = []  # Collected failed item labels
    failed_labels_lock = threading.Lock()  # Lock protecting failed_labels
    worker_count = max(
        1, min(settings.max_concurrent_workers, total_items)
    )  # Never more workers than items
    application_logger.info(
        "Stage %r: %d item(s) with %d worker(s).", stage_name, total_items, worker_count
    )  # Log the launch summary

    def worker_main(
        worker_index: int,
    ) -> None:  # Entry point executed by each worker thread
        worker_slot: WorkerSlot | None = (
            None  # Lazily created per-thread Playwright and browser slot
        )
        try:  # Pull items until the queue is empty or the abort event fires
            sleep_with_heartbeat(
                worker_index * settings.worker_start_stagger_seconds
            )  # Stagger the worker startup
            while True:  # Loop over the pending queue items
                send_run_heartbeat()  # Check the global abort flag
                try:  # Pop the next item without blocking
                    item_position, item_label = (
                        pending_items.get_nowait()
                    )  # Fetch the next work item
                except queue.Empty:  # The queue is exhausted
                    application_logger.debug(
                        "Worker %d: no more items.", worker_index + 1
                    )  # Log the exit
                    return  # Exit the worker cleanly
                if (
                    worker_slot is None
                ):  # Create the worker's dedicated Playwright driver slot on the first item
                    worker_slot = WorkerSlot(settings)  # Initialize the WorkerSlot
                application_logger.info(
                    "[%s] Processing %s (%d/%d).",
                    stage_name,
                    item_label,
                    item_position,
                    total_items,
                )  # Log the item
                try:  # Run the item; an unexpected bug in one item must not throw away the whole run
                    item_succeeded = process_item(
                        item_label, worker_slot
                    )  # Execute the item handler
                except (
                    FatalAutomationError
                ):  # A deliberate stop (outage, disk full, abort)
                    raise  # Let the outer handler stop the run
                except (
                    Exception
                ) as unexpected_item_error:  # Anything else is a problem with this one item only
                    application_logger.exception(
                        "Unexpected error while processing %s %s; marking it failed and continuing.",
                        stage_name,
                        item_label,
                    )  # Log with the traceback
                    item_succeeded = False  # Count the item as failed
                    try:  # Record the failure and close the browser without hiding the original problem
                        progress_tracker.finish_stage_item(
                            stage_name,
                            "failed",
                            item_label=item_label,
                            error_message=f"unexpected error: {unexpected_item_error!r}",
                        )  # Persist the failure in SQLite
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
                if not item_succeeded:  # Record failed items
                    with failed_labels_lock:  # Synchronize the append to failed_labels
                        failed_labels.append(item_label)  # Record the failed item
                progress_tracker.publish_progress()  # Log the one-line progress report
        except (
            BaseException
        ) as worker_error:  # Broadcast any fatal or unhandled worker exception
            register_fatal_error(
                worker_error
            )  # Record the error and set the abort event
        finally:  # Always shut down this worker's browser and Playwright driver on exit
            if worker_slot is not None:  # Check whether a WorkerSlot was created
                worker_slot.shutdown()  # Close the browser and stop Playwright

    worker_threads = [
        threading.Thread(
            target=worker_main, args=(worker_index,), name=f"worker-{worker_index + 1}"
        )
        for worker_index in range(worker_count)
    ]  # Instantiate the worker threads
    for worker_thread in worker_threads:  # Start all worker threads
        worker_thread.start()  # Launch the thread
    try:  # Join the worker threads in short slices so Ctrl+C and SIGTERM stay responsive
        while any(
            worker_thread.is_alive() for worker_thread in worker_threads
        ):  # Loop while any worker runs
            for worker_thread in worker_threads:  # Poll each worker thread
                worker_thread.join(timeout=0.5)  # Wait up to 0.5 seconds per thread
    except (
        BaseException
    ):  # On KeyboardInterrupt or a signal, abort the workers and join them gracefully
        abort_event.set()  # Tell all workers to stop
        for (
            worker_thread
        ) in (
            worker_threads
        ):  # Wait up to 5 seconds per worker for a clean browser teardown
            worker_thread.join(timeout=5.0)  # Bounded join
        raise  # Re-raise the interrupt exception
    if (
        first_fatal_error is not None
    ):  # Re-raise the originating fatal exception in the main thread
        raise first_fatal_error  # Propagate the fatal error
    return failed_labels  # Return the failed items


def export_all_supplier_qpl_reports(
    settings: AutomationSettings, qpl_number_list: list[str]
) -> list[str]:  # Stage 2 orchestrator
    """Export supplier reports for every QPL number with the worker pool; return the QPL numbers that failed."""  # Function docstring

    def process_single_qpl_item(
        qpl_number_value: str, worker_slot: WorkerSlot
    ) -> bool:  # Process one QPL item
        qpl_base_name = build_export_base_name(
            SUPPLIER_REPORT_LABEL, settings.date_stamp, qpl_number_value
        )  # Deterministic base name
        return process_workflow_item(
            SUPPLIER_STAGE,
            qpl_number_value,
            are_all_formats_saved(
                settings, qpl_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
            ),
            lambda: export_suppliers_report_for_qpl(
                worker_slot.browser_session, settings, qpl_number_value
            ),
            worker_slot.browser_session,
            settings,
        )  # Run the gatekeeper (DB or disk skip, or a server fetch)

    pending_qpl_numbers: list[str] = []  # QPL numbers the DB cannot confirm as finished
    for qpl_number_value in qpl_number_list:  # DB-only pass over every QPL number
        qpl_base_name = build_export_base_name(
            SUPPLIER_REPORT_LABEL, settings.date_stamp, qpl_number_value
        )  # Deterministic base name
        supplier_data_in_db = (
            sqlite_state_store is not None
            and sqlite_state_store.is_supplier_parsed(qpl_number_value)
        ) or are_all_formats_recorded_in_db(
            settings, qpl_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
        )  # Parsed data or a recorded valid Excel
        if not supplier_data_in_db:  # Not known to the DB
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
    application_logger.info(
        "Stage %r: %d of %d item(s) already complete in DB; %d left for the browser.",
        SUPPLIER_STAGE,
        len(qpl_number_list) - len(pending_qpl_numbers),
        len(qpl_number_list),
        len(pending_qpl_numbers),
    )  # Report how much work the DB already covers
    return run_stage_with_worker_pool(
        SUPPLIER_STAGE, pending_qpl_numbers, process_single_qpl_item, settings
    )  # Run Stage 2 (no workers start when nothing is pending)


def export_all_cage_code_reports(
    settings: AutomationSettings, cage_code_list: list[str]
) -> list[str]:  # Stage 3 orchestrator
    """Export CAGE reports for every CAGE code with the worker pool; return the CAGE codes that failed."""  # Function docstring

    def process_single_cage_item(
        cage_code_value: str, worker_slot: WorkerSlot
    ) -> bool:  # Process one CAGE code item
        cached_qpl_labels = (
            sqlite_state_store.get_cage_qpl_labels(cage_code_value)
            if sqlite_state_store is not None
            else None
        )  # Step 1: cached QPL dropdown choices of this CAGE code
        already_complete_in_db_or_disk = cached_qpl_labels is not None and all(
            has_local_cage_qpl_exports(
                settings, CAGE_REPORT_LABEL, cage_code_value, cached_label
            )
            for cached_label in cached_qpl_labels[
                : settings.max_qpl_choices_per_cage_code
            ]
        )  # The lookup exists and every export is valid in the DB or on disk
        return process_workflow_item(
            CAGE_STAGE,
            cage_code_value,
            already_complete_in_db_or_disk,
            lambda: export_cage_reports_for_single_cage_code(
                worker_slot.browser_session, settings, cage_code_value
            ),
            worker_slot.browser_session,
            settings,
            item_time_cap_seconds=float(settings.cage_code_max_seconds),
        )  # Run the gatekeeper with the 30 minute cap per CAGE code

    token_index = (
        sqlite_state_store.load_valid_export_token_index()
        if sqlite_state_store is not None
        else {}
    )  # One DB scan of every valid export, reused for all CAGE codes
    pending_cage_codes: list[str] = []  # CAGE codes the DB cannot confirm as finished
    for cage_position, cage_code_value in enumerate(
        cage_code_list
    ):  # DB-only pass over every CAGE code
        if cage_position % 100 == 0:  # Check for aborts now and then during a long pass
            send_run_heartbeat()  # Honor aborts
        known_qpl_labels = (
            sqlite_state_store.get_cage_qpl_labels(cage_code_value)
            if sqlite_state_store is not None
            else None
        )  # QPL labels already looked up for this CAGE code
        if known_qpl_labels is not None and are_cage_exports_complete_in_index(
            token_index,
            cage_code_value,
            known_qpl_labels[: settings.max_qpl_choices_per_cage_code],
        ):  # The lookup is done and every export is recorded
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
    application_logger.info(
        "Stage %r: %d of %d item(s) already complete in DB; %d left for the browser.",
        CAGE_STAGE,
        len(cage_code_list) - len(pending_cage_codes),
        len(cage_code_list),
        len(pending_cage_codes),
    )  # Report how much work the DB already covers
    return run_stage_with_worker_pool(
        CAGE_STAGE, pending_cage_codes, process_single_cage_item, settings
    )  # Run Stage 3


def export_all_nsn_reports(
    settings: AutomationSettings, nsn_list: list[str]
) -> list[str]:  # Stage 4 orchestrator
    """Export the NSN report for every NSN in the list with the worker pool; return the NSNs that failed."""  # Function docstring

    def process_single_nsn_item(
        nsn_value: str, worker_slot: WorkerSlot
    ) -> bool:  # Process one NSN item
        nsn_base_name = build_export_base_name(
            NSN_REPORT_LABEL, settings.date_stamp, nsn_value
        )  # Deterministic base name
        return process_workflow_item(
            NSN_STAGE,
            nsn_value,
            are_all_formats_saved(
                settings, nsn_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
            ),
            lambda: export_nsn_report_for_nsn(
                worker_slot.browser_session, settings, nsn_value
            ),
            worker_slot.browser_session,
            settings,
        )  # Run the gatekeeper (DB or disk skip, or a server fetch)

    pending_nsns: list[str] = []  # NSNs the DB cannot confirm as finished
    for nsn_value in nsn_list:  # DB-only pass over every NSN
        nsn_base_name = build_export_base_name(
            NSN_REPORT_LABEL, settings.date_stamp, nsn_value
        )  # Deterministic base name
        if not are_all_formats_recorded_in_db(
            settings, nsn_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
        ):  # Not known to the DB
            pending_nsns.append(nsn_value)  # Let a worker check the disk or fetch it
            continue  # Next NSN
        if sqlite_state_store is not None:  # Record the data source for this NSN
            sqlite_state_store.record_data_source(
                NSN_STAGE, nsn_value, "db", "valid Excel already in SQLite"
            )  # Source = DB
        progress_tracker.finish_stage_item(
            NSN_STAGE, "skipped", item_label=nsn_value
        )  # Count it as skipped
    application_logger.info(
        "Stage %r: %d of %d item(s) already complete in DB; %d left for the browser.",
        NSN_STAGE,
        len(nsn_list) - len(pending_nsns),
        len(nsn_list),
        len(pending_nsns),
    )  # Report how much work the DB already covers
    return run_stage_with_worker_pool(
        NSN_STAGE, pending_nsns, process_single_nsn_item, settings
    )  # Run Stage 4 (no workers start when nothing is pending)


def export_all_designation_reports(
    settings: AutomationSettings, designation_entries: list[tuple[str, str]]
) -> list[str]:  # Stage 5 orchestrator
    """Export the designation report once per unique designation with the worker pool; return the designations that failed."""  # Function docstring
    file_token_by_designation = dict(
        designation_entries
    )  # Designation text -> file name token (the list is already unique)

    def process_single_designation_item(
        designation_value: str, worker_slot: WorkerSlot
    ) -> bool:  # Process one designation item
        designation_base_name = build_export_base_name(
            DESIGNATION_REPORT_LABEL,
            settings.date_stamp,
            file_token_by_designation[designation_value],
        )  # Base name
        return process_workflow_item(
            DESIGNATION_STAGE,
            designation_value,
            are_all_formats_saved(
                settings, designation_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
            ),
            lambda: export_designation_report_for_designation(
                worker_slot.browser_session,
                settings,
                designation_value,
                file_token_by_designation[designation_value],
            ),
            worker_slot.browser_session,
            settings,
        )  # Run the gatekeeper (DB or disk skip, or a server fetch)

    pending_designations: list[str] = (
        []
    )  # Designations the DB cannot confirm as finished
    for (
        designation_value,
        file_token,
    ) in designation_entries:  # DB-only pass over every designation
        designation_base_name = build_export_base_name(
            DESIGNATION_REPORT_LABEL, settings.date_stamp, file_token
        )  # Deterministic base name
        if not are_all_formats_recorded_in_db(
            settings, designation_base_name, REQUIRED_FORMATS_TO_SKIP_SERVER
        ):  # Not known to the DB
            pending_designations.append(
                designation_value
            )  # Let a worker check the disk or fetch it
            continue  # Next designation
        if (
            sqlite_state_store is not None
        ):  # Record the data source for this designation
            sqlite_state_store.record_data_source(
                DESIGNATION_STAGE,
                designation_value,
                "db",
                "valid Excel already in SQLite",
            )  # Source = DB
        progress_tracker.finish_stage_item(
            DESIGNATION_STAGE, "skipped", item_label=designation_value
        )  # Count it as skipped
    application_logger.info(
        "Stage %r: %d of %d item(s) already complete in DB; %d left for the browser.",
        DESIGNATION_STAGE,
        len(designation_entries) - len(pending_designations),
        len(designation_entries),
        len(pending_designations),
    )  # Report how much work the DB already covers
    failed_designations = run_stage_with_worker_pool(
        DESIGNATION_STAGE,
        pending_designations,
        process_single_designation_item,
        settings,
    )  # Run Stage 5
    missing_designations = [
        designation_value
        for designation_value, file_token in designation_entries
        if not are_all_formats_recorded_in_db(
            settings,
            build_export_base_name(
                DESIGNATION_REPORT_LABEL, settings.date_stamp, file_token
            ),
            REQUIRED_FORMATS_TO_SKIP_SERVER,
        )
    ]  # Reconciliation: designations in the list that still have no valid export
    application_logger.info(
        "Designation reconciliation: %d in list, %d exported, %d without a valid export%s.",
        len(designation_entries),
        len(designation_entries) - len(missing_designations),
        len(missing_designations),
        f" (first 20: {missing_designations[:20]})" if missing_designations else "",
    )  # Log the reconciliation
    return failed_designations  # Return the failed designations


# ------------------------------------------------------------------------------
# Signal handling, workflow orchestration, and the command line entry point
# ------------------------------------------------------------------------------
def register_termination_signal_handlers() -> (
    None
):  # Register clean termination handlers for SIGINT, SIGTERM, SIGBREAK, and SIGHUP
    """Convert Ctrl+C/SIGTERM/SIGBREAK into KeyboardInterrupt for clean cleanup and ignore SIGHUP."""  # Function docstring
    received_signal_count = [0]  # Mutable counter shared with the handler

    def handle_termination_signal(
        received_signal_number: int, _current_frame: object
    ) -> None:  # Handler setting the abort event
        received_signal_count[
            0
        ] += 1  # Count signals so cleanup is not interrupted by key repeats
        application_logger.warning(
            "Received signal %s (#%d); stopping cleanly.",
            received_signal_number,
            received_signal_count[0],
        )  # Log
        abort_event.set()  # Tell all worker threads to stop
        if (
            received_signal_count[0] == 2
        ):  # A second signal is ignored so the DB lock row can be removed
            return  # Ignore the repeat while cleanup runs
        raise KeyboardInterrupt  # The first signal starts the clean shutdown through the finally blocks

    for termination_signal_name in (
        "SIGINT",
        "SIGTERM",
        "SIGBREAK",
    ):  # Install the handler on Ctrl+C, SIGTERM, and Windows SIGBREAK
        resolved_signal_number = getattr(
            signal, termination_signal_name, None
        )  # Look up the signal constant
        if resolved_signal_number is not None:  # Check platform support
            try:  # Register the handler
                signal.signal(
                    resolved_signal_number, handle_termination_signal
                )  # Bind the signal handler
            except (
                ValueError,
                OSError,
            ):  # Ignore when called outside the main thread or unsupported
                pass  # Nothing to do
    hangup_signal_number = getattr(
        signal, "SIGHUP", None
    )  # Look up the POSIX SIGHUP constant
    if (
        hangup_signal_number is not None
    ):  # Ignore SIGHUP so background SSH disconnects do not kill long runs
        try:  # Set SIG_IGN
            signal.signal(
                hangup_signal_number, signal.SIG_IGN
            )  # Ignore the hangup signal
        except (ValueError, OSError):  # Ignore on unsupported environments
            pass  # Nothing to do


def execute_automation_with_guards(
    settings: AutomationSettings,
) -> int:  # Manage the DB run lock, the SQLite DB, and the workflow
    """Open SQLite, take the DB run lock, run preflight checks and the workflow, and always release everything."""  # Function docstring
    global sqlite_state_store  # Declare the module global
    ensure_output_directory(
        settings.output_directory
    )  # Create the downloads directory when absent
    state_database_store = SqliteStateStore(
        settings.output_directory / SQLITE_DATABASE_FILE_NAME
    )  # Open qpl_exporter.sqlite
    sqlite_state_store = state_database_store  # Publish the active DB store globally
    lock_acquired = False  # Whether this process owns the run lock
    try:  # Take the lock, run, and always clean up
        state_database_store.acquire_db_run_lock(
            RUN_LOCK_NAME
        )  # Write 'locked' to SQLite first (raises when a live run holds it)
        lock_acquired = True  # This process owns the lock now
        state_database_store.start_run()  # Insert the workflow_runs record
        progress_tracker.set_workflow_state(
            "PREPARING: checking folder and disk space"
        )  # Startup state
        progress_tracker.start_periodic_reports(
            float(settings.progress_report_interval_seconds)
        )  # Log the progress line from start to finish
        verify_output_directory_writable(
            settings
        )  # Verify read/write access to the output directory
        verify_available_disk_space(settings)  # Verify the minimum free disk space
        progress_tracker.set_workflow_state(
            "PREPARING: validating local files"
        )  # Startup state
        register_local_exports_in_db(
            settings
        )  # Record every valid local .xlsx/.pdf in SQLite so decisions never need the browser
        progress_tracker.set_workflow_state(
            "PREPARING: indexing workbooks"
        )  # Startup state
        indexed_count = index_all_xlsx_files_to_sqlite(
            settings
        )  # Index any existing local .xlsx files into the DB
        if indexed_count:  # Log the indexed file count when non-zero
            application_logger.info(
                "Indexed %d local .xlsx file(s) into SQLite.", indexed_count
            )  # Emit the info log
        progress_tracker.set_workflow_state(
            "PREPARING: parsing designations and NSNs"
        )  # Startup state
        extract_designations_and_nsns(
            settings
        )  # Parse every local CAGE report into designation/NSN records (no browser)
        return run_export_workflow(settings)  # Execute all five stages
    finally:  # Always remove the DB lock row, then close the single SQLite DB file
        progress_tracker.stop_periodic_reports()  # Stop the periodic progress line first
        try:  # Remove the lock row first, even after Ctrl+C
            if lock_acquired:  # Only touch the lock when we own it
                for _removal_attempt in range(
                    2
                ):  # A second interrupt during the removal gets one retry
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
            try:  # Close the SQLite connection cleanly
                state_database_store.close_connection(
                    compact=lock_acquired
                )  # VACUUM only when we owned the lock
            finally:  # Clear the global reference
                sqlite_state_store = None  # Reset the global pointer


def run_published_qpl_stage(
    settings: AutomationSettings,
) -> list[str]:  # Stage 1: obtain the list of QPL numbers
    """Return the QPL numbers: from SQLite, else from a valid local Published QPL file, else from the server."""  # Function docstring
    progress_tracker.set_stage_total(
        PUBLISHED_STAGE, 1
    )  # Stage 1 has one master report
    published_base_name = build_export_base_name(
        PUBLISHED_REPORT_LABEL, settings.date_stamp
    )  # Published QPL file name stem
    stored_qpl_numbers = (
        sqlite_state_store.get_all_qpl_numbers()
        if sqlite_state_store is not None
        else []
    )  # Step 1: QPL numbers stored in SQLite
    published_excel_path = build_export_file_path(
        settings, published_base_name, EXCEL_EXPORT_FORMAT
    )  # Expected local Excel path
    published_export_result: object = (
        published_excel_path  # Replaced by the server export result when a download happens
    )
    if (
        stored_qpl_numbers
    ):  # The QPL list is already in the DB, so no file and no server are needed
        if sqlite_state_store is not None:  # Record the data source
            sqlite_state_store.record_data_source(
                PUBLISHED_STAGE,
                PUBLISHED_REPORT_LABEL,
                "db",
                f"{len(stored_qpl_numbers)} QPL number(s) already in SQLite",
            )  # Source = DB
        progress_tracker.finish_stage_item(
            PUBLISHED_STAGE, "skipped", item_label=PUBLISHED_REPORT_LABEL
        )  # Mark Stage 1 skipped
        return stored_qpl_numbers  # Nothing else to do
    if (
        find_export_file_problem(published_excel_path, EXCEL_EXPORT_FORMAT, settings)
        is None
    ):  # Step 2: a valid local Excel exists
        if sqlite_state_store is not None:  # Record the data source
            sqlite_state_store.record_data_source(
                PUBLISHED_STAGE,
                PUBLISHED_REPORT_LABEL,
                "local_file",
                "valid local Excel; QPL numbers will be parsed into SQLite",
            )  # Source = local file
        progress_tracker.finish_stage_item(
            PUBLISHED_STAGE, "skipped", item_label=PUBLISHED_REPORT_LABEL
        )  # Mark Stage 1 skipped
    else:  # Step 3: fetch the Published QPL from the server using a temporary WorkerSlot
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
        stage_one_slot = WorkerSlot(settings)  # Temporary Playwright and browser slot
        try:  # Run Stage 1 with the retry wrapper and always shut down the slot
            stage_one_session = stage_one_slot.browser_session  # Reference the session
            try:  # Execute export_published_qpl_report with recovery
                published_export_result, published_attempts_used = (
                    execute_with_recovery(
                        PUBLISHED_STAGE,
                        PUBLISHED_REPORT_LABEL,
                        "Published QPL report",
                        lambda: export_published_qpl_report(
                            stage_one_session, settings
                        ),
                        stage_one_session,
                        settings,
                    )
                )  # Run with retries
            except (
                ReportAutomationError
            ) as published_failure_error:  # Without this report nothing else can run
                progress_tracker.finish_stage_item(
                    PUBLISHED_STAGE,
                    "failed",
                    item_label=PUBLISHED_REPORT_LABEL,
                    error_message=str(published_failure_error),
                )  # Record the failure
                raise  # Re-raise the Stage 1 failure
            progress_tracker.finish_stage_item(
                PUBLISHED_STAGE,
                "completed",
                item_label=PUBLISHED_REPORT_LABEL,
                attempt_count=published_attempts_used,
            )  # Record the completion
        finally:  # Shut down the Stage 1 browser and Playwright driver immediately
            stage_one_slot.shutdown()  # Release the browser resources
    if not isinstance(published_export_result, Path):  # Verify the result is a path
        raise ReportAutomationError(
            "Published QPL export did not return a file path."
        )  # Unexpected return type
    index_all_xlsx_files_to_sqlite(
        settings
    )  # Index the Published QPL .xlsx rows into SQLite
    parsed_qpl_numbers = extract_distinct_column_values(
        published_export_result, settings.qpl_header_pattern, "QPL number", settings
    )  # Parse QPL numbers (from DB rows when indexed)
    verify_reported_record_count(
        published_export_result, settings, len(parsed_qpl_numbers)
    )  # Cross-check the workbook record count footer
    if sqlite_state_store is not None:  # Store every QPL number as its own DB record
        sqlite_state_store.save_qpl_numbers(
            parsed_qpl_numbers, published_export_result
        )  # Save to qpl_numbers
    return parsed_qpl_numbers  # Return the parsed QPL numbers


def run_guarded_stage(
    settings: AutomationSettings, stage_name: str, stage_runner: Callable[[], list[str]]
) -> list[str]:  # Run one stage so that an error in it can never skip the next stage
    """Run stage_runner inside stage banners; only fatal errors propagate, other errors are logged and counted."""  # Function docstring
    progress_tracker.begin_stage(stage_name)  # Announce the stage
    try:  # Run the stage
        failed_items = stage_runner()  # Process every item of the stage
    except (
        FatalAutomationError
    ):  # Deliberate stops (outage, disk full, abort) must stop the run
        raise  # Propagate
    except (
        ReportAutomationError,
        PlaywrightError,
    ) as stage_error:  # Anything else only fails this stage
        application_logger.exception(
            "Stage %r failed with an error; continuing with the next stage.", stage_name
        )  # Log with the traceback
        failed_items = [f"<stage error: {stage_error}>"]  # Count the stage as failed
    index_all_xlsx_files_to_sqlite(
        settings
    )  # Index the newly downloaded .xlsx files into SQLite
    progress_tracker.end_stage(stage_name)  # Announce the end of the stage
    return failed_items  # Return the failed items


def run_nsn_and_designation_stages(
    settings: AutomationSettings,
) -> tuple[list[str], list[str]]:  # Run Stage 4 completely, then Stage 5
    """Load both lists, publish both totals up front, export every NSN report first, then every designation report."""  # Function docstring
    nsn_list = (
        sqlite_state_store.get_all_nsn_numbers()
        if sqlite_state_store is not None
        else []
    )  # Stage 4 input
    designation_entries = (
        sqlite_state_store.get_all_government_designations()
        if sqlite_state_store is not None
        else []
    )  # Stage 5 input
    application_logger.info(
        "Stage 4 and 5 inputs: %d NSN(s), %d unique designation(s).",
        len(nsn_list),
        len(designation_entries),
    )  # Log the inputs
    if not nsn_list:  # Nothing for Stage 4
        application_logger.warning(
            "The NSN list in SQLite is empty; Stage 4 has nothing to export."
        )  # Warn
    if not designation_entries:  # Nothing for Stage 5
        application_logger.warning(
            "The designation list in SQLite is empty; Stage 5 has nothing to export. Designation data summary: %s",
            (
                sqlite_state_store.get_designation_summary()
                if sqlite_state_store is not None
                else {}
            ),
        )  # Warn with the DB totals
    progress_tracker.set_stage_total(
        NSN_STAGE, len(nsn_list)
    )  # Set the Stage 4 total now
    progress_tracker.set_stage_total(
        DESIGNATION_STAGE, len(designation_entries)
    )  # Set the Stage 5 total now

    def run_nsn_stage() -> list[str]:  # Stage 4 body
        return export_all_nsn_reports(
            settings, nsn_list
        )  # Export the report of every NSN until the whole list is done

    def run_designation_stage() -> list[str]:  # Stage 5 body
        failed_designations = export_all_designation_reports(
            settings, designation_entries
        )  # Export the report of every designation
        designation_prefix = (
            sanitize_filename_segment(DESIGNATION_REPORT_LABEL) + "_"
        )  # File name prefix of Stage 5
        application_logger.info(
            "Designation files on disk: %d .xlsx and %d .pdf.",
            len(list(settings.output_directory.glob(f"{designation_prefix}*.xlsx"))),
            len(list(settings.output_directory.glob(f"{designation_prefix}*.pdf"))),
        )  # Show the result on disk
        return failed_designations  # Return the failures

    failed_nsn_list = run_guarded_stage(
        settings, NSN_STAGE, run_nsn_stage
    )  # Stage 4 first: every NSN, until the whole list is done
    failed_designation_list = run_guarded_stage(
        settings, DESIGNATION_STAGE, run_designation_stage
    )  # Then Stage 5: every designation
    return failed_nsn_list, failed_designation_list  # Both failure lists


def run_export_workflow(
    settings: AutomationSettings,
) -> int:  # Orchestrate all five stages end to end
    """Run every stage in order; return the number of failed items."""  # Function docstring
    progress_tracker.set_workflow_state("RUNNING")  # Set the workflow status to RUNNING
    workflow_finished_normally = (
        False  # Track clean completion for the final status banner
    )
    total_failed_items = 0  # Total failed items across stages
    try:  # Run all stages
        progress_tracker.begin_stage(PUBLISHED_STAGE)  # Announce Stage 1
        extracted_qpl_numbers = run_published_qpl_stage(
            settings
        )  # Stage 1: Published QPL (DB, then local, then server)
        progress_tracker.end_stage(PUBLISHED_STAGE)  # Close Stage 1
        progress_tracker.set_stage_total(
            SUPPLIER_STAGE, len(extracted_qpl_numbers)
        )  # Set the Stage 2 total
        application_logger.info(
            "Using %d distinct QPL numbers.", len(extracted_qpl_numbers)
        )  # Log the QPL count
        progress_tracker.begin_stage(SUPPLIER_STAGE)  # Announce Stage 2
        failed_qpl_list = export_all_supplier_qpl_reports(
            settings, extracted_qpl_numbers
        )  # Stage 2: Suppliers by QPL Number
        index_all_xlsx_files_to_sqlite(settings)  # Index the Stage 2 .xlsx files
        progress_tracker.end_stage(SUPPLIER_STAGE)  # Close Stage 2
        collected_cage_codes = collect_cage_codes_for_qpls(
            extracted_qpl_numbers, settings
        )  # DB first per QPL, else the local supplier file
        if not collected_cage_codes:  # Abort when zero valid CAGE codes were discovered
            raise ReportAutomationError(
                "No CAGE codes found in supplier exports."
            )  # Raise the automation error
        application_logger.info(
            "Collected %d distinct CAGE codes.", len(collected_cage_codes)
        )  # Log the distinct CAGE count
        progress_tracker.set_stage_total(
            CAGE_STAGE, len(collected_cage_codes)
        )  # Set the Stage 3 total
        progress_tracker.begin_stage(CAGE_STAGE)  # Announce Stage 3
        failed_cage_list = export_all_cage_code_reports(
            settings, collected_cage_codes
        )  # Stage 3: CAGE code reports
        index_all_xlsx_files_to_sqlite(settings)  # Index the Stage 3 .xlsx files
        extract_designations_and_nsns(
            settings
        )  # Parse the new CAGE reports into designation/NSN records and refresh both lists
        progress_tracker.end_stage(CAGE_STAGE)  # Close Stage 3
        failed_nsn_list, failed_designation_list = run_nsn_and_designation_stages(
            settings
        )  # Stage 4, then Stage 5
        total_failed_items = (
            len(failed_qpl_list)
            + len(failed_cage_list)
            + len(failed_nsn_list)
            + len(failed_designation_list)
        )  # Sum the failures
        workflow_finished_normally = True  # Mark the clean completion
        return total_failed_items  # Return the total failed item count
    except FatalAutomationError:  # Propagate fatal errors directly
        raise  # Re-raise the fatal error
    except ReportAutomationError:  # Log the stack trace on an automation error
        application_logger.exception(
            "Workflow failed due to automation error."
        )  # Log the exception
        raise  # Re-raise the automation error
    except (
        PlaywrightError
    ) as unexpected_playwright_error:  # Wrap an unhandled Playwright error
        application_logger.exception(
            "Workflow failed due to browser error."
        )  # Log the exception with the traceback
        raise ReportAutomationError(
            f"Unexpected browser error: {unexpected_playwright_error}"
        ) from unexpected_playwright_error  # Raise
    finally:  # Always publish the final progress report and update workflow_runs in SQLite
        if not progress_tracker.workflow_state.startswith(
            "ABORTED"
        ):  # Preserve an ABORTED banner when already set
            progress_tracker.set_workflow_state(
                "FINISHED" if workflow_finished_normally else "STOPPED"
            )  # Set the final state
        progress_tracker.publish_progress()  # Log the final one-line progress report
        progress_tracker.log_final_summary()  # Log one line per stage
        progress_tracker.log_failed_item_summary()  # Log which items failed, once at the end
        if sqlite_state_store is not None:  # Record the final run outcome in SQLite
            sqlite_state_store.finish_run(
                progress_tracker.workflow_state,
                total_failed_items or progress_tracker.total_failed_count(),
            )  # Update the workflow_runs row


def run_cli_entry_point() -> (
    int
):  # Top-level runner mapping exceptions and outcomes to exit codes
    """Configure logging and signals, execute the automation, and map outcomes to exit codes."""  # Function docstring
    runtime_settings = build_automation_settings()  # Build the immutable settings
    configure_console_logging(runtime_settings)  # Initialize stdout logging
    register_termination_signal_handlers()  # Install the termination signal handlers
    try:  # Execute the automation inside the lock and SQLite DB guards
        failed_item_total = execute_automation_with_guards(
            runtime_settings
        )  # Run the full workflow
    except (
        FatalAutomationError
    ) as fatal_stop_error:  # Map fatal errors to their designated exit code
        application_logger.error(
            "Run stopped: %s", fatal_stop_error
        )  # Log the fatal stop reason
        return fatal_stop_error.exit_code  # Return the exit code (3 or 5)
    except ReportAutomationError:  # Map automation errors to EXIT_AUTOMATION_ERROR
        return EXIT_AUTOMATION_ERROR  # Return 1
    except KeyboardInterrupt:  # Map a user interrupt to EXIT_INTERRUPTED
        application_logger.warning("Workflow interrupted.")  # Log the interruption
        return EXIT_INTERRUPTED  # Return 130
    except Exception:  # Catch-all for unexpected bugs
        application_logger.exception("Unexpected error.")  # Log the full traceback
        return EXIT_AUTOMATION_ERROR  # Return 1
    if failed_item_total:  # Return EXIT_PARTIAL when some items failed
        application_logger.warning(
            "Completed with %d failed item(s).", failed_item_total
        )  # Log the partial completion summary
        return EXIT_PARTIAL  # Return 2
    application_logger.info("Workflow completed successfully.")  # Log the clean success
    return EXIT_SUCCESS  # Return 0


if __name__ == "__main__":  # Standard Python command line entry guard
    sys.exit(run_cli_entry_point())  # Exit the process with the mapped status code

"""
Configuration file for Document Comparison Pipeline
"""
import os
from pathlib import Path
from datetime import datetime

# ============================================================================
# FOLDER CONFIGURATION
# ============================================================================

BASE_DIR = Path(__file__).parent.absolute()

# Input folders
OLD_FOLDER = BASE_DIR / "OLD"
NEW_FOLDER = BASE_DIR / "NEW"

# Output folders
REPORTS_BASE = BASE_DIR / "reports"
TEMP_FOLDER = BASE_DIR / ".temp"
LOGS_FOLDER = BASE_DIR / "logs"
COMPARE_FOLDER = BASE_DIR / "compare"

# Create folders if they don't exist
for folder in [OLD_FOLDER, NEW_FOLDER, REPORTS_BASE, TEMP_FOLDER, LOGS_FOLDER, COMPARE_FOLDER]:
    folder.mkdir(parents=True, exist_ok=True)

# ============================================================================
# UNC PATH CONFIGURATION (Original files location)
# ============================================================================
# Leave empty string "" to skip UNC and use local OLD folder instead
# You can configure this later
UNC_BASE_PATH = ""  # Set to UNC path when ready, e.g., r"\\tnqfs01\CUTOOL\ELSEVIER"
UNC_RETRY_ATTEMPTS = 3
UNC_RETRY_DELAY_SECONDS = 2

# ============================================================================
# FILE WATCHER CONFIGURATION
# ============================================================================

WATCH_FOLDER = NEW_FOLDER  # Watch the NEW folder for changes
WATCH_DELAY_SECONDS = 2    # Wait before processing (for file write completion)
WATCH_PATTERNS = ["*.docx"]  # File patterns to monitor

# ============================================================================
# COMPARISON ENGINE CONFIGURATION
# ============================================================================

# Primary: Microsoft Word COM
USE_WORD_COM = True  # Set to False to skip Word COM and use fallback only
WORD_VISIBLE = False  # Run Word invisibly
WORD_TIMEOUT_SECONDS = 300

# Fallback: Python difflib
USE_FALLBACK = True  # Always have fallback available

# Diff granularity for fallback (PARAGRAPH | SENTENCE | WORD)
DIFF_GRANULARITY = "WORD"

# ============================================================================
# CLEANING CONFIGURATION
# ============================================================================

REMOVE_COVERSHEET = True
REMOVE_HYPERLINKS = True
REMOVE_CHARACTER_STYLES = True
REMOVE_FORMATTING_MARKERS = True

# ============================================================================
# DOCUMENT CLEANING PATTERNS
# ============================================================================

COVERSHEET_PATTERNS = [
    r'^JID:', r'^AID:', r'^ITEM-TITLE:', r'^RECEIVED-DATE:', r'^REVISED-DATE:',
    r'^ACCEPT-DATE:', r'^COPYRIGHT-TEXT:', r'^COPYRIGHT-TYPE:', r'^COPYRIGHT-YEAR:',
    r'^COPYRIGHT-STATUS:', r'^NO-E-COMPONENTS:', r'^NO-COLOUR-FIGS:', r'^NO-WEB-COLOUR-FIGS:',
    r'^NO-BW-FIGS:', r'^NO-PHYS-FIGS:', r'^PIT:', r'^DOI:', r'^PII:', r'^ISSN-NO:',
    r'^ArticleNumber:', r'^DOCHEAD:', r'^DOCHEAD1:', r'^MARKERS:', r'^REFSTYLE:',
    r'^REFERS-TO-DOCUMENT1:', r'^REFERS-TO-PII:', r'^REFERS-TO-DOI:', r'^DOCTOPIC:',
    r'^CORR-AUTHOR:', r'^ORGANIZATION:', r'^ADDRESS:', r'^ZIPCODE:', r'^CITY:',
    r'^COUNTRY:', r'^E-MAIL:', r'^EO-ITEM-NR:', r'^JSON FILE:', r'^COPYEDIT LEVEL:',
    r'^AFFILIATION TYPE', r'^SMART-AFF RESPONSE', r'^REFERENCE STYLE', r'^CPO RESPONSE',
    r'^CUSTOMER:', r'^CONVERSION:', r'elsjour', r'Line_SEF', r'Line_manuscript',
    r'#.*?anchor', r'fig\d', r'FIGURE \d', r'^Abstract$', r'^Methods$',
    r'^Results$', r'^Discussion$', r'^Conclusions$', r'^Introduction$',
    r'Manuscript received', r'Address for correspondence', r'Abbreviations and Acronyms',
    r'What is the clinical question', r'What is the main finding',
    r'From the', r'Berne Cardiovascular Research Center', r'Division of Cardiology'
]

# ============================================================================
# LOGGING CONFIGURATION
# ============================================================================

LOG_FILE = LOGS_FOLDER / f"comparison_pipeline_{datetime.now().strftime('%Y%m%d')}.log"
LOG_LEVEL = "INFO"  # DEBUG, INFO, WARNING, ERROR, CRITICAL
LOG_FORMAT = "%(asctime)s - %(name)s - %(levelname)s - %(message)s"

# ============================================================================
# QUALITY SCORING CONFIGURATION
# ============================================================================

QUALITY_SCORE_HIGH_THRESHOLD = 80
QUALITY_SCORE_MEDIUM_THRESHOLD = 50

# ============================================================================
# OUTPUT CONFIGURATION
# ============================================================================

OUTPUT_FORMATS = {
    'word_com': ['docx', 'pdf', 'html'],  # Word COM outputs
    'fallback': ['docx', 'html']           # Fallback outputs
}

TIMESTAMP_FORMAT = "%Y%m%d_%H%M%S"
REPORT_TIMESTAMP_FORMAT = "%Y-%m-%d %H:%M:%S"

# ============================================================================
# PERFORMANCE & STABILITY
# ============================================================================

FILE_SIZE_STABILITY_CHECK_INTERVAL = 1  # seconds
FILE_SIZE_STABILITY_CHECK_ATTEMPTS = 3  # number of checks
MAX_RETRIES_FILE_OPERATIONS = 3
RETRY_DELAY_SECONDS = 1

# ============================================================================
# HTML DASHBOARD CONFIGURATION
# ============================================================================

DASHBOARD_ROWS_PER_PAGE = 50
ENABLE_DASHBOARD_FILTERING = True
ENABLE_DASHBOARD_SORTING = True
ENABLE_CLICKABLE_LINKS = True
DASHBOARD_THEME = "modern"  # modern, dark, light

# ============================================================================
# TEMPORARY FILE CLEANUP
# ============================================================================

AUTO_CLEANUP_TEMP = True
CLEANUP_TEMP_ON_COMPLETION = True
KEEP_TEMP_FILES_DAYS = 7

# ============================================================================
# FILENAME PARSING CONFIGURATION
# ============================================================================

# Expected format: [JID]_[AID]_tud_ACE_For_S100_Conversion.docx
# Example: JCHF_10310789_tud_ACE_For_S100_Conversion.docx
FILENAME_PATTERN = r'^([A-Z]+)_(\d{8})_'  # JID (letters) _ AID (8 digits) _
FILENAME_PATTERN_STRICT = True  # Enforce strict validation

# ============================================================================
# APPLICATION METADATA
# ============================================================================

APP_NAME = "Enterprise Document Comparison Pipeline"
APP_VERSION = "2.0.0"
APP_AUTHOR = "Automated System"

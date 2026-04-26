# Configuration Reference

Copy this template to create a custom configuration. For most users, only the "ESSENTIAL" section needs to be modified.

```python
# ============================================================================
# ESSENTIAL - Edit these for your environment
# ============================================================================

# Define input and output folders
OLD_FOLDER = Path(r"d:\Sharan_74254\2026\04_Apr\26\Compare\OLD")
NEW_FOLDER = Path(r"d:\Sharan_74254\2026\04_Apr\26\Compare\NEW")

# Define UNC path to original documents
# Format: \\server\share\base_path
# Full path will be: \\tnqfs01\CUTOOL\ELSEVIER\<JID><AID>\TUD_Output\<filename>
UNC_BASE_PATH = r"\\tnqfs01\CUTOOL\ELSEVIER"

# ============================================================================
# RECOMMENDED - Good defaults, change only if needed
# ============================================================================

# Comparison Engine
USE_WORD_COM = True           # Use Microsoft Word COM (primary)
USE_FALLBACK = True           # Use Python difflib if Word unavailable

# Diff Granularity (when using Python fallback)
# - PARAGRAPH: Compare whole paragraphs (fastest, least detail)
# - SENTENCE: Compare sentences (medium, balanced)
# - WORD: Compare individual words (slowest, most detail)
DIFF_GRANULARITY = "WORD"

# Document Cleaning
REMOVE_COVERSHEET = True              # Remove metadata and author info
REMOVE_HYPERLINKS = True              # Convert hyperlinks to plain text
REMOVE_CHARACTER_STYLES = True        # Remove bold, italic, colors
REMOVE_FORMATTING_MARKERS = True      # Clean XML/HTML markers

# ============================================================================
# OPTIONAL - Advanced tuning
# ============================================================================

# File Watcher (for watch.py)
WATCH_DELAY_SECONDS = 2              # Wait before processing (file write stability)
WATCH_PATTERNS = ["*.docx"]           # File patterns to monitor

# Network & Retry
UNC_RETRY_ATTEMPTS = 3                # Retry attempts for UNC access
UNC_RETRY_DELAY_SECONDS = 2           # Delay between retries (seconds)
MAX_RETRIES_FILE_OPERATIONS = 3       # General file operation retries
RETRY_DELAY_SECONDS = 1               # General retry delay

# File Stability Checking
FILE_SIZE_STABILITY_CHECK_INTERVAL = 1  # Check interval (seconds)
FILE_SIZE_STABILITY_CHECK_ATTEMPTS = 3  # Number of stability checks

# Word COM Settings
WORD_VISIBLE = False                  # Show Word window (usually False for background)
WORD_TIMEOUT_SECONDS = 300            # Timeout for Word operations (5 minutes)

# Quality Scoring Thresholds
QUALITY_SCORE_HIGH_THRESHOLD = 80     # >= 80% = High quality
QUALITY_SCORE_MEDIUM_THRESHOLD = 50   # >= 50% = Medium quality

# Temporary File Cleanup
AUTO_CLEANUP_TEMP = True              # Auto-delete old temp files
CLEANUP_TEMP_ON_COMPLETION = True     # Cleanup when done processing
KEEP_TEMP_FILES_DAYS = 7              # Keep temp files for N days

# ============================================================================
# LOGGING & DEBUGGING
# ============================================================================

# Log Level
# - DEBUG: Very detailed, useful for troubleshooting
# - INFO: Standard operational messages (recommended for production)
# - WARNING: Important issues
# - ERROR: Critical problems
# - CRITICAL: System failures
LOG_LEVEL = "INFO"

# Log Format
LOG_FORMAT = "%(asctime)s - %(name)s - %(levelname)s - %(message)s"

# ============================================================================
# ADVANCED - Don't change unless you know what you're doing
# ============================================================================

# Filename Parsing
# Expected: [JID]_[AID]_...
# Example: JCHF_10310789_tud_ACE_For_S100_Conversion.docx
FILENAME_PATTERN = r'^([A-Z]+)_(\d{8})_'
FILENAME_PATTERN_STRICT = True        # Enforce strict validation

# Output Formats
OUTPUT_FORMATS = {
    'word_com': ['docx', 'pdf', 'html'],  # Word COM outputs
    'fallback': ['docx', 'html']           # Fallback outputs
}

# Timestamp Formats
TIMESTAMP_FORMAT = "%Y%m%d_%H%M%S"    # For filenames: 20260426_153429
REPORT_TIMESTAMP_FORMAT = "%Y-%m-%d %H:%M:%S"  # For display: 2026-04-26 15:34:29

# Dashboard Settings
DASHBOARD_ROWS_PER_PAGE = 50          # Items per page
ENABLE_DASHBOARD_FILTERING = True     # Enable filter controls
ENABLE_DASHBOARD_SORTING = True       # Enable sort controls
ENABLE_CLICKABLE_LINKS = True         # Enable report links
DASHBOARD_THEME = "modern"            # Theme: modern, dark, light

# Application Metadata
APP_NAME = "Enterprise Document Comparison Pipeline"
APP_VERSION = "2.0.0"
APP_AUTHOR = "Automated System"

# ============================================================================
# COVERSHEET PATTERNS
# ============================================================================
# List of regex patterns that identify coversheet/metadata content
# These paragraphs are removed during document cleaning

COVERSHEET_PATTERNS = [
    # Document Metadata
    r'^JID:', r'^AID:', r'^ITEM-TITLE:', r'^RECEIVED-DATE:', r'^REVISED-DATE:',
    r'^ACCEPT-DATE:', r'^COPYRIGHT-TEXT:', r'^COPYRIGHT-TYPE:', r'^COPYRIGHT-YEAR:',
    
    # Technical Metadata
    r'^COPYRIGHT-STATUS:', r'^NO-E-COMPONENTS:', r'^NO-COLOUR-FIGS:', 
    r'^NO-WEB-COLOUR-FIGS:', r'^NO-BW-FIGS:', r'^NO-PHYS-FIGS:',
    
    # Document Identifiers
    r'^PIT:', r'^DOI:', r'^PII:', r'^ISSN-NO:', r'^ArticleNumber:',
    
    # Document Structure
    r'^DOCHEAD:', r'^DOCHEAD1:', r'^MARKERS:', r'^REFSTYLE:',
    r'^REFERS-TO-DOCUMENT1:', r'^REFERS-TO-PII:', r'^REFERS-TO-DOI:', 
    r'^DOCTOPIC:',
    
    # Author Info
    r'^CORR-AUTHOR:', r'^ORGANIZATION:', r'^ADDRESS:', r'^ZIPCODE:', 
    r'^CITY:', r'^COUNTRY:', r'^E-MAIL:',
    
    # Production Info
    r'^EO-ITEM-NR:', r'^JSON FILE:', r'^COPYEDIT LEVEL:',
    
    # Classification
    r'^AFFILIATION TYPE', r'^SMART-AFF RESPONSE', r'^REFERENCE STYLE', 
    r'^CPO RESPONSE', r'^CUSTOMER:', r'^CONVERSION:',
    
    # System Markers
    r'elsjour', r'Line_SEF', r'Line_manuscript', r'#.*?anchor', r'fig\d', 
    r'FIGURE \d',
    
    # Common Sections (often only in originals)
    r'^Abstract$', r'^Methods$', r'^Results$', r'^Discussion$', 
    r'^Conclusions$', r'^Introduction$',
    
    # Author/Correspondence
    r'Manuscript received', r'Address for correspondence', 
    r'Abbreviations and Acronyms', r'What is the clinical question',
    r'What is the main finding', r'From the', r'Berne Cardiovascular Research Center',
    r'Division of Cardiology'
]

# ============================================================================
# CONFIGURATION NOTES
# ============================================================================

"""
CONFIGURATION HIERARCHY:

1. Edit config.py for permanent settings
2. Environment variables override config.py (if set)
3. Command-line arguments override everything
4. Programmatic overrides in code

EXAMPLE - Programmatic Override:

    import config
    from main import ComparisonPipeline
    
    # Override config
    config.DIFF_GRANULARITY = "SENTENCE"
    config.LOG_LEVEL = "DEBUG"
    
    # Create pipeline with modified config
    pipeline = ComparisonPipeline()
    pipeline.process_folder()

PERFORMANCE TUNING:

For Large Documents (>50MB):
  - Increase WORD_TIMEOUT_SECONDS to 600
  - Set DIFF_GRANULARITY = "PARAGRAPH"
  
For Network Delays:
  - Increase UNC_RETRY_DELAY_SECONDS to 5
  - Increase UNC_RETRY_ATTEMPTS to 5

For Production Stability:
  - Set LOG_LEVEL = "INFO" (not DEBUG)
  - Keep AUTO_CLEANUP_TEMP = True
  - Set WATCH_DELAY_SECONDS = 2-3

SECURITY CONSIDERATIONS:

- UNC paths should have restricted access
- Logs may contain filenames - restrict access
- Temp files are cleaned automatically
- No credentials stored in config

TROUBLESHOOTING:

If things aren't working:
1. Set LOG_LEVEL = "DEBUG"
2. Check config values match your environment
3. Verify file paths exist and are accessible
4. Check logs in: logs/comparison_pipeline_*.log
5. Run single file test before batch processing
"""

# ============================================================================
# END CONFIGURATION REFERENCE
# ============================================================================
```

## Quick Configuration Checklists

### Minimal Setup (Batch Processing Only)
- [ ] Set OLD_FOLDER
- [ ] Set NEW_FOLDER
- [ ] Set UNC_BASE_PATH
- [ ] Run: `python main.py`

### Full Setup (With Automation)
- [ ] Set OLD_FOLDER
- [ ] Set NEW_FOLDER
- [ ] Set UNC_BASE_PATH
- [ ] Install watchdog: `pip install watchdog`
- [ ] Run: `python watch.py`

### Troubleshooting Mode
- [ ] Set LOG_LEVEL = "DEBUG"
- [ ] Check logs directory
- [ ] Verify UNC path accessibility
- [ ] Test single file processing
- [ ] Review error messages in logs

## Environment Variables (Optional)

You can override config via environment variables:

```bash
# PowerShell
$env:DOCUMENT_COMPARE_LOG_LEVEL = "DEBUG"
python main.py

# Command Prompt
set DOCUMENT_COMPARE_LOG_LEVEL=DEBUG
python main.py

# Bash
export DOCUMENT_COMPARE_LOG_LEVEL=DEBUG
python main.py
```

## Configuration Validation

Verify your configuration is correct:

```python
# test_config.py
import config
from pathlib import Path

print("Configuration Validation")
print("=" * 60)
print(f"OLD_FOLDER: {config.OLD_FOLDER} - {'✓' if config.OLD_FOLDER.exists() else '✗'}")
print(f"NEW_FOLDER: {config.NEW_FOLDER} - {'✓' if config.NEW_FOLDER.exists() else '✗'}")
print(f"UNC_BASE_PATH: {config.UNC_BASE_PATH}")
print(f"LOG_LEVEL: {config.LOG_LEVEL}")
print(f"DIFF_GRANULARITY: {config.DIFF_GRANULARITY}")
print(f"USE_WORD_COM: {config.USE_WORD_COM}")
print(f"USE_FALLBACK: {config.USE_FALLBACK}")
print("=" * 60)
```

Run with: `python test_config.py`

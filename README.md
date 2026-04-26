# Enterprise Document Comparison Pipeline v2.0

A production-ready automated document comparison system with multi-engine support, file monitoring, and intelligent fallback mechanisms.

## Features

### 🚀 Core Capabilities
- **Multi-Engine Comparison**: Microsoft Word COM (primary) + Python difflib (fallback)
- **Automatic Failover**: Seamless fallback if Word unavailable
- **File Monitoring**: Automated processing of new documents via watchdog
- **Smart Parsing**: Extract JID/AID from filenames with strict validation
- **UNC Path Integration**: Automatically locate original documents on network shares
- **Enhanced Diff**: Paragraph, sentence, and word-level granularity options

### 🧹 Document Processing
- Coversheet removal (metadata, author info, etc.)
- Hyperlink unlinking
- Character style removal (bold, italic, colors)
- Formatting marker cleanup
- Table content handling

### 📊 Reporting
- Individual comparison HTML reports
- Interactive dashboard with filtering/sorting
- Quality scoring system
- Multiple output formats (DOCX, PDF, HTML)
- Organized output structure: `reports/<JID>/<AID>/`

### 🔄 Automation & Stability
- File stability checking before processing
- Retry logic with configurable delays
- Graceful error handling and fallback
- Comprehensive logging (file + console)
- Automatic temp file cleanup

## Project Structure

```
Compare/
├── main.py                      # Main entry point
├── config.py                    # Configuration settings
├── watcher.py                   # File watcher for automation
│
├── comparator/                  # Comparison engines
│   ├── word_comparator.py      # Microsoft Word COM interface
│   ├── fallback_comparator.py  # Python difflib implementation
│
├── cleaner/                     # Document cleaning
│   └── document_cleaner.py     # Preserve existing cleaning logic
│
├── parser/                      # Filename & path utilities
│   └── filename_parser.py      # JID/AID extraction
│
├── reporting/                   # HTML generation
│   ├── html_report.py          # Individual report generator
│   └── dashboard.py            # Dashboard generator
│
├── utils/                       # Utilities
│   ├── logger.py               # Centralized logging
│   └── file_utils.py           # File operations with retry
│
├── OLD/                         # Original documents folder
├── NEW/                         # Revised documents folder
├── reports/                     # Output structure: <JID>/<AID>/
├── compare/                     # Legacy comparison output
├── logs/                        # Application logs
└── .temp/                       # Temporary files
```

## Installation

### Prerequisites
- Python 3.10+
- Optional: Microsoft Word 2016 or later (for COM support, fallback available)
- Optional: Windows OS (for Word COM, fallback available)
- Optional: Network access to UNC path (can use local OLD folder)

### Step 1: Install Python Dependencies

```bash
# Core dependencies
pip install python-docx

# Optional: For file watcher automation
pip install watchdog

# Optional: For Word COM on Windows
pip install pywin32

# Optional: For advanced diff capabilities
pip install diff-match-patch
```

### Step 2: Configure the System

Edit `config.py` to set your environment:

```python
# Input/Output folders (required)
OLD_FOLDER = Path("d:/YOUR/PATH/OLD")
NEW_FOLDER = Path("d:/YOUR/PATH/NEW")

# UNC path to original documents (optional - leave empty for now)
UNC_BASE_PATH = ""  # Set later if you have network access
                    # Or place originals in OLD folder

# Features
USE_WORD_COM = True           # Enable Word COM (requires Word installed)
USE_FALLBACK = True           # Always have fallback available
DIFF_GRANULARITY = "WORD"     # PARAGRAPH, SENTENCE, or WORD

# Logging
LOG_LEVEL = "INFO"            # DEBUG, INFO, WARNING, ERROR, CRITICAL

# File watcher
WATCH_DELAY_SECONDS = 2       # Wait for file write completion
```

### Step 3: Test Installation

```bash
# Run main pipeline
python main.py

# Expected output:
# ================================================================================
# Starting Document Comparison Pipeline
# ================================================================================
```

## Usage

### Option 1: One-Time Batch Processing

```bash
python main.py
```

Processes all files in `NEW` folder:
1. Parses filenames (extracts JID/AID)
2. Locates originals from UNC path
3. Runs comparison (Word COM → Fallback)
4. Generates reports
5. Creates dashboard (`reports/index.html`)
6. Displays results in browser

### Option 2: Automated File Watcher

```bash
python watch.py
```

Monitors `NEW` folder for changes:
- Detects new files automatically
- Waits for file write completion
- Triggers comparison pipeline
- Logs all events
- Runs until interrupted (Ctrl+C)

### Option 3: Programmatic Usage

```python
from main import ComparisonPipeline

# Create pipeline
pipeline = ComparisonPipeline()

# Process single file
success, result = pipeline.compare_file(Path("NEW/JCHF_10310789_tud.docx"))

# Or process entire folder
successful, failed = pipeline.process_folder()

# Generate dashboard
dashboard = pipeline.generate_dashboard()

# Get results
for result in pipeline.results:
    print(f"{result['original_file']}: {result['status']}")
```

## Output Structure

After processing, files are organized as:

```
reports/
├── JCHF/
│   └── 10310789/
│       ├── comparison_20260426_153429.docx
│       ├── comparison_20260426_153429.pdf
│       ├── comparison_20260426_153429.html
│       └── report_JCHF_10310789_20260426_153429.html
│
└── index.html  # Main dashboard
```

**Output Files Per Document:**
- `comparison_<timestamp>.docx` - DOCX with tracked changes
- `comparison_<timestamp>.pdf` - PDF version (Word only)
- `comparison_<timestamp>.html` - HTML version
- `report_<JID>_<AID>_<timestamp>.html` - Individual report

## Configuration Reference

### Comparison Engines

```python
USE_WORD_COM = True          # Microsoft Word COM (primary)
WORD_VISIBLE = False         # Run Word invisibly
WORD_TIMEOUT_SECONDS = 300   # Timeout for COM operations

USE_FALLBACK = True          # Python difflib fallback
DIFF_GRANULARITY = "WORD"    # PARAGRAPH | SENTENCE | WORD
```

### Document Cleaning

```python
REMOVE_COVERSHEET = True              # Remove metadata
REMOVE_HYPERLINKS = True              # Unlink hyperlinks
REMOVE_CHARACTER_STYLES = True        # Remove bold/italic/colors
REMOVE_FORMATTING_MARKERS = True      # Clean formatting tags
```

### File Watcher

```python
WATCH_FOLDER = NEW_FOLDER        # Monitor this folder
WATCH_DELAY_SECONDS = 2          # Wait before processing
WATCH_PATTERNS = ["*.docx"]      # File patterns to match
```

### Network & Retry

```python
UNC_BASE_PATH = r"\\tnqfs01\CUTOOL\ELSEVIER"
UNC_RETRY_ATTEMPTS = 3
UNC_RETRY_DELAY_SECONDS = 2
MAX_RETRIES_FILE_OPERATIONS = 3
RETRY_DELAY_SECONDS = 1
```

### Logging

```python
LOG_FILE = LOGS_FOLDER / f"comparison_pipeline_{date}.log"
LOG_LEVEL = "INFO"
LOG_FORMAT = "%(asctime)s - %(name)s - %(levelname)s - %(message)s"
```

## Logging & Debugging

All operations are logged to both console and file:

```bash
logs/
└── comparison_pipeline_20260426.log
```

### Enable Debug Logging

Edit `config.py`:
```python
LOG_LEVEL = "DEBUG"  # Shows detailed information
```

### View Logs

```bash
# Real-time log monitoring (Windows)
Get-Content logs\comparison_pipeline_*.log -Wait

# View latest entries
tail -f logs/comparison_pipeline_*.log  # Linux/Mac
```

## Word COM Limitations & Notes

### System Requirements
- Windows only (for COM support)
- Microsoft Word 2016+
- 200-500MB disk space

### Behavior
- Word runs invisibly unless `WORD_VISIBLE=True`
- Timeouts after `WORD_TIMEOUT_SECONDS` (default 300s)
- Automatically closes Word on completion
- Handles file locks gracefully

### Troubleshooting

**"Word COM not available"**
- Install: `pip install pywin32`
- System may not have Word installed

**"Compare method returns error"**
- Check file sizes (huge files may timeout)
- Try longer timeout: `WORD_TIMEOUT_SECONDS = 600`
- Enable DEBUG logging for details

**"PDF/HTML export fails"**
- Fallback works fine (uses DOCX only)
- Word may lack export permissions
- Check temp folder has space

## Dashboard Features

The generated dashboard includes:

✅ **Summary Statistics**
- Total documents processed
- Success/failure counts
- Average quality score
- Comparison methods used

🔍 **Interactive Filtering**
- Filter by status (Completed, Missing, Error)
- Filter by quality (High, Medium, Low)
- Search by filename/JID/AID
- Real-time result count

📊 **Detailed Information**
- Filename and metadata
- JID and AID extraction
- Comparison method used
- Quality scoring
- Direct links to reports

🎯 **Click-Through Reports**
- View individual comparison reports
- Download comparison documents
- Print reports

## Performance Tips

1. **Batch Processing**: Process during off-peak hours
2. **Large Documents**: Increase `WORD_TIMEOUT_SECONDS`
3. **Network Delays**: Increase `UNC_RETRY_DELAY_SECONDS`
4. **File Watcher**: Keep `WATCH_DELAY_SECONDS` ≥ 2 seconds
5. **Logging**: Set `LOG_LEVEL = "INFO"` in production

## Backward Compatibility

### Original System Integration

All existing cleaning logic is preserved:
- ✓ Coversheet pattern detection
- ✓ Hyperlink removal
- ✓ Character style cleanup
- ✓ Formatting marker removal
- ✓ Table processing

The new system is **fully compatible** with outputs from the original `document_comparator.py`.

## Advanced Usage

### Custom Filename Pattern

Modify in `config.py`:
```python
# Format: JID_AID_
FILENAME_PATTERN = r'^([A-Z]+)_(\d{8})_'
FILENAME_PATTERN_STRICT = True  # Enforce validation
```

### Custom UNC Path

```python
UNC_BASE_PATH = r"\\your-server\your-share"

# Build path format: \\server\share\<JID><AID>\TUD_Output\<filename>
```

### Programmatic Configuration

```python
import config
from main import ComparisonPipeline

# Override settings
config.DIFF_GRANULARITY = "SENTENCE"
config.LOG_LEVEL = "DEBUG"

# Use modified config
pipeline = ComparisonPipeline()
```

## Troubleshooting

| Issue | Solution |
|-------|----------|
| "watchdog not installed" | `pip install watchdog` |
| "pywin32 not installed" | `pip install pywin32` |
| "UNC path not accessible" | Check network access, retry delays |
| "File permission denied" | Close file in Word, check write permissions |
| "Dashboard not opening" | Check browser settings, try manual open |
| "Timeout during comparison" | Increase `WORD_TIMEOUT_SECONDS` |

## Getting Help

1. Check logs: `logs/comparison_pipeline_*.log`
2. Enable DEBUG logging: `LOG_LEVEL = "DEBUG"`
3. Verify config: Review `config.py` settings
4. Test single file: `python -c "from main import ComparisonPipeline; ..."`

## Maintenance

### Regular Cleanup

```bash
# Remove old logs (older than 30 days)
python -c "from utils.file_utils import cleanup_temp_files; cleanup_temp_files(..., older_than_days=30)"
```

### Backup Configuration

Keep a backup of `config.py` with your custom settings.

## Version History

**v2.0** (Current)
- Multi-engine comparison (Word COM + Fallback)
- File watcher automation
- JID/AID parsing
- UNC path integration
- Modular architecture
- Enhanced logging
- Interactive dashboard

**v1.0**
- Basic paragraph-level diff
- HTML report generation
- Document cleaning

## License & Credits

Enterprise-grade document comparison system built with best practices for production use.

---

**Last Updated**: April 26, 2026

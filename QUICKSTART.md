# Quick Start Guide - Document Comparison Pipeline

## 5-Minute Setup

### Step 1: Install Dependencies (2 minutes)

```powershell
# Windows PowerShell (in project folder)
pip install -r requirements.txt
```

**Core only** (without file watcher):
```powershell
pip install python-docx pywin32
```

**With automation**:
```powershell
pip install python-docx pywin32 watchdog
```

### Step 2: Configure (1 minute)

Edit `config.py`:

```python
# Line 12-14: Set your paths
OLD_FOLDER = Path(r"d:\your\path\OLD")
NEW_FOLDER = Path(r"d:\your\path\NEW")

# Line 30: Set your UNC path
UNC_BASE_PATH = r"\\your-server\CUTOOL\ELSEVIER"
```

### Step 3: Run (2 minutes)

**Option A: One-time batch processing**
```powershell
python main.py
```

**Option B: Continuous file watcher** (monitors NEW folder automatically)
```powershell
python watch.py
```

**Done!** 🎉 Dashboard opens in your browser showing results.

---

## What Each File Does

| File | Purpose |
|------|---------|
| `main.py` | **Run this first** - One-time batch processing of all files |
| `watch.py` | Continuous monitoring - automatically processes new files |
| `config.py` | Configuration settings - edit your paths here |
| `README.md` | Full documentation and reference |

---

## Typical Workflow

### First Time: Setup & Test

```powershell
# 1. Install dependencies
pip install -r requirements.txt

# 2. Edit config.py with your paths
# (Open config.py and update OLD_FOLDER, NEW_FOLDER, UNC_BASE_PATH)

# 3. Place test files in NEW folder
# Copy some DOCX files to Compare/NEW/

# 4. Run batch comparison
python main.py

# ✓ Check results in browser at: Compare/reports/index.html
```

### Production: Continuous Monitoring

```powershell
# Start watcher (runs continuously)
python watch.py

# When new files appear in NEW folder:
# - Automatically detected within 2 seconds
# - Compared against original (from UNC path)
# - Results appear in dashboard
# - Comparison files saved to reports/<JID>/<AID>/

# Stop watcher: Press Ctrl+C
```

---

## Verify Installation

Test that everything is installed correctly:

```powershell
# Check Python
python --version
# Expected: Python 3.10+

# Check required packages
python -c "import docx; print('✓ python-docx')"
python -c "import win32com; print('✓ pywin32')"

# Check optional packages (if installed)
python -c "import watchdog; print('✓ watchdog')"
```

---

## Common Issues & Fixes

### Issue: "ModuleNotFoundError: No module named 'docx'"

**Fix**: Install python-docx
```powershell
pip install python-docx
```

### Issue: "Word COM not available"

**Fix**: Install pywin32 or check Word installation
```powershell
pip install pywin32
# If still fails: Reinstall Microsoft Word
```

### Issue: "watchdog not installed"

**Fix**: Install for file watcher support
```powershell
pip install watchdog
```
(Note: Not needed for batch processing with `main.py`)

### Issue: "UNC path not found"

**Fix**: Check network access in config.py
```python
# Verify this path exists:
UNC_BASE_PATH = r"\\your-server\CUTOOL\ELSEVIER"

# Test access:
# Open File Explorer and type the path to verify connectivity
```

### Issue: "No files found in NEW folder"

**Fix**: Make sure DOCX files are in the correct folder
```powershell
# Check NEW folder exists:
dir Compare/NEW/

# Copy test files:
# Place DOCX files like: JCHF_10310789_tud_ACE_For_S100_Conversion.docx
```

---

## File Format Requirements

### Filename Format
```
[JID]_[AID]_tud_ACE_For_S100_Conversion.docx

Examples:
✓ JCHF_10310789_tud_ACE_For_S100_Conversion.docx
✓ JCHF_10310790_tud_ACE_For_S100_Conversion.docx
✗ random_document.docx  (won't process - wrong format)
```

### Folder Structure
```
Compare/
├── NEW/                    ← Place revised DOCX files here
├── OLD/                    ← (Optional, legacy compatibility)
├── reports/                ← Results appear here automatically
│   ├── JCHF/
│   │   └── 10310789/
│   │       ├── comparison_*.docx
│   │       ├── comparison_*.html
│   │       └── report_*.html
│   └── index.html          ← Dashboard
└── logs/                   ← Application logs (auto-created)
```

---

## Output Files

After processing, you get:

### Per Document (in `reports/<JID>/<AID>/`)
- **comparison_<timestamp>.docx** - Word document with tracked changes
- **comparison_<timestamp>.pdf** - PDF version (if Word available)
- **comparison_<timestamp>.html** - HTML version
- **report_<JID>_<AID>_<timestamp>.html** - Individual comparison report

### Main Dashboard
- **reports/index.html** - Interactive dashboard with all results
  - Filter by status, quality, filename
  - Search functionality
  - Click-through to individual reports

### Logs
- **logs/comparison_pipeline_YYYYMMDD.log** - All operations logged

---

## Configuration Quick Reference

### Essential Settings (required)

```python
# config.py - Edit these for your environment

OLD_FOLDER = Path(r"d:\your\path\OLD")           # Original documents
NEW_FOLDER = Path(r"d:\your\path\NEW")           # Revised documents
UNC_BASE_PATH = r"\\your-server\CUTOOL\ELSEVIER" # Network path to originals
```

### Comparison Settings (optional, defaults are good)

```python
USE_WORD_COM = True           # Use Microsoft Word (recommended)
USE_FALLBACK = True           # Fallback if Word unavailable (recommended)
DIFF_GRANULARITY = "WORD"     # PARAGRAPH, SENTENCE, or WORD
```

### Watcher Settings (for automation)

```python
WATCH_DELAY_SECONDS = 2       # Wait before processing (good default)
WATCH_PATTERNS = ["*.docx"]   # File patterns (change if needed)
```

### Logging (for debugging)

```python
LOG_LEVEL = "INFO"            # INFO or DEBUG for troubleshooting
```

---

## Usage Examples

### Example 1: Process All Files Once

```powershell
# Place all revised files in NEW/
# Then run:
python main.py

# Results appear automatically:
# - Console shows progress
# - Browser opens dashboard
# - Files saved to reports/<JID>/<AID>/
```

### Example 2: Monitor for New Files

```powershell
# Start watcher:
python watch.py

# In another window, copy files to NEW/ as they arrive:
# They'll be processed automatically within 2-3 seconds

# Dashboard updates in real-time
# Press Ctrl+C in watcher window to stop
```

### Example 3: Check Logs

```powershell
# View today's log:
Get-Content logs\comparison_pipeline_20260426.log -Tail 50

# Follow live log (like tail -f):
Get-Content logs\comparison_pipeline_*.log -Wait
```

---

## Advanced: Custom Configuration

For detailed configuration options, see `README.md` or `config.py` comments.

Common customizations:
- Change diff granularity
- Adjust timeouts
- Modify cleanup settings
- Configure logging levels

---

## Performance Notes

- **First run**: Expect 1-2 minutes for setup
- **Batch processing**: ~30-60 seconds per document (depends on size)
- **File watcher**: Real-time, responds within 2-3 seconds
- **Dashboard**: Instant, updates automatically

---

## Need Help?

1. **Check logs**: `logs/comparison_pipeline_*.log`
2. **Enable DEBUG**: Set `LOG_LEVEL = "DEBUG"` in config.py
3. **Verify files**: Check naming format, folder paths
4. **See README.md**: Full documentation and troubleshooting

---

## Success Indicators

✓ All working if you see:
- "✓ File watcher started successfully" (for watch.py)
- "✓ Comparison document saved" (in logs)
- Dashboard appears in browser
- Results in reports/ folder

---

**Ready to go!** Start with `python main.py` for your first run. 🚀

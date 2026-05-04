# Playwright Frontend Test Automation

This repository contains **two** automation scripts for web-based workflows using Playwright and Excel:

1. **`test_automation.py`** — Original openpyxl-based script for test cases with expected outputs
2. **`automation_robust.py`** — New Pandas-based script with row-by-row saves and comprehensive error handling (recommended for production)

---

## Quick Start: automation_robust.py (Recommended)

The new `automation_robust.py` script is production-ready with:
- ✅ Save-after-each-row (no data loss on crash)
- ✅ Pandas-based Excel I/O
- ✅ Comprehensive error handling and logging
- ✅ Random delays to mimic human behavior (1-3 seconds)
- ✅ Detailed selector placeholders with Chrome Inspect instructions
- ✅ Headless=False (visible browser)

### Files
- `automation_robust.py` — Main automation script
- `requirements.txt` — Python dependencies
- `Assignment 1 - Test cases.xlsx` — Test data workbook (2 sheets available)
- `automation_log.txt` — Detailed execution log (created on first run)

### Setup

1. **Ensure Python 3.10+:**
```powershell
python --version
```

2. **Create and activate virtual environment:**
```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

3. **Install dependencies:**
```powershell
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

4. **Install Playwright browsers (one-time):**
```powershell
.\.venv\Scripts\python.exe -m playwright install chromium
```

### Run the Script

Basic run:
```powershell
.\.venv\Scripts\python.exe automation_robust.py
```

The script will:
1. Load `Assignment 1 - Test cases.xlsx` (sheet: `Formatted Test cases`)
2. Open the browser with visible UI (`headless=False`)
3. Read each row's `Input` column
4. Automate the translation workflow on https://www.pixelssuite.com/chat-translator
5. Write results to `Actual output` column
6. **Save after every single row** (prevents progress loss)
7. Log all activity to `automation_log.txt`

### Customization

#### 1. Change Excel File or Sheet
Edit these lines in `automation_robust.py`:
```python
EXCEL_FILE = Path(__file__).parent / "Assignment 1 - Test cases.xlsx"
SHEET_NAME = "Formatted Test cases"
```

#### 2. Adjust Timing
```python
RANDOM_DELAY_MIN = 1.0  # Minimum delay (seconds)
RANDOM_DELAY_MAX = 3.0  # Maximum delay (seconds)
DEFAULT_TIMEOUT = 60000  # Playwright timeout (milliseconds)
HEADLESS = False  # Set True to hide browser
```

#### 3. Fix Selectors (Most Important!)

The script uses **placeholder selectors** that must be updated to match your website:

```python
INPUT_SELECTOR = 'textarea[placeholder*="English"]'
OUTPUT_SELECTOR = 'textarea[placeholder*="Sinhala"]'
BUTTON_SELECTOR = 'button:has-text("Transliterate")'
```

**How to find the correct selectors:**

1. Open https://www.pixelssuite.com/chat-translator in Chrome/Edge
2. Right-click the **input field** → **Inspect** (opens DevTools)
3. In the Elements tab, look for the `<textarea>` or `<input>` tag
4. Copy the selector, e.g., `textarea[placeholder*="English"]`
5. Repeat for output field and button
6. Update the script with your selectors

**Common selector patterns:**
- `textarea` — any textarea
- `textarea[placeholder*="English"]` — textarea with "English" in placeholder attribute
- `input[type="text"]` — any text input
- `#my-input` — element with id="my-input"
- `.input-class` — element with class="input-class"
- `button:has-text("Transliterate")` — button containing exact text
- `button >> text=Transliterate` — alternative Playwright syntax

#### 4. Column Names
If your Excel columns differ, update:
```python
INPUT_COLUMN = "Input"
ACTUAL_OUTPUT_COLUMN = "Actual output"
STATUS_COLUMN = "Status"
```

### Output & Logs

- **Results**: Updated `Assignment 1 - Test cases.xlsx` with:
  - `Actual output` column filled
  - `Status` column: `PASS`, `ERROR: <reason>`, or `ERROR: No output received`
- **Logs**: `automation_log.txt` with detailed timestamps and errors

Example log:
```
2026-05-04 10:30:45,123 - INFO - Loaded 50 rows from Formatted Test cases
2026-05-04 10:30:45,124 - INFO - Starting automation with headless=False
2026-05-04 10:30:45,125 - INFO - Opening https://www.pixelssuite.com/chat-translator...
2026-05-04 10:30:47,234 - INFO - Website loaded successfully
2026-05-04 10:30:48,345 - INFO - Processing row 0: mokada oyata mata call ekak denna bari?...
2026-05-04 10:30:50,456 - INFO -   -> Row 0: Got output: მოკად ოяата მატა...
2026-05-04 10:30:50,457 - DEBUG - Row 0: Saved to Excel
```

### Error Handling

If a row fails:
- The script **logs the error** with row number and reason
- **Continues to the next row** (doesn't stop)
- **Saves the file anyway** (with `ERROR: <reason>` status)
- If Excel file is locked, saves to a timestamped backup file

Example error in Excel:
```
Status: ERROR: Failed to fill input: TimeoutError
```

### Troubleshooting

**Q: "Element not found" errors**
- A: Update the selectors in the script. Use Chrome Inspect (right-click → Inspect) to find the correct CSS selectors.

**Q: "No output received after retries"**
- A: Increase `DEFAULT_TIMEOUT` or `RANDOM_DELAY_MAX`. The website might be slow.

**Q: Script stops unexpectedly**
- A: Check `automation_log.txt` for the exact error. The script saves results after each row, so your progress is preserved.

**Q: File "is being used by another process"**
- A: Close the Excel file in Excel before running. The script saves a timestamped backup if the main file is locked.

**Q: Browser doesn't appear**
- A: Ensure `HEADLESS = False` in the script. If still not visible, check that Playwright browsers are installed: `.\.venv\Scripts\python.exe -m playwright install chromium`

---

## Original Script: test_automation.py

The original script uses `openpyxl` and is designed for test cases with expected outputs (PASS/FAIL comparison).

**Usage:**
```powershell
.\.venv\Scripts\python.exe test_automation.py --sheet "Formatted Test cases" --headless
```

**Key differences from `automation_robust.py`:**
- Compares actual vs. expected output (PASS/FAIL)
- Uses openpyxl instead of Pandas
- Saves periodically, not after each row
- Fewer logging details

See sections below for more details.

---

## File Structure

```
d:\Playwright_project\
├── automation_robust.py          # NEW: Recommended production script (Pandas-based)
├── test_automation.py            # Original script (openpyxl-based)
├── create_tests_xlsx.py          # Helper: Creates Excel from CSV
├── apply_template.py             # Helper: Formats Excel sheet
├── requirements.txt              # Python dependencies
├── README.md                      # This file
├── automation_log.txt            # Log file (auto-created)
├── Assignment 1 - Test cases.xlsx # Main workbook (2 sheets)
│   ├── "Formatted Test cases"    # Used by automation_robust.py
│   └── " Test cases"              # Used by test_automation.py (legacy)
└── Assignment 1 - Test cases.csv  # Source CSV
```

---

## Prerequisites

- **Python 3.10+**
- **Windows PowerShell** (examples use PS syntax)

## Full Setup (from scratch)

```powershell
# 1. Navigate to project
cd D:\Playwright_project

# 2. Create venv
python -m venv .venv

# 3. Activate
.\.venv\Scripts\Activate.ps1

# 4. Upgrade pip
.\.venv\Scripts\python.exe -m pip install --upgrade pip

# 5. Install dependencies
.\.venv\Scripts\python.exe -m pip install -r requirements.txt

# 6. Install browsers (one-time)
.\.venv\Scripts\python.exe -m playwright install chromium

# 7. Run the script
.\.venv\Scripts\python.exe automation_robust.py
```

---

## Advanced Usage

### Save to Different File
Modify the script:
```python
EXCEL_FILE = Path(__file__).parent / "my_custom_file.xlsx"
```

### Use Headless Mode
For background execution without showing the browser:
```python
HEADLESS = True  # Add to script or change
```

### Adjust Delays
For faster or slower execution:
```python
RANDOM_DELAY_MIN = 0.5  # Faster
RANDOM_DELAY_MAX = 1.5
```

---

## Next Steps / Recommendations

1. **Update selectors** in `automation_robust.py` to match your website (using Chrome Inspect)
2. **Run once** to verify it works and check `automation_log.txt` for any errors
3. **Adjust timing** if the website is slower/faster than expected
4. **Set `HEADLESS=True`** if you want background execution

---

## Support & Debugging

- **Log file**: `automation_log.txt` contains all activity and errors
- **Chrome Inspect**: Right-click any element → Inspect to find selectors
- **Playwright docs**: https://playwright.dev/python/ (advanced locators and APIs)

---

**Version**: 2.0 (with robust Pandas-based script)  
**Last updated**: May 4, 2026

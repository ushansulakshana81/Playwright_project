"""
Robust Web-based Workflow Automation using Playwright and Pandas

This script reads test cases from an Excel file, automates a web-based translation workflow,
and saves results after each row to prevent data loss.

Key Features:
- Pandas-based Excel I/O for easy manipulation
- Save-after-each-row to prevent progress loss on crashes
- Comprehensive error handling and logging
- Random delays to mimic human behavior
- Detailed selector placeholders with Chrome Inspect instructions
"""

import pandas as pd
import logging
import sys
import time
import random
from pathlib import Path
from playwright.sync_api import sync_playwright
from typing import Optional, Tuple

# ============================================================================
# CONFIGURATION
# ============================================================================

EXCEL_FILE = Path(__file__).parent / "Assignment 1 - Test cases.xlsx"
SHEET_NAME = "Formatted Test cases"

# Output columns
INPUT_COLUMN = "Input"
EXPECTED_OUTPUT_COLUMN = "Expected output"
ACTUAL_OUTPUT_COLUMN = "Actual output"
STATUS_COLUMN = "Status"

# Timing and behavior
RANDOM_DELAY_MIN = 1.0  # seconds
RANDOM_DELAY_MAX = 3.0  # seconds
DEFAULT_TIMEOUT = 60000  # milliseconds
HEADLESS = False  # Set to True to run headless

# ============================================================================
# SELECTOR CONFIGURATION & INSTRUCTIONS
# ============================================================================

# HOW TO FIND SELECTORS:
# 1. Open https://www.pixelssuite.com/chat-translator in Chrome/Edge
# 2. Right-click on the element you want to select → Inspect → DevTools opens
# 3. Hover over elements in the DevTools Elements tab to highlight them on page
# 4. For textareas: look for <textarea> tags (you can use CSS selectors like textarea, input[type='text'], etc.)
# 5. For buttons: look for <button> tags with text like "Transliterate" or similar
# 6. For output divs: look for divs displaying translated text (often classes like .output, .result, etc.)

# Actual selectors from the website HTML
INPUT_SELECTOR = 'textarea[placeholder*="Type your English text here"]'
"""
Input textarea selector.
HTML: <textarea class="w-full h-56 resize-y rounded-lg ring-1 ring-slate-300 p-3 pb-8" 
                 placeholder="Type your English text here…"></textarea>
"""

OUTPUT_SELECTOR = 'textarea[placeholder*="Transliterated Sinhala will appear here"]'
"""
Output textarea selector.
HTML: <textarea class="w-full h-56 resize-y rounded-lg ring-1 ring-slate-300 p-3" 
                 placeholder="Transliterated Sinhala will appear here…"></textarea>
"""

BUTTON_SELECTOR = 'button.btn:has-text("Transliterate")'
"""
Transliterate button selector.
HTML: <button class="btn">Transliterate</button>
"""

# ============================================================================
# LOGGING SETUP
# ============================================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler(Path(__file__).parent / "automation_log.txt"),
    ],
)
logger = logging.getLogger(__name__)


# ============================================================================
# HELPER FUNCTIONS
# ============================================================================


def random_delay(min_sec: float = RANDOM_DELAY_MIN, max_sec: float = RANDOM_DELAY_MAX):
    """Add a random delay to mimic human behavior."""
    delay = random.uniform(min_sec, max_sec)
    time.sleep(delay)


def safe_clear_input(page, locator, retries: int = 3):
    """Safely clear an input field (textarea, input, etc.)."""
    for attempt in range(retries):
        try:
            locator.click(timeout=5000)
            page.keyboard.press("Control+A")
            page.keyboard.press("Delete")
            # Also try fill with empty string
            locator.fill("")
            return True
        except Exception as e:
            logger.debug(f"Clear attempt {attempt + 1} failed: {e}")
            time.sleep(0.2)
    return False


def safe_read_output(page, output_locator) -> str:
    """
    Safely read output from various element types.
    Tries multiple methods to extract text.
    """
    methods = [
        ("input_value", lambda: output_locator.input_value()),
        ("inner_text", lambda: output_locator.inner_text()),
        ("text_content", lambda: output_locator.text_content()),
        ("evaluate", lambda: output_locator.evaluate("el => el.value || el.textContent || ''")),
    ]

    for method_name, method_func in methods:
        try:
            value = method_func()
            if value and isinstance(value, str):
                return value.strip()
        except Exception as e:
            logger.debug(f"Read method '{method_name}' failed: {e}")
            continue

    return ""


def process_row(
    page,
    row_index: int,
    input_text: str,
    df: pd.DataFrame,
) -> Tuple[bool, Optional[str]]:
    """
    Process a single row: input text, trigger translation, capture output.

    Returns:
        (success: bool, output_text: str or None)
    """
    try:
        logger.info(f"Processing row {row_index}: {input_text[:50]}...")

        # Random delay to mimic human
        random_delay()

        # Locate elements
        try:
            input_elem = page.locator(INPUT_SELECTOR)
            output_elem = page.locator(OUTPUT_SELECTOR)
            button_elem = page.locator(BUTTON_SELECTOR)

            if not input_elem.count():
                return False, "Input element not found"
            if not output_elem.count():
                return False, "Output element not found"
            if not button_elem.count():
                return False, "Button element not found"
        except Exception as e:
            return False, f"Selector error: {e}"

        # Clear and fill input
        safe_clear_input(page, input_elem)
        random_delay(0.5, 1.5)

        try:
            input_elem.fill(input_text)
        except Exception as e:
            return False, f"Failed to fill input: {e}"

        # Random delay before clicking
        random_delay(0.5, 1.5)

        # Click button
        try:
            button_elem.click()
        except Exception as e:
            return False, f"Failed to click button: {e}"

        # Wait for output (retry a few times)
        max_retries = 5
        for attempt in range(max_retries):
            page.wait_for_timeout(1000)  # Wait 1 second between attempts
            output_text = safe_read_output(page, output_elem)
            if output_text:
                logger.info(f"  -> Row {row_index}: Got output: {output_text[:50]}...")
                return True, output_text
            logger.debug(f"  -> Attempt {attempt + 1}: No output yet, retrying...")

        return False, "No output received after retries"

    except Exception as e:
        logger.error(f"Error processing row {row_index}: {e}", exc_info=True)
        return False, str(e)


def main():
    """Main automation workflow."""
    if not EXCEL_FILE.exists():
        logger.error(f"Excel file not found: {EXCEL_FILE}")
        return

    # Load workbook
    try:
        df = pd.read_excel(EXCEL_FILE, sheet_name=SHEET_NAME)
        logger.info(f"Loaded {len(df)} rows from {SHEET_NAME}")
    except Exception as e:
        logger.error(f"Failed to load Excel file: {e}")
        return

    # Validate columns
    if INPUT_COLUMN not in df.columns:
        logger.error(f"Column '{INPUT_COLUMN}' not found. Available: {list(df.columns)}")
        return

    # Ensure output columns exist
    if ACTUAL_OUTPUT_COLUMN not in df.columns:
        df[ACTUAL_OUTPUT_COLUMN] = ""
    if STATUS_COLUMN not in df.columns:
        df[STATUS_COLUMN] = ""
    if EXPECTED_OUTPUT_COLUMN not in df.columns:
        logger.warning(f"Column '{EXPECTED_OUTPUT_COLUMN}' not found. Status will not be compared.")

    logger.info(f"Starting automation with headless={HEADLESS}")
    logger.info(f"Selectors: INPUT={INPUT_SELECTOR}, OUTPUT={OUTPUT_SELECTOR}, BUTTON={BUTTON_SELECTOR}")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS)
        page = browser.new_page()
        page.set_default_timeout(DEFAULT_TIMEOUT)

        # Navigate to website
        try:
            logger.info("Opening https://www.pixelssuite.com/chat-translator...")
            page.goto("https://www.pixelssuite.com/chat-translator", wait_until="domcontentloaded")
            page.wait_for_timeout(2000)  # Extra wait for JS to load
            logger.info("Website loaded successfully")
        except Exception as e:
            logger.error(f"Failed to load website: {e}")
            browser.close()
            return

        # Process each row
        processed_count = 0
        error_count = 0

        for idx, row in df.iterrows():
            input_text = row.get(INPUT_COLUMN, "")
            current_output = row.get(ACTUAL_OUTPUT_COLUMN, "")
            expected_output = row.get(EXPECTED_OUTPUT_COLUMN, "")

            # Skip if input is empty or output already exists
            if pd.isna(input_text) or str(input_text).strip() == "":
                logger.debug(f"Row {idx}: Skipping (empty input)")
                continue

            if pd.notna(current_output) and str(current_output).strip() != "":
                logger.debug(f"Row {idx}: Skipping (output already exists)")
                continue

            # Process the row
            success, output_text = process_row(page, idx, str(input_text).strip(), df)

            if success:
                df.at[idx, ACTUAL_OUTPUT_COLUMN] = output_text
                
                # Compare with expected output if available
                if pd.notna(expected_output) and str(expected_output).strip() != "":
                    expected_str = str(expected_output).strip()
                    actual_str = str(output_text).strip()
                    if actual_str == expected_str:
                        df.at[idx, STATUS_COLUMN] = "OK"
                        logger.info(f"Row {idx}: Status = OK (output matches expected)")
                    else:
                        df.at[idx, STATUS_COLUMN] = "FAIL"
                        logger.warning(f"Row {idx}: Status = FAIL (output mismatch)")
                        logger.warning(f"  Expected: {expected_str[:80]}")
                        logger.warning(f"  Actual:   {actual_str[:80]}")
                else:
                    df.at[idx, STATUS_COLUMN] = "OK"
                    logger.info(f"Row {idx}: Status = OK (no expected output to compare)")
                
                processed_count += 1
            else:
                df.at[idx, STATUS_COLUMN] = f"ERROR: {output_text}"
                error_count += 1
                logger.warning(f"Row {idx} failed: {output_text}")

            # Save after every row
            try:
                df.to_excel(EXCEL_FILE, sheet_name=SHEET_NAME, index=False)
                logger.debug(f"Row {idx}: Saved to Excel")
            except Exception as e:
                logger.error(f"Failed to save after row {idx}: {e}")
                # Try to save with a timestamped backup
                try:
                    backup_path = EXCEL_FILE.with_stem(f"{EXCEL_FILE.stem}_backup_{int(time.time())}")
                    df.to_excel(backup_path, sheet_name=SHEET_NAME, index=False)
                    logger.warning(f"Saved backup to {backup_path}")
                except Exception as backup_e:
                    logger.error(f"Failed to save backup: {backup_e}")

        browser.close()

        # Final summary
        logger.info("=" * 60)
        logger.info(f"Automation completed!")
        logger.info(f"  Processed: {processed_count}")
        logger.info(f"  Errors: {error_count}")
        logger.info(f"  Results saved to: {EXCEL_FILE}")
        logger.info("=" * 60)


if __name__ == "__main__":
    main()

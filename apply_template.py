from openpyxl import load_workbook
from pathlib import Path
import re

WORKBOOK = Path("Assignment 1 - Test cases.xlsx")
SOURCE_SHEET_NAME = " Test cases"
TARGET_SHEET_NAME = "Formatted Test cases"

# Desired header names and candidate source header tokens
DESIRED = [
    ("Test Case ID", ["tc id", "tcid", "test case id", "id"]),
    ("Input length type", ["length", "input length type", "input length", "length type"]),
    ("Input", ["input", "singlish", "singlish input", "test input", "text"]),
    ("Expected output", ["expected output", "expected_output", "expected", "sinhala"]),
    ("Actual output", ["actual output", "actual_output", "actual"]),
    ("Status", ["status", "result", "pass/fail", "pass fail"]),
]


def _normalize(s):
    if s is None:
        return ""
    return re.sub(r"[^a-z0-9]+", "", str(s).strip().lower())


def main():
    if not WORKBOOK.exists():
        print(f"Workbook not found: {WORKBOOK}")
        return

    wb = load_workbook(WORKBOOK)
    if SOURCE_SHEET_NAME in wb.sheetnames:
        ws = wb[SOURCE_SHEET_NAME]
    else:
        ws = wb.active

    # Read headers from first row
    header_row = 1
    max_col = ws.max_column or 1
    headers = {i: ws.cell(row=header_row, column=i).value for i in range(1, max_col + 1)}
    norm_map = { _normalize(v): i for i, v in headers.items() if v is not None }

    # Build mapping from desired header to source column index
    mapping = {}
    for desired, candidates in DESIRED:
        found = None
        # check candidates
        for cand in candidates:
            n = _normalize(cand)
            if n in norm_map:
                found = norm_map[n]
                break
        # fallback: try to match by substring against any header
        if not found:
            for n, idx in norm_map.items():
                for cand in candidates:
                    if _normalize(cand) in n or n in _normalize(cand):
                        found = idx
                        break
                if found:
                    break
        mapping[desired] = found

    # Create target sheet (remove if exists)
    if TARGET_SHEET_NAME in wb.sheetnames:
        del wb[TARGET_SHEET_NAME]
    t = wb.create_sheet(TARGET_SHEET_NAME)

    # Write headers
    for c_idx, (desired, _) in enumerate(DESIRED, start=1):
        t.cell(row=1, column=c_idx).value = desired

    # Copy rows
    for r in range(2, ws.max_row + 1):
        # stop if entire row empty
        empty = True
        for c in range(1, max_col + 1):
            if ws.cell(row=r, column=c).value not in (None, ""):
                empty = False
                break
        if empty:
            continue
        for c_idx, (desired, _) in enumerate(DESIRED, start=1):
            src_col = mapping.get(desired)
            val = None
            if src_col:
                val = ws.cell(row=r, column=src_col).value
            t.cell(row=r, column=c_idx).value = val

    wb.save(WORKBOOK)
    print(f"Added sheet '{TARGET_SHEET_NAME}' to {WORKBOOK}")


if __name__ == '__main__':
    main()

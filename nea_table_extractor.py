#!/usr/bin/env python3
"""
nea_table_extractor.py
======================
Extract tables from Nepal Electricity Authority (NEA) Annual Report PDFs
and export them to a formatted Excel workbook (.xlsx).

Usage
-----
    python nea_table_extractor.py

The script prompts for:
    1. The folder where the NEA Annual Report PDFs are saved
    2. Which report to use (picked by number from a list of the PDFs found)
    3. Page numbers to extract (e.g. 45 or 45,46,47 or 45-48)
It then offers to extract from another report in the same folder.

Output
------
    <folder>/Output/<pdf_basename>_tables.xlsx  — one sheet per requested page.
    The Output folder is created inside the chosen folder if it does not exist.

Tested on NEA Annual Reports 2016, 2019 and 2022 (see README). Other years may work but are untested.
When pdfplumber finds no table, a text fallback parses whitespace-aligned lines into rows and columns.

Settings: an optional settings.json next to this script overrides the defaults
in DEFAULT_SETTINGS (see settings.example.json). Without it, defaults are used.

Dependencies
------------
    pip install pdfplumber openpyxl

Author : Rabin Shrestha
License: MIT
"""

import sys
import re
import os
import json
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

# NEA header background — dark navy used across most report years
HEADER_FILL   = PatternFill("solid", fgColor="1F3864")
HEADER_FONT   = Font(name="Arial", bold=True, color="FFFFFF", size=9)
DATA_FONT     = Font(name="Arial", size=9)
ALT_FILL      = PatternFill("solid", fgColor="EBF0F8")   # alternating row tint
THIN          = Side(style="thin", color="BFBFBF")
THICK         = Side(style="medium", color="4472C4")
THIN_BORDER   = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# pdfplumber extraction strategies, tried in order until tables are found
EXTRACTION_STRATEGIES = [
    # Strategy 1 — strict: both axes use drawn lines (best for gridded tables)
    {
        "label": "lines",
        "settings": {
            "vertical_strategy":   "lines",
            "horizontal_strategy": "lines",
            "snap_tolerance":      5,
            "join_tolerance":      3,
            "edge_min_length":     10,
        },
    },
    # Strategy 2 — mixed: vertical lines + horizontal text alignment
    # (uses drawn vertical lines for columns and text alignment for rows)
    {
        "label": "lines+text_h",
        "settings": {
            "vertical_strategy":   "lines",
            "horizontal_strategy": "text",
            "snap_tolerance":      5,
            "join_tolerance":      3,
            "text_x_tolerance":    3,
            "text_y_tolerance":    3,
        },
    },
    # Strategy 3 — pure text: infer rows and columns from word positions
    # (last resort for narrative-heavy pages with no visible table borders)
    {
        "label": "text+text",
        "settings": {
            "vertical_strategy":   "text",
            "horizontal_strategy": "text",
            "snap_tolerance":      5,
            "join_tolerance":      3,
            "text_x_tolerance":    3,
            "text_y_tolerance":    3,
        },
    },
]

# ---------------------------------------------------------------------------
# Adjustable settings (optional settings.json next to this script)
# ---------------------------------------------------------------------------

SETTINGS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "settings.json")

DEFAULT_SETTINGS = {
    # Text fallback keeps a line only if it matches one of these regex
    # patterns (joined with "|", case-insensitive).
    "text_fallback_keywords": [
        r"\d", r"S\.N", r"S\.No", "Shrawan", "Bhadra", "Ashwin", "Kartik",
        "Province", "GWh", "MWh", "MW", "MVA", "NRs", "IPP", "NEA",
        "Domestic", "Commercial", "Industrial", "Total", "Import", "Export",
    ],
    # Text fallback drops lines longer than this (likely prose)
    "max_line_length": 140,
    # A whitespace gap marks a column if it appears in at least this share
    # of data lines, and in at least min_gap_rows lines
    "column_gap_threshold": 0.35,
    "min_gap_rows": 2,
    # A real table must have at least this many non-empty cells; smaller
    # results are page banners or header fragments (e.g. "A YEAR IN REVIEW").
    "min_filled_cells": 4,
    # Minimum rows/cols to accept a table (min_rows also applies to the
    # text-fallback result)
    "min_rows": 2,
    "min_cols": 2,
    # pdfplumber strategies to try, in order (labels from EXTRACTION_STRATEGIES)
    "strategies": [s["label"] for s in EXTRACTION_STRATEGIES],
}


def _check_setting(key: str, value) -> str | None:
    """Return a short error message if value is invalid for key, else None."""
    if key == "text_fallback_keywords":
        if (not isinstance(value, list) or not value
                or not all(isinstance(k, str) and k for k in value)):
            return "must be a non-empty list of non-empty text patterns"
        try:
            re.compile("|".join(value))
        except re.error as e:
            return f"invalid regex pattern ({e})"
    elif key == "strategies":
        labels = [s["label"] for s in EXTRACTION_STRATEGIES]
        if (not isinstance(value, list) or not value
                or not all(isinstance(v, str) and v in labels for v in value)
                or len(set(value)) != len(value)):
            return f"must be a non-empty list of distinct names from {labels}"
    elif key == "column_gap_threshold":
        if (isinstance(value, bool) or not isinstance(value, (int, float))
                or not 0 < value <= 1):
            return "must be a number above 0 and at most 1"
    elif isinstance(value, bool) or not isinstance(value, int) or value < 1:
        return "must be a whole number of 1 or more"
    return None


def load_settings(path: str = SETTINGS_FILE) -> tuple[dict, str]:
    """
    Merge an optional settings.json over DEFAULT_SETTINGS.

    No file → all defaults. Unreadable file → all defaults plus a warning.
    Missing value → its default. Invalid value or unknown key → default /
    ignored, with a short warning. Returns (settings, one-line status).
    """
    settings = dict(DEFAULT_SETTINGS)
    if not os.path.isfile(path):
        return settings, "Settings: defaults (no settings.json found)"
    try:
        with open(path, encoding="utf-8-sig") as f:
            user = json.load(f)
        if not isinstance(user, dict):
            raise ValueError("top level must be an object { ... }")
    except (OSError, ValueError) as e:
        print(f"  ⚠  settings.json could not be read ({e}); using defaults.")
        return settings, "Settings: defaults (settings.json could not be read)"

    changed = []
    for key, value in user.items():
        if key not in DEFAULT_SETTINGS:
            print(f"  ⚠  settings.json: unknown key '{key}' ignored.")
            continue
        error = _check_setting(key, value)
        if error:
            default = DEFAULT_SETTINGS[key]
            shown = "the default" if isinstance(default, list) else f"default {default}"
            print(f"  ⚠  settings.json: '{key}' {error}; using {shown}.")
            continue
        settings[key] = value
        if value != DEFAULT_SETTINGS[key]:
            changed.append(key)
    detail = f"changed: {', '.join(changed)}" if changed else "no values changed"
    return settings, f"Settings: settings.json ({detail})"


def use_settings(settings: dict) -> None:
    """Make settings active and compile the text-fallback keyword pattern."""
    global SETTINGS, KEYWORD_PATTERN
    SETTINGS = settings
    KEYWORD_PATTERN = re.compile(
        "|".join(settings["text_fallback_keywords"]), re.IGNORECASE
    )


use_settings(dict(DEFAULT_SETTINGS))   # defaults until main() loads the file


def is_real_table(table: list[list[str]]) -> bool:
    """Reject banner/heading fragments that pdfplumber mistakes for tables."""
    filled = [c for row in table for c in row if c]
    rows_with_data = sum(1 for row in table if sum(1 for c in row if c) >= 2)
    return len(filled) >= SETTINGS["min_filled_cells"] and rows_with_data >= 2


# ---------------------------------------------------------------------------
# Parsing helpers
# ---------------------------------------------------------------------------

def parse_page_input(raw: str) -> list[int]:
    """
    Convert a user page-number string into a sorted list of 1-based ints.

    Accepts:
        "45"          → [45]
        "45,46,47"    → [45, 46, 47]
        "45-48"       → [45, 46, 47, 48]
        "45,47-49,52" → [45, 47, 48, 49, 52]

    Raises ValueError for invalid tokens.
    """
    pages = set()
    for token in raw.replace(" ", "").split(","):
        if "-" in token:
            parts = token.split("-")
            if len(parts) != 2:
                raise ValueError(f"Invalid range: '{token}'")
            start, end = int(parts[0]), int(parts[1])
            if start > end:
                raise ValueError(f"Range start > end: '{token}'")
            pages.update(range(start, end + 1))
        else:
            pages.add(int(token))
    return sorted(pages)


def is_numeric_cell(value: str) -> bool:
    """Return True if the cell content looks like a number (with commas/parens)."""
    if value is None:
        return False
    cleaned = value.strip().replace(",", "").replace("(", "-").replace(")", "")
    try:
        float(cleaned)
        return True
    except ValueError:
        return False


def clean_cell(value) -> str:
    """Normalise a raw cell value: strip whitespace, collapse internal newlines."""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


# ---------------------------------------------------------------------------
# Text-fallback parser
# ---------------------------------------------------------------------------

def text_to_table(text: str) -> list[list[str]]:
    """
    Convert plain-text page content to a list-of-rows table.

    Heuristic approach used when pdfplumber finds no bordered table:
    1. Split text into lines.
    2. Drop lines that are clearly prose (long sentences) or page footers.
    3. Detect column alignment by finding consistent whitespace gaps
       across multiple lines.
    4. Split each line at those gap positions.

    Used when none of the pdfplumber strategies finds a table: rebuilds
    rows and columns from whitespace-aligned text.
    """
    lines = [ln for ln in text.splitlines() if ln.strip()]

    # Keep only lines that look data-like:
    # - not too long (prose lines typically > 120 chars; limit is max_line_length)
    # - contain at least one digit or a known NEA keyword (text_fallback_keywords)
    data_lines = [
        ln for ln in lines
        if len(ln) <= SETTINGS["max_line_length"] and KEYWORD_PATTERN.search(ln)
    ]

    if not data_lines:
        return []

    # Find column-split positions: gaps of ≥ 3 spaces that appear in at
    # least column_gap_threshold (default 35 %) of data lines, and in at
    # least min_gap_rows lines — these mark column boundaries.
    gap_pattern = re.compile(r" {3,}")
    gap_positions: dict[int, int] = {}
    for line in data_lines:
        seen_in_line = set()
        for m in gap_pattern.finditer(line):
            pos = m.start()
            rounded = (pos // 4) * 4          # bucket to nearest 4 chars
            if rounded not in seen_in_line:
                gap_positions[rounded] = gap_positions.get(rounded, 0) + 1
                seen_in_line.add(rounded)

    threshold = max(SETTINGS["min_gap_rows"],
                    len(data_lines) * SETTINGS["column_gap_threshold"])
    split_cols = sorted(p for p, count in gap_positions.items() if count >= threshold)

    if not split_cols:
        # No consistent gaps → treat each line as a single cell
        return [[ln.strip()] for ln in data_lines]

    # Split each line at the detected column boundaries
    rows = []
    for line in data_lines:
        row = []
        prev = 0
        for col in split_cols:
            cell = line[prev:col].strip() if col <= len(line) else ""
            row.append(cell)
            prev = col
        row.append(line[prev:].strip())   # last column
        rows.append(row)

    # Pad all rows to the same width
    max_cols = max(len(r) for r in rows)
    rows = [r + [""] * (max_cols - len(r)) for r in rows]

    return rows


# ---------------------------------------------------------------------------
# Core extraction
# ---------------------------------------------------------------------------

def extract_tables_from_page(
    pdf: pdfplumber.PDF,
    page_number: int,          # 1-based
) -> tuple[list[list[list[str]]], str]:
    """
    Extract all tables from a single PDF page.

    Returns
    -------
    tables : list of tables, each table is a list of rows (list of str)
    strategy_used : human-readable label of the strategy that succeeded
    """
    page = pdf.pages[page_number - 1]   # convert to 0-based index

    # --- Try each selected pdfplumber strategy in order ---
    by_label = {s["label"]: s for s in EXTRACTION_STRATEGIES}
    for label in SETTINGS["strategies"]:
        strategy = by_label[label]
        raw_tables = page.extract_tables(table_settings=strategy["settings"])
        # Keep only results that meet the minimum size threshold
        valid = [
            t for t in raw_tables
            if t and len(t) >= SETTINGS["min_rows"]
            and len(t[0]) >= SETTINGS["min_cols"]
        ]
        cleaned = [
            [[clean_cell(cell) for cell in row] for row in table]
            for table in valid
        ]
        # Drop banner/heading fragments, keep only real tables
        cleaned = [t for t in cleaned if is_real_table(t)]
        if cleaned:
            return cleaned, strategy["label"]

    # --- Fallback: parse page text heuristically ---
    page_text = page.extract_text() or ""
    fallback_table = text_to_table(page_text)
    if fallback_table and len(fallback_table) >= SETTINGS["min_rows"]:
        return [fallback_table], "text-fallback"

    return [], "none"


# ---------------------------------------------------------------------------
# Terminal preview
# ---------------------------------------------------------------------------

def print_table_preview(
    tables: list[list[list[str]]],
    page_number: int,
    strategy: str,
    max_rows: int = 8,
    max_col_width: int = 22,
) -> None:
    """Print a compact preview of extracted tables to the terminal."""
    print(f"\n{'─' * 70}")
    print(f"  Page {page_number}  │  Strategy: {strategy}  │  {len(tables)} table(s) found")
    print(f"{'─' * 70}")

    if not tables:
        print("  ⚠  No table data extracted from this page.")
        return

    for t_idx, table in enumerate(tables):
        n_rows = len(table)
        n_cols = len(table[0]) if table else 0
        print(f"\n  Table {t_idx + 1}:  {n_rows} rows × {n_cols} columns")

        # Determine column widths for display (capped at max_col_width)
        col_widths = []
        for c in range(n_cols):
            width = max(
                len(str(row[c])) if c < len(row) else 0
                for row in table[:max_rows]
            )
            col_widths.append(min(width, max_col_width))

        shown_rows = table[:max_rows]
        for r_idx, row in enumerate(shown_rows):
            cells = []
            for c_idx, cell in enumerate(row):
                w = col_widths[c_idx] if c_idx < len(col_widths) else max_col_width
                text = str(cell)[:w].ljust(w)
                cells.append(text)
            line = "  │ " + " │ ".join(cells) + " │"
            if r_idx == 0:
                # Header separator
                sep = "  ├─" + "─┼─".join("─" * w for w in col_widths) + "─┤"
                print("  ┌─" + "─┬─".join("─" * w for w in col_widths) + "─┐")
                print(line)
                print(sep)
            else:
                print(line)

        if n_rows > max_rows:
            print(f"  └─ ... {n_rows - max_rows} more rows not shown ...")
        else:
            print("  └─" + "─┴─".join("─" * w for w in col_widths) + "─┘")


# ---------------------------------------------------------------------------
# Excel writing
# ---------------------------------------------------------------------------

def _write_table_to_sheet(
    ws,                             # openpyxl worksheet
    table: list[list[str]],
    start_row: int = 1,
    start_col: int = 1,
) -> int:
    """
    Write one table into a worksheet starting at (start_row, start_col).

    Applies:
    - Dark header row (row 0 of the table)
    - Alternating row fills for readability
    - Right-aligned numeric cells
    - Thin grid borders on all cells
    - Auto-sized column widths (capped at 45)

    Returns the next available row after this table (with a 2-row gap).
    """
    n_cols = max(len(row) for row in table) if table else 0

    for r_idx, row in enumerate(table):
        excel_row = start_row + r_idx
        is_header = (r_idx == 0)

        for c_idx in range(n_cols):
            cell_value = row[c_idx] if c_idx < len(row) else ""
            cell = ws.cell(row=excel_row, column=start_col + c_idx, value=cell_value)

            # Font and fill
            if is_header:
                cell.font  = HEADER_FONT
                cell.fill  = HEADER_FILL
                cell.alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )
            else:
                cell.font = DATA_FONT
                # Alternating fill on even data rows
                if r_idx % 2 == 0:
                    cell.fill = ALT_FILL
                # Right-align numerics, left-align text
                if is_numeric_cell(cell_value):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(
                        horizontal="left", vertical="center", wrap_text=True
                    )

            cell.border = THIN_BORDER

    # --- Auto-size columns ---
    for c_idx in range(n_cols):
        col_letter = get_column_letter(start_col + c_idx)
        max_len = 0
        for r_idx in range(len(table)):
            cell_val = table[r_idx][c_idx] if c_idx < len(table[r_idx]) else ""
            max_len = max(max_len, len(str(cell_val)))
        # Clamp between 8 and 45 characters
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 8), 45)

    # Freeze the header row
    ws.freeze_panes = ws.cell(row=start_row + 1, column=start_col)

    # Return the row index after this table + a 2-row spacer
    return start_row + len(table) + 2


def write_excel(
    all_results: dict[int, tuple[list, str]],   # page_num → (tables, strategy)
    pdf_path: str,
) -> str:
    """
    Write all extracted tables into a single Excel workbook.

    One sheet per requested page. If a page yielded multiple tables,
    they are stacked vertically on the same sheet with a gap between them.

    Returns the output file path.
    """
    wb = Workbook()
    wb.remove(wb.active)   # remove the default blank sheet

    for page_num in sorted(all_results.keys()):
        tables, strategy = all_results[page_num]
        sheet_name = f"Page {page_num}"
        ws = wb.create_sheet(title=sheet_name)

        # Sheet-level tab colour: blue for success, grey for no data
        ws.sheet_properties.tabColor = "1F3864" if tables else "A6A6A6"

        # Metadata header block (rows 1–3)
        ws["A1"] = f"Source: {os.path.basename(pdf_path)}"
        ws["A2"] = f"Page: {page_num}   │   Extraction strategy: {strategy}"
        ws["A3"] = ""
        for row in [1, 2]:
            ws.cell(row=row, column=1).font = Font(
                name="Arial", italic=True, size=8, color="595959"
            )
        ws.row_dimensions[1].height = 14
        ws.row_dimensions[2].height = 14

        if not tables:
            ws["A4"] = "No table data found on this page."
            ws["A4"].font = Font(name="Arial", italic=True, color="FF0000")
            continue

        current_row = 4
        for t_idx, table in enumerate(tables):
            if len(tables) > 1:
                # Sub-label when multiple tables are on one page
                label_cell = ws.cell(row=current_row, column=1,
                                     value=f"Table {t_idx + 1}")
                label_cell.font = Font(name="Arial", bold=True, size=9,
                                       color="1F3864")
                current_row += 1

            current_row = _write_table_to_sheet(ws, table,
                                                start_row=current_row,
                                                start_col=1)

    # Output path: an "Output" folder inside the folder that holds the PDF
    pdf_dir  = os.path.dirname(os.path.abspath(pdf_path))
    pdf_base = os.path.splitext(os.path.basename(pdf_path))[0]
    out_dir  = os.path.join(pdf_dir, "Output")
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.join(out_dir, f"{pdf_base}_tables.xlsx")

    wb.save(out_path)
    return out_path


# ---------------------------------------------------------------------------
# Main entry point
# ---------------------------------------------------------------------------

def natural_key(filename: str):
    """Sort '2. Report' before '10. Report' (numbers compared as numbers)."""
    return [int(part) if part.isdigit() else part.lower()
            for part in re.split(r"(\d+)", filename)]


def ask_for_folder() -> tuple[str, list[str]]:
    """Ask for the folder holding the reports; return it and its PDF names."""
    while True:
        folder = input(
            "\n  Folder where the NEA reports (PDFs) are saved\n"
            "  (e.g.  D:\\NEA Reports   — press Enter for the current folder): "
        ).strip().strip('"').strip("'")   # allow paths pasted with quotes
        if not folder:
            folder = os.getcwd()
        folder = os.path.abspath(os.path.expanduser(folder))
        if not os.path.isdir(folder):
            print(f"  ✗  Folder not found: {folder}")
            continue
        pdfs = sorted(
            (f for f in os.listdir(folder) if f.lower().endswith(".pdf")),
            key=natural_key,
        )
        if not pdfs:
            print(f"  ✗  No PDF files in: {folder}")
            continue
        return folder, pdfs


def ask_for_report(folder: str, pdfs: list[str]) -> str:
    """List the PDFs in the folder and return the full path of the chosen one."""
    print(f"\n  PDF files in {folder}:")
    for i, name in enumerate(pdfs, start=1):
        size_mb = os.path.getsize(os.path.join(folder, name)) / 1_048_576
        print(f"    {i:>3}.  {name}   ({size_mb:.1f} MB)")
    while True:
        choice = input(f"\n  Choose a report by number [1–{len(pdfs)}]: ").strip()
        if choice.isdigit() and 1 <= int(choice) <= len(pdfs):
            return os.path.join(folder, pdfs[int(choice) - 1])
        print(f"  ✗  Please enter a number from 1 to {len(pdfs)}.")


def process_report(pdf_path: str) -> None:
    """Ask for page numbers in one report, extract tables, save to Excel."""
    # --- Open PDF and show page count ---
    try:
        pdf = pdfplumber.open(pdf_path)
        total_pages = len(pdf.pages)
        print(f"\n  ✔  Opened: {os.path.basename(pdf_path)}  ({total_pages} pages)")
    except Exception as e:
        print(f"\n  ✗  Could not open PDF: {e}")
        return

    # --- Prompt for page numbers ---
    while True:
        raw_pages = input(
            f"\n  Page number(s) to extract [1–{total_pages}]\n"
            "  (e.g.  45   or   45,46,47   or   45-48): "
        ).strip()
        if not raw_pages:
            print("  ✗  No pages entered. Please try again.")
            continue
        try:
            pages = parse_page_input(raw_pages)
        except (ValueError, IndexError) as e:
            print(f"  ✗  Invalid page input: {e}. Please try again.")
            continue

        # Validate all page numbers are in range
        out_of_range = [p for p in pages if p < 1 or p > total_pages]
        if out_of_range:
            print(f"  ✗  Page(s) out of range (1–{total_pages}): {out_of_range}")
            continue
        break

    print(f"\n  Extracting from {len(pages)} page(s): {pages}\n")

    # --- Extract tables from each page ---
    all_results: dict[int, tuple[list, str]] = {}
    failed_pages: list[tuple[int, str]] = []

    for page_num in pages:
        try:
            tables, strategy = extract_tables_from_page(pdf, page_num)
            all_results[page_num] = (tables, strategy)
            print_table_preview(tables, page_num, strategy)

        except Exception as e:
            reason = str(e)
            failed_pages.append((page_num, reason))
            all_results[page_num] = ([], f"ERROR: {reason}")
            print(f"\n  ✗  Page {page_num} failed: {reason}")

    pdf.close()

    # --- Report any failures ---
    if failed_pages:
        print(f"\n  ⚠  {len(failed_pages)} page(s) could not be extracted:")
        for pg, reason in failed_pages:
            print(f"       Page {pg}: {reason}")

    # --- Write Excel output ---
    print(f"\n{'─' * 70}")
    print("  Writing Excel file …")
    try:
        out_path = write_excel(all_results, pdf_path)
        print(f"\n  ✔  Saved: {out_path}")
        successful = sum(1 for t, _ in all_results.values() if t)
        print(f"     Pages with data : {successful} / {len(pages)}")
        print(f"     Sheets created  : {len(all_results)}")
    except Exception as e:
        print(f"\n  ✗  Failed to write Excel file: {e}")
        print("     (If the file is open in Excel, close it and try again.)")


def main() -> None:
    print("\n" + "═" * 70)
    print("  NEA Annual Report — Table Extractor")
    print("  Tested on NEA reports 2016, 2019 and 2022")
    print("═" * 70)

    settings, status = load_settings()
    use_settings(settings)
    print(f"  {status}")

    folder, pdfs = ask_for_folder()

    while True:
        pdf_path = ask_for_report(folder, pdfs)
        process_report(pdf_path)
        print("═" * 70)
        again = input("\n  Extract from another report in this folder? (y/n): ")
        if again.strip().lower() not in ("y", "yes"):
            break

    print("\n  Done.\n")


if __name__ == "__main__":
    main()
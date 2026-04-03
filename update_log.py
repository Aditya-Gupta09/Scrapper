"""
================================================================================
update_log.py — Applied Log Auto-Updater
Aditya Gupta | Internship Automation Platform v1.2
================================================================================

WHAT THIS DOES:
    Reads feed_YYYY-MM-DD.csv (scraper output) and appends new rows to
    applied_log.xlsx, skipping any listing URL already in the log.

    This eliminates Moment 1 manual work — you never paste CSV rows manually.

USAGE:
    # Auto-detect latest feed CSV in current folder
    python update_log.py

    # Specify a feed CSV explicitly
    python update_log.py --feed feed_2026-03-22.csv

    # Specify a different log location
    python update_log.py --log /path/to/applied_log.xlsx

    # Dry run — shows what would be added without writing anything
    python update_log.py --dry-run

    # Preview mode — shows a summary table of new rows before writing
    python update_log.py --preview

WHAT IT WRITES (columns A–P, the blue section only):
    A  listing_url        B  company           C  role_title
    D  platform           E  location          F  location_track
    G  work_mode_tag      H  date_posted       I  date_processed (today)
    J  stipend_tag        K  brand_score       L  brand_tier
    M  brand_note         N  legitimacy_score  O  worth_it_score
    P  track

WHAT IT NEVER TOUCHES:
    Columns Q–Z (Claude output + your actions) — these are always blank
    for new rows, ready for you to fill after the Claude run.
    Formulas in AA and AB are preserved automatically.

REQUIREMENTS:
    pip install openpyxl pandas

================================================================================
"""

import argparse
import csv
import os
import sys
from datetime import date, datetime
from pathlib import Path


# ── Column mapping: feed CSV field → log column letter ──────────────────────
# Matches exactly the Applied Log column structure built in applied_log.xlsx

LOG_COLUMN_MAP = {
    "A": ("job_url",          "listing_url"),
    "B": ("company",          "company"),
    "C": ("title",            "role_title"),
    "D": ("site",             "platform"),
    "E": ("location",         "location"),
    "F": ("location_track",   "location_track"),
    "G": ("work_mode_tag",    "work_mode_tag"),
    "H": ("date_posted",      "date_posted"),
    "I": (None,               "date_processed"),   # filled with today's date
    "J": ("stipend_tag",      "stipend_tag"),
    "K": ("brand_score",      "brand_score"),
    "L": ("brand_tier",       "brand_tier"),
    "M": ("brand_note",       "brand_note"),
    "N": ("authenticity_score", "authenticity_score"),
    "O": ("opportunity_score", "opportunity_score"),
    "P": ("_track",           "track"),
}

# Columns that need special value cleanup
NUMERIC_COLS  = {"K", "N", "O"}   # brand_score, legitimacy_score, worth_it_score
DATE_COLS     = {"H"}             # date_posted


def log(msg, level="INFO"):
    """Timestamped console output."""
    ts  = datetime.now().strftime("%H:%M:%S")
    sym = {"INFO": "  ", "PASS": "✓ ", "WARN": "⚠ ", "ERR": "✗ ", "DRY": "~ "}
    print(f"[{ts}] {sym.get(level,'  ')}{msg}")


def find_latest_feed(folder="."):
    """Auto-detect the most recent feed_YYYY-MM-DD.csv in a folder."""
    folder = Path(folder)
    feeds  = sorted(folder.glob("feed_*.csv"), reverse=True)
    if not feeds:
        return None
    return feeds[0]


def normalize(val):
    """Clean a string value safely."""
    if val is None:
        return ""
    return str(val).strip()
    
def first_present(row, *keys):
    for k in keys:
        val = row.get(k)
        if val not in (None, "", "nan", "None"):
            return val
    return ""


def clean_value(col_letter, raw_val):
    """
    Clean and type-convert a raw CSV value for writing to Excel.
    Returns None for empty/invalid values so Excel cell stays blank.
    """
    val = normalize(raw_val)

    # Empty / placeholder values → None (blank cell)
    if val in ("", "None", "nan", "N/A", "n/a", "—"):
        return None

    # Numeric columns — convert to float/int
    if col_letter in NUMERIC_COLS:
        try:
            f = float(val)
            return int(f) if f == int(f) else round(f, 2)
        except (ValueError, TypeError):
            return None

    # Date columns — parse to date object so Excel formats correctly
    if col_letter in DATE_COLS:
        for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d", "%B %d, %Y"):
            try:
                return datetime.strptime(val, fmt).date()
            except ValueError:
                continue
        return val   # keep as string if unparseable

    # Boolean-ish fields
    if val.lower() in ("true", "yes", "1"):
        return "YES"
    if val.lower() in ("false", "no", "0"):
        return "NO"

    # Truncate very long strings (brand_note, location_track can be verbose)
    if len(val) > 200:
        val = val[:197] + "..."

    return val


def load_applied_urls(log_path):
    """
    Read all existing listing_url values from column A of the Applied Log.
    Returns a set of normalized URL strings for O(1) dedup lookups.
    """
    try:
        import openpyxl
    except ImportError:
        log("openpyxl not installed. Run: pip install openpyxl", "ERR")
        sys.exit(1)

    applied = set()

    if not Path(log_path).exists():
        log(f"Log not found at '{log_path}' — will create a new one", "WARN")
        return applied

    try:
        wb = openpyxl.load_workbook(log_path, read_only=True, data_only=True)
        ws = wb.active

        # Find column A header to confirm structure
        header_row = next(ws.iter_rows(min_row=2, max_row=2, values_only=True))
        if not header_row or str(header_row[0]).lower().strip() != "listing_url":
            log("Column A header is not 'listing_url' — check log structure", "WARN")
            log("Deduplication may not work correctly", "WARN")

        # Read all URL values from column A starting at row 3
        for row in ws.iter_rows(min_row=3, min_col=1, max_col=1, values_only=True):
            url = normalize(str(row[0])) if row[0] else ""
            if url and url not in ("None", "nan", ""):
                applied.add(url)

        wb.close()
        log(f"Loaded {len(applied)} existing URLs from log (dedup active)", "INFO")

    except Exception as e:
        log(f"Could not read log: {e}", "ERR")
        log("Deduplication skipped — continuing with empty URL set", "WARN")

    return applied


def read_feed_csv(feed_path):
    """
    Read the feed CSV. Returns list of row dicts.
    Handles encoding issues gracefully.
    """
    rows = []
    try:
        with open(feed_path, "r", encoding="utf-8-sig", errors="replace") as f:
            reader = csv.DictReader(f)
            for row in reader:
                rows.append(dict(row))
        log(f"Read {len(rows)} rows from {Path(feed_path).name}", "INFO")
    except FileNotFoundError:
        log(f"Feed CSV not found: {feed_path}", "ERR")
        sys.exit(1)
    except Exception as e:
        log(f"Could not read feed CSV: {e}", "ERR")
        sys.exit(1)
    return rows


def build_new_rows(feed_rows, applied_urls):
    """
    Filter feed rows to only those not already in the log.
    Returns (new_rows, skipped_count).
    """
    new_rows   = []
    skipped    = 0
    today      = date.today()

    for row in feed_rows:
        url = normalize(row.get("job_url", ""))

        # Skip if URL is blank
        if not url or url in ("None", "nan", ""):
            skipped += 1
            continue

        # Skip if already in log
        if url in applied_urls:
            skipped += 1
            continue

        # Build the values dict for this row
        built = {}
        for col_letter, (csv_field, log_col) in LOG_COLUMN_MAP.items():
            if csv_field is None:
                # date_processed = today
                built[col_letter] = today
            else:
                if col_letter == "N":
                    raw = first_present(row, "authenticity_score", "legitimacy_score")
                elif col_letter == "O":
                    raw = first_present(row, "opportunity_score", "worth_it_score")
                else:
                    raw = row.get(csv_field, "")

                built[col_letter] = clean_value(col_letter, raw)

        new_rows.append(built)

    return new_rows, skipped


def get_next_empty_row(ws):
    """Find the first truly empty row in the log (starting from row 3)."""
    for row_num in range(3, ws.max_row + 2):
        cell_val = ws.cell(row=row_num, column=1).value
        if not cell_val or normalize(str(cell_val)) in ("", "None", "nan"):
            return row_num
    return ws.max_row + 1


def apply_row_formatting(ws, row_num, col_count=16):
    """
    Apply consistent formatting to a newly written data row.
    Matches the styling set up in applied_log.xlsx.
    """
    try:
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

        # Section colour map (columns A=1 to P=16)
        # A–P = blue (scraper data) = COL_SCRAPER
        SCRAPER_BG = "E8F4FD"
        side       = Side(style="thin", color="BDC3C7")
        border     = Border(left=side, right=side, top=side, bottom=side)

        for col_num in range(1, col_count + 1):
            cell = ws.cell(row=row_num, column=col_num)
            cell.font      = Font(name="Arial", size=9)
            cell.fill      = PatternFill("solid", fgColor=SCRAPER_BG)
            cell.alignment = Alignment(vertical="center", wrap_text=False)
            cell.border    = border

        ws.row_dimensions[row_num].height = 16

    except Exception:
        pass   # Formatting is cosmetic — never block the write


def write_to_log(log_path, new_rows, dry_run=False):
    """
    Append new_rows to the Applied Log Excel file.
    Returns number of rows written.
    """
    try:
        import openpyxl
    except ImportError:
        log("openpyxl not installed. Run: pip install openpyxl", "ERR")
        sys.exit(1)

    if not new_rows:
        log("No new rows to write.", "INFO")
        return 0

    if dry_run:
        log(f"DRY RUN — would write {len(new_rows)} rows (no file changes made)", "DRY")
        return len(new_rows)

    # Create log if it doesn't exist
    if not Path(log_path).exists():
        log(f"Log file not found — creating new file at {log_path}", "WARN")
        _create_blank_log(log_path)

    try:
        wb = openpyxl.load_workbook(log_path)
        ws = wb.active

        start_row   = get_next_empty_row(ws)
        written     = 0

        for i, row_data in enumerate(new_rows):
            row_num = start_row + i

            for col_letter, value in row_data.items():
                col_num = ord(col_letter) - 64    # A=1, B=2 ... Z=26
                if len(col_letter) == 2:           # AA=27, AB=28
                    col_num = (ord(col_letter[0]) - 64) * 26 + (ord(col_letter[1]) - 64)
                cell = ws.cell(row=row_num, column=col_num)
                cell.value = value

                # Date formatting
                if col_letter in DATE_COLS | {"I"}:
                    cell.number_format = "YYYY-MM-DD"

            # Apply row styling
            apply_row_formatting(ws, row_num)

            # Write auto-calc formulas for AA and AB (cols 27, 28)
            ws.cell(row=row_num, column=27).value = f"=IF(V{row_num}=\"\",\"\",TODAY()-V{row_num})"
            ws.cell(row=row_num, column=27).number_format = "0"
            ws.cell(row=row_num, column=28).value = f"=IF(V{row_num}=\"\",\"\",V{row_num}+7)"
            ws.cell(row=row_num, column=28).number_format = "YYYY-MM-DD"

            written += 1

        wb.save(log_path)
        log(f"Written {written} new rows to {log_path} (starting at row {start_row})", "PASS")
        return written

    except PermissionError:
        log(f"Cannot write to {log_path} — is it open in Excel? Close it and retry.", "ERR")
        sys.exit(1)
    except Exception as e:
        log(f"Error writing to log: {e}", "ERR")
        sys.exit(1)


def _create_blank_log(log_path):
    """
    Create a minimal applied_log.xlsx if one doesn't exist.
    Headers only — no formatting. User should use the full version from Claude.
    """
    try:
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Applied Log"

        # Section row 1
        sections = [
            (1,  9,  "Identity & Source"),
            (10, 16, "Scraper Filter Outputs"),
            (17, 20, "Claude AI Output"),
            (21, 26, "Your Actions & Tracking"),
            (27, 28, "Auto-Calculated"),
        ]
        for start, end, label in sections:
            ws.cell(1, start).value = label

        # Header row 2
        headers = [
            "listing_url", "company", "role_title", "platform",
            "location", "location_track", "work_mode_tag", "date_posted",
            "date_processed", "stipend_tag", "brand_score", "brand_tier",
            "brand_note", "authenticity_score", "opportunity_score", "track",
            "ai_score", "priority_tag", "resume_used", "cover_letter_sent",
            "status", "date_applied", "response_received", "interview_date",
            "outcome", "notes", "days_since_applied", "follow_up_due",
        ]
        for col, header in enumerate(headers, 1):
            ws.cell(2, col).value = header

        wb.save(log_path)
        log(f"Created blank log at {log_path}", "PASS")
    except Exception as e:
        log(f"Could not create blank log: {e}", "ERR")
        sys.exit(1)


def print_preview_table(new_rows):
    """Print a readable preview table of rows about to be written."""
    if not new_rows:
        print("\n  No new rows to preview.\n")
        return

    print(f"\n{'─'*80}")
    print(f"  PREVIEW — {len(new_rows)} new rows to be written")
    print(f"{'─'*80}")
    print(f"  {'#':<4} {'Company':<22} {'Role':<28} {'Track':<6} {'Brand':<8} {'Stip.':<20}")
    print(f"  {'─'*4} {'─'*22} {'─'*28} {'─'*6} {'─'*8} {'─'*20}")

    for i, row in enumerate(new_rows, 1):
        company  = normalize(str(row.get("B", "")))[:21]
        role     = normalize(str(row.get("C", "")))[:27]
        track    = normalize(str(row.get("P", "")))[:5]
        brand    = normalize(str(row.get("L", "")))[:7]
        stipend  = normalize(str(row.get("J", "")))[:19]
        print(f"  {i:<4} {company:<22} {role:<28} {track:<6} {brand:<8} {stipend:<20}")

    print(f"{'─'*80}\n")


def print_run_summary(feed_path, total_in_feed, new_count, skipped_count, dry_run):
    """Print final run summary."""
    print()
    print("=" * 55)
    print("  UPDATE LOG SUMMARY")
    print("=" * 55)
    print(f"  Feed file          : {Path(feed_path).name}")
    print(f"  Rows in feed       : {total_in_feed}")
    print(f"  Already in log     : {skipped_count}")
    print(f"  New rows {'(preview)' if dry_run else 'written '}  : {new_count}")
    print()
    if not dry_run and new_count > 0:
        print("  NEXT STEPS:")
        print("  1. Open applied_log.xlsx — new rows are in blue section (A–P)")
        print("  2. Open a new Claude chat")
        print("  3. Paste Master Profile v1.2 as first message")
        print("  4. Paste up to 15 rows from the feed CSV for AI scoring")
        print("  5. Claude fills Q–T (score, priority, resume, cover letter)")
        print("  6. After applying: fill U–Z (status, date, outcome)")
    elif dry_run:
        print("  DRY RUN — no changes made. Remove --dry-run to write.")
    else:
        print("  No new listings found. Log is up to date.")
    print("=" * 55)
    print()


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Auto-update applied_log.xlsx from scraper feed CSV"
    )
    parser.add_argument(
        "--feed", type=str, default=None,
        help="Path to feed CSV (default: auto-detects latest feed_*.csv in current folder)"
    )
    parser.add_argument(
        "--log", type=str, default="applied_log.xlsx",
        help="Path to applied_log.xlsx (default: applied_log.xlsx in current folder)"
    )
    parser.add_argument(
        "--dry-run", action="store_true",
        help="Show what would be written without making any changes"
    )
    parser.add_argument(
        "--preview", action="store_true",
        help="Show a preview table of new rows before writing"
    )
    args = parser.parse_args()

    print()
    print("=" * 55)
    print("  APPLIED LOG AUTO-UPDATER")
    print("  Aditya Gupta | Internship Platform v1.2")
    print("=" * 55)
    print()

    # ── Find feed CSV ─────────────────────────────────────────────────────────
    if args.feed:
        feed_path = args.feed
        if not Path(feed_path).exists():
            log(f"Feed CSV not found: {feed_path}", "ERR")
            sys.exit(1)
        log(f"Using specified feed: {feed_path}")
    else:
        feed_path = find_latest_feed(".")
        if not feed_path:
            log("No feed_*.csv found in current folder.", "ERR")
            log("Run scrape_indeed.py first, or specify --feed path/to/file.csv", "ERR")
            sys.exit(1)
        log(f"Auto-detected latest feed: {feed_path.name}")

    log(f"Target log: {args.log}")
    if args.dry_run:
        log("DRY RUN mode — no changes will be made", "DRY")
    print()

    # ── Load existing URLs (deduplication) ────────────────────────────────────
    applied_urls = load_applied_urls(args.log)

    # ── Read feed CSV ─────────────────────────────────────────────────────────
    feed_rows = read_feed_csv(feed_path)
    total_in_feed = len(feed_rows)

    # ── Build new rows ────────────────────────────────────────────────────────
    new_rows, skipped = build_new_rows(feed_rows, applied_urls)

    log(f"New listings (not in log): {len(new_rows)}")
    log(f"Already in log (skipped) : {skipped}")

    # ── Preview ───────────────────────────────────────────────────────────────
    if args.preview or args.dry_run:
        print_preview_table(new_rows)

    # ── Write ─────────────────────────────────────────────────────────────────
    written = write_to_log(args.log, new_rows, dry_run=args.dry_run)

    # ── Summary ───────────────────────────────────────────────────────────────
    print_run_summary(feed_path, total_in_feed, written, skipped, args.dry_run)


if __name__ == "__main__":
    main()

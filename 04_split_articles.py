"""
STEP 4: Split articles into individual .txt files with customizable naming.

Reads:   scrape results\guardian_articles_clean.xlsx
         (falls back to scrape results\guardian_articles.xlsx if clean file not found)
Outputs: scrape results\articles_split\  (one .txt file per article)

─────────────────────────────────────────────
 CONFIGURE NAMING HERE (scroll to the bottom)
─────────────────────────────────────────────
File name is built from parts you choose, joined by a separator.
Each part is optional — include only what you want.

Available parts (add or remove from NAME_PARTS list):
  "prefix"  → your custom label,   e.g.  TGCC
  "date"    → publication date,    e.g.  20230415
  "year"    → year only,           e.g.  2023
  "month"   → year + month,        e.g.  202304
  "seq"     → sequence number,     e.g.  001
  "title"   → slugified title,     e.g.  scientists_warn_of_tipping_points

Examples:
  ["prefix", "date", "seq"]      →  TGCC_20230415_001.txt
  ["prefix", "year", "seq"]      →  TGCC_2023_001.txt
  ["prefix", "seq"]              →  TGCC_001.txt
  ["date", "title"]              →  20230415_scientists_warn.txt
  ["prefix", "date", "title"]    →  TGCC_20230415_scientists_warn.txt
"""

import openpyxl
import os
import re
from collections import defaultdict

# ── Paths ──────────────────────────────────────────────────────────────────────

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
WORK_DIR   = os.path.join(SCRIPT_DIR, "scrape results")


# ── Helpers ────────────────────────────────────────────────────────────────────

def parse_date(date_str):
    """Return (YYYYMMDD, YYYY, YYYYMM), or ('NODATE', 'NODATE', 'NODATE')."""
    if not date_str:
        return "NODATE", "NODATE", "NODATE"
    date_str = str(date_str).strip()
    match = re.search(r"(\d{4})-(\d{2})-(\d{2})", date_str)
    if match:
        y, m, d = match.group(1), match.group(2), match.group(3)
        return y + m + d, y, y + m
    match = re.search(r"(\d{4})(\d{2})(\d{2})", date_str)
    if match:
        y, m, d = match.group(1), match.group(2), match.group(3)
        return y + m + d, y, y + m
    return "NODATE", "NODATE", "NODATE"


def slugify_title(title, max_length=50):
    """Convert a title to a safe filename slug."""
    if not title:
        return "untitled"
    slug = str(title).lower()
    slug = re.sub(r"[^\w\s-]", "", slug)
    slug = re.sub(r"[\s_-]+", "_", slug)
    return slug.strip("_")[:max_length]


# ── Split ──────────────────────────────────────────────────────────────────────

def split_to_txt(
    output_subdir    = "articles_split",
    name_parts       = None,
    prefix           = "TGCC",
    separator        = "_",
    seq_digits       = 3,
    title_max_length = 50,
):
    """
    Parameters:
        output_subdir    : Subfolder inside 'scrape results' for the .txt files.
        name_parts       : List of parts to build the filename from (order matters).
                           Options: "prefix", "date", "year", "month", "seq", "title"
        prefix           : Label used when "prefix" is in name_parts.
        separator        : Character between parts. Default "_".
        seq_digits       : Zero-padding for sequence number. Default 3 → 001.
        title_max_length : Max characters taken from slugified title.
    """

    if name_parts is None:
        name_parts = ["prefix", "date", "seq"]

    # Auto-detect input file
    input_file = None
    for candidate in ["guardian_articles_clean.xlsx", "guardian_articles.xlsx"]:
        candidate_path = os.path.join(WORK_DIR, candidate)
        if os.path.exists(candidate_path):
            input_file = candidate_path
            break

    if input_file is None:
        raise FileNotFoundError(
            f"No input file found in:\n  {WORK_DIR}\n"
            "Please run 02_scrape_articles.py and/or 03_clean_data.py first."
        )

    output_path = os.path.join(WORK_DIR, output_subdir)
    os.makedirs(output_path, exist_ok=True)

    print(f"Input  : {input_file}")
    print(f"Output : {output_path}")
    print(f"Naming : {separator.join(name_parts)}.txt\n")

    wb   = openpyxl.load_workbook(input_file)
    ws   = wb.active
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    print(f"Total articles to split: {len(rows)}")

    seq_counter = defaultdict(int)
    saved   = 0
    skipped = 0

    for row in rows:
        date, author, title, body, url = (list(row) + [None] * 5)[:5]

        if not body or str(body).strip() == "":
            skipped += 1
            continue

        date_full, date_year, date_month = parse_date(date)
        title_slug = slugify_title(title, max_length=title_max_length)

        # Sequence key scoped to date granularity
        if "date" in name_parts:
            seq_key = date_full
        elif "month" in name_parts:
            seq_key = date_month
        elif "year" in name_parts:
            seq_key = date_year
        else:
            seq_key = "global"

        seq_counter[seq_key] += 1
        seq = seq_counter[seq_key]

        parts_map = {
            "prefix": prefix,
            "date":   date_full,
            "year":   date_year,
            "month":  date_month,
            "seq":    str(seq).zfill(seq_digits),
            "title":  title_slug,
        }

        filename = separator.join(parts_map[p] for p in name_parts if p in parts_map) + ".txt"
        filepath = os.path.join(output_path, filename)

        lines = []
        if title:  lines.append(f"TITLE: {str(title).strip()}")
        if date:   lines.append(f"DATE: {str(date).strip()}")
        if author: lines.append(f"AUTHOR: {str(author).strip()}")
        if url:    lines.append(f"URL: {str(url).strip()}")
        lines.append("")
        lines.append(str(body).strip())

        with open(filepath, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))

        saved += 1

    print(f"\nDone!")
    print(f"  Saved  : {saved} files")
    print(f"  Skipped: {skipped} (empty body)")
    print(f"  Folder : {output_path}")

    # Show example filename
    example_map = {
        "prefix": prefix,
        "date":   "20230415",
        "year":   "2023",
        "month":  "202304",
        "seq":    "1".zfill(seq_digits),
        "title":  "scientists_warn_of_tipping_points",
    }
    example = separator.join(example_map[p] for p in name_parts if p in example_map)
    print(f"\n  Example filename: {example}.txt")


# ─────────────────────────────────────────────
#  CONFIGURE YOUR NAMING HERE
# ─────────────────────────────────────────────
if __name__ == "__main__":
    split_to_txt(
        output_subdir    = "articles_split",  # Subfolder inside 'scrape results'

        # Parts to include in the filename — order matters!
        # Options: "prefix", "date", "year", "month", "seq", "title"
        name_parts       = ["prefix", "date", "seq"],

        prefix           = "TGCC",            # Used when "prefix" is in name_parts
        separator        = "_",               # Character between parts
        seq_digits       = 3,                 # e.g. 3 → 001,  4 → 0001
        title_max_length = 50,                # Max chars from title (if "title" used)
    )

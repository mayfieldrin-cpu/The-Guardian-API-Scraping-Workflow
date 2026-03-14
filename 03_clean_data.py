"""
STEP 3: Clean the scraped articles Excel file.
- Trims whitespace from all fields
- Collapses consecutive whitespace in body text
- Removes duplicate URLs
- Removes duplicate body text (same article under different URLs)
- Removes rows with empty or errored body text

Reads:   scrape results\guardian_articles.xlsx
Outputs: scrape results\guardian_articles_clean.xlsx
"""

import openpyxl
from openpyxl.styles import Font, Alignment
import re
import os

# ── Paths ──────────────────────────────────────────────────────────────────────

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
WORK_DIR   = os.path.join(SCRIPT_DIR, "scrape results")


# ── Helpers ────────────────────────────────────────────────────────────────────

def clean_text(text):
    """Strip leading/trailing whitespace and collapse internal whitespace."""
    if not text:
        return ""
    text = str(text).strip()
    text = re.sub(r"\s{2,}", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text


def body_fingerprint(text):
    """
    Fingerprint for duplicate body detection.
    Strips all whitespace/punctuation, lowercases, takes first 300 chars.
    Robust against minor formatting differences between copies.
    """
    return re.sub(r"[\s\W]+", "", text).lower()[:300]


# ── Clean ──────────────────────────────────────────────────────────────────────

def clean_articles(
    input_filename  = "guardian_articles.xlsx",
    output_filename = "guardian_articles_clean.xlsx",
):
    input_path  = os.path.join(WORK_DIR, input_filename)
    output_path = os.path.join(WORK_DIR, output_filename)

    if not os.path.exists(input_path):
        raise FileNotFoundError(
            f"Input file not found at:\n  {input_path}\n"
            "Please run 02_scrape_articles.py first."
        )

    print(f"Input  : {input_path}")
    print(f"Output : {output_path}\n")

    wb_in = openpyxl.load_workbook(input_path)
    ws_in = wb_in.active

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "Cleaned Articles"

    headers = [cell.value for cell in ws_in[1]]
    ws_out.append(headers)
    for cell in ws_out[1]:
        cell.font = Font(bold=True)

    seen_urls   = set()
    seen_bodies = set()
    total            = 0
    skipped_url_dup  = 0
    skipped_body_dup = 0
    skipped_empty    = 0
    cleaned          = 0

    for row in ws_in.iter_rows(min_row=2, values_only=True):
        total += 1
        date, author, title, body, url = (list(row) + [None] * 5)[:5]

        # Skip duplicate URLs
        url_key = str(url or "").strip()
        if url_key and url_key in seen_urls:
            skipped_url_dup += 1
            continue
        seen_urls.add(url_key)

        # Skip empty or errored body
        body_clean = clean_text(body)
        if not body_clean or body_clean.startswith("[SCRAPE ERROR"):
            skipped_empty += 1
            continue

        # Skip duplicate body text
        fp = body_fingerprint(body_clean)
        if fp and fp in seen_bodies:
            skipped_body_dup += 1
            print(f"  BODY DUPLICATE removed: {str(title or url or '')[:80]}")
            continue
        seen_bodies.add(fp)

        ws_out.append([
            clean_text(date),
            clean_text(author),
            clean_text(title),
            body_clean,
            url_key,
        ])
        cleaned += 1

    # Formatting
    widths = {"A": 12, "B": 25, "C": 50, "D": 80, "E": 60}
    for col, w in widths.items():
        ws_out.column_dimensions[col].width = w
    for row in ws_out.iter_rows(min_row=2, min_col=4, max_col=4):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    wb_out.save(output_path)

    print(f"\nCleaning complete:")
    print(f"  Total rows processed      : {total}")
    print(f"  Duplicate URLs removed    : {skipped_url_dup}")
    print(f"  Duplicate bodies removed  : {skipped_body_dup}")
    print(f"  Empty/errored removed     : {skipped_empty}")
    print(f"  Clean articles saved      : {cleaned}")
    print(f"  Output                    : {output_path}")


# ── Run ────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    clean_articles(
        input_filename  = "guardian_articles.xlsx",
        output_filename = "guardian_articles_clean.xlsx",
    )
    print("\nDone! Next step: run 04_split_articles.py")

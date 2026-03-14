"""
STEP 1: Search the Guardian API and collect article URLs and metadata.

Reads:   guardian_api_key.txt     (in the same folder as this script)
Outputs: search results\guardian_urls.txt
         search results\guardian_results.xlsx
"""

import requests
import time
import os
import openpyxl
from openpyxl.styles import Font

# ── Paths ──────────────────────────────────────────────────────────────────────

SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR  = os.path.join(SCRIPT_DIR, "search results")


# ── API Key ────────────────────────────────────────────────────────────────────

def load_api_key(filename="guardian_api_key.txt"):
    """Load API key from a plain text file in the same folder as this script."""
    filepath = os.path.join(SCRIPT_DIR, filename)
    if not os.path.exists(filepath):
        raise FileNotFoundError(
            f"API key file not found at:\n  {filepath}\n"
            "Please create it and paste your Guardian API key as the only line."
        )
    with open(filepath, "r") as f:
        key = f.read().strip()
    if not key or key == "YOUR_GUARDIAN_API_KEY_HERE":
        raise ValueError("Please replace the placeholder in 'guardian_api_key.txt' with your actual API key.")
    return key


# ── Search ─────────────────────────────────────────────────────────────────────

def search_guardian(
    query,
    api_key,
    from_date=None,
    to_date=None,
    tags=None,
    section=None,
    order_by="oldest",
    page_size=200,
    max_pages=None,
):
    """
    Search the Guardian API and return all results across pages.

    Parameters:
        query      : Search term. Supports AND / OR / NOT and "phrase search".
        api_key    : Your Guardian API key.
        from_date  : Start date, e.g. "2021-01-01"  (or None)
        to_date    : End date,   e.g. "2021-12-31"  (or None)
        tags       : Tag filter, e.g. "politics/politics"  (or None)
        section    : Section filter, e.g. "environment"    (or None)
        order_by   : "oldest" | "newest" | "relevance"
        page_size  : Results per page (max 200)
        max_pages  : Cap number of pages fetched. None = fetch all.
    """
    base_url    = "https://content.guardianapis.com/search"
    all_results = []
    page        = 1

    while True:
        params = {
            "q":           query,
            "api-key":     api_key,
            "order-by":    order_by,
            "page-size":   min(page_size, 200),
            "page":        page,
            "show-fields": "trailText,byline,wordcount,shortUrl",
        }
        if from_date: params["from-date"] = from_date
        if to_date:   params["to-date"]   = to_date
        if tags:      params["tag"]        = tags
        if section:   params["section"]    = section

        print(f"  Fetching page {page}...", end=" ", flush=True)
        response = requests.get(base_url, params=params)

        if response.status_code != 200:
            print(f"\nERROR: API returned status {response.status_code}")
            print(response.text)
            break

        data         = response.json().get("response", {})
        total_pages  = data.get("pages", 1)
        current      = data.get("results", [])
        all_results.extend(current)

        print(f"got {len(current)} results (page {page}/{total_pages})")

        if page >= total_pages:
            break
        if max_pages and page >= max_pages:
            print(f"  Reached max_pages limit ({max_pages}). Stopping.")
            break

        page += 1
        time.sleep(0.5)

    return all_results


# ── Save ───────────────────────────────────────────────────────────────────────

def save_urls(results, filename="guardian_urls.txt"):
    """Save article URLs to a text file, one per line."""
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    filepath = os.path.join(OUTPUT_DIR, filename)
    urls = [r.get("webUrl", "") for r in results if r.get("webUrl")]
    with open(filepath, "w", encoding="utf-8") as f:
        for url in urls:
            f.write(url + "\n")
    print(f"  Saved {len(urls)} URLs → {filepath}")
    return urls


def save_metadata_xlsx(results, filename="guardian_results.xlsx"):
    """Save full metadata to Excel."""
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    filepath = os.path.join(OUTPUT_DIR, filename)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Guardian Results"

    headers = ["Title", "Date", "Author", "Section", "Word Count", "Web URL", "API URL", "Trail Text"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for r in results:
        fields = r.get("fields", {})
        ws.append([
            r.get("webTitle", ""),
            r.get("webPublicationDate", "")[:10] if r.get("webPublicationDate") else "",
            fields.get("byline", ""),
            r.get("sectionName", ""),
            fields.get("wordcount", ""),
            r.get("webUrl", ""),
            r.get("apiUrl", ""),
            fields.get("trailText", ""),
        ])

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=0)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 60)

    wb.save(filepath)
    print(f"  Saved metadata for {len(results)} articles → {filepath}")


# ─────────────────────────────────────────────
#  CONFIGURE YOUR SEARCH HERE
# ─────────────────────────────────────────────
if __name__ == "__main__":
    API_KEY = load_api_key("guardian_api_key.txt")

    SEARCH_QUERY = '"climate change"'   # Use inner double quotes for exact phrase
    FROM_DATE    = "2015-01-01"         # YYYY-MM-DD  (or None)
    TO_DATE      = "2025-12-31"         # YYYY-MM-DD  (or None)
    TAGS         = None            # e.g. "environment/climatechange"  (or None)
    SECTION      = "commentisfree"      # e.g. "environment"  (or None)
    ORDER_BY     = "oldest"             # "oldest" | "newest" | "relevance"
    MAX_PAGES    = None                 # None = fetch ALL pages

    print(f"\nSearching Guardian API for: {SEARCH_QUERY}")
    print(f"Date range : {FROM_DATE} → {TO_DATE}")
    print(f"Output dir : {OUTPUT_DIR}\n")

    results = search_guardian(
        query     = SEARCH_QUERY,
        api_key   = API_KEY,
        from_date = FROM_DATE,
        to_date   = TO_DATE,
        tags      = TAGS,
        section   = SECTION,
        order_by  = ORDER_BY,
        max_pages = MAX_PAGES,
    )

    print(f"\nTotal articles found: {len(results)}")

    if results:
        save_urls(results)
        save_metadata_xlsx(results)
        print("\nDone! Next step: run 02_scrape_articles.py")
    else:
        print("No results found. Try broadening your search parameters.")

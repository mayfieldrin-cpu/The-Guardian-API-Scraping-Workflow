"""
STEP 2: Scrape full article body text from Guardian URLs.
Uses metadata from Step 1 (dates, authors, titles come from the API — always correct).

Reads:   search results\guardian_urls.txt
         search results\guardian_results.xlsx
Outputs: scrape results\guardian_articles.xlsx
         scrape results\guardian_articles.txt
"""

import requests
import time
import os
import re
import openpyxl
from openpyxl.styles import Font, Alignment
from bs4 import BeautifulSoup

# ── Paths ──────────────────────────────────────────────────────────────────────

SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
INPUT_DIR   = os.path.join(SCRIPT_DIR, "search results")
OUTPUT_DIR  = os.path.join(SCRIPT_DIR, "scrape results")


# ── Load Step 1 metadata ───────────────────────────────────────────────────────

def load_api_metadata(filename="guardian_results.xlsx"):
    """
    Load { webUrl -> {date, author, title} } from the Step 1 Excel file.
    Data came directly from the Guardian API, so dates/authors are always correct.
    """
    filepath = os.path.join(INPUT_DIR, filename)

    if not os.path.exists(filepath):
        print(f"  WARNING: '{filepath}' not found. Metadata will fall back to HTML (less reliable).")
        return {}

    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    metadata = {}

    for row in ws.iter_rows(min_row=2, values_only=True):
        # Columns: Title, Date, Author, Section, WordCount, WebURL, ApiURL, TrailText
        title, date, author, section, wordcount, web_url, api_url, trail = (list(row) + [None] * 8)[:8]
        if web_url:
            date_str = str(date).strip() if date else ""
            if "T" in date_str:
                date_str = date_str[:10]
            metadata[str(web_url).strip()] = {
                "title":  str(title  or "").strip(),
                "date":   date_str,
                "author": str(author or "").strip(),
            }

    print(f"  Loaded metadata for {len(metadata)} articles from '{filepath}'")
    return metadata


# ── Scraper ────────────────────────────────────────────────────────────────────

def scrape_body(url, session):
    """Scrape only the article body text from a Guardian page."""
    try:
        headers = {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            )
        }
        resp = session.get(url, headers=headers, timeout=15)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")

        # Guardian body selectors — try in order
        body_container = (
            soup.find("div", {"data-component": "article-body"})
            or soup.find("div", class_=re.compile(r"article-body|content__article-body", re.I))
            or soup.find("div", attrs={"itemprop": "articleBody"})
        )

        if body_container:
            paragraphs = body_container.find_all("p")
            body = "\n".join(p.get_text(strip=True) for p in paragraphs if p.get_text(strip=True))
        else:
            all_p = soup.find_all("p")
            body  = "\n".join(p.get_text(strip=True) for p in all_p if len(p.get_text(strip=True)) > 60)

        # HTML fallback metadata (only used if API metadata is missing)
        title, date, author = "", "", ""

        title_tag = soup.find("h1")
        if title_tag:
            title = title_tag.get_text(strip=True)

        date_tag = soup.find("time")
        if date_tag:
            date = date_tag.get("datetime", date_tag.get_text(strip=True))
            if "T" in date:
                date = date[:10]

        author_tag = (
            soup.find("a", {"rel": "author"})
            or soup.find("span", class_=re.compile(r"byline|author", re.I))
        )
        if author_tag:
            author = author_tag.get_text(strip=True)

        return {"body": body, "html_title": title, "html_date": date, "html_author": author}

    except Exception as e:
        return {"body": f"[SCRAPE ERROR: {e}]", "html_title": "", "html_date": "", "html_author": ""}


# ── Main scrape loop ───────────────────────────────────────────────────────────

def scrape_all(filename="guardian_urls.txt", metadata=None, delay=1.0):
    filepath = os.path.join(INPUT_DIR, filename)

    if not os.path.exists(filepath):
        raise FileNotFoundError(
            f"URL file not found at:\n  {filepath}\n"
            "Please run 01_search_guardian.py first."
        )

    with open(filepath, "r", encoding="utf-8") as f:
        urls = [line.strip() for line in f if line.strip()]

    print(f"Found {len(urls)} URLs to scrape.\n")
    articles     = []
    session      = requests.Session()
    missing_meta = 0

    for i, url in enumerate(urls, 1):
        print(f"[{i}/{len(urls)}] {url[:80]}...")
        scraped  = scrape_body(url, session)
        api_meta = (metadata or {}).get(url, {})

        if api_meta:
            title  = api_meta.get("title")  or scraped["html_title"]
            date   = api_meta.get("date")   or scraped["html_date"]
            author = api_meta.get("author") or scraped["html_author"]
        else:
            title  = scraped["html_title"]
            date   = scraped["html_date"]
            author = scraped["html_author"]
            missing_meta += 1
            print(f"  WARNING: No API metadata for this URL, using HTML fallback")

        articles.append({
            "url":    url,
            "title":  title,
            "date":   date,
            "author": author,
            "body":   scraped["body"],
        })

        time.sleep(delay)

    if missing_meta:
        print(f"\n  WARNING: {missing_meta} articles used HTML fallback.")
        print(f"    Make sure guardian_urls.txt and guardian_results.xlsx are from the same Step 1 run.")

    return articles


# ── Save ───────────────────────────────────────────────────────────────────────

def save_articles_xlsx(articles, filename="guardian_articles.xlsx"):
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    filepath = os.path.join(OUTPUT_DIR, filename)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Articles"

    headers = ["Date", "Author", "Title", "Body Text", "URL"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for a in articles:
        ws.append([a["date"], a["author"], a["title"], a["body"], a["url"]])

    widths = {"A": 12, "B": 25, "C": 50, "D": 80, "E": 60}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    wb.save(filepath)
    print(f"  Saved {len(articles)} articles → {filepath}")


def save_articles_txt(articles, filename="guardian_articles.txt", delimiter="@@@@@@@@@@"):
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    filepath = os.path.join(OUTPUT_DIR, filename)

    with open(filepath, "w", encoding="utf-8") as f:
        for a in articles:
            header = " | ".join(filter(None, [a["date"], a["author"], a["title"]]))
            f.write(header + "\n")
            f.write(a["body"] + "\n")
            f.write(f"\n{delimiter}\n\n")

    print(f"  Saved plain text aggregate → {filepath}")


# ── Run ────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    DELAY = 1.0   # Seconds between requests. Increase if you hit rate limits.

    print(f"Input  dir : {INPUT_DIR}")
    print(f"Output dir : {OUTPUT_DIR}\n")

    print("Loading API metadata (dates, authors, titles)...")
    metadata = load_api_metadata("guardian_results.xlsx")

    articles = scrape_all(filename="guardian_urls.txt", metadata=metadata, delay=DELAY)

    if articles:
        save_articles_xlsx(articles)
        save_articles_txt(articles)
        print("\nDone! Next step: run 03_clean_data.py")
    else:
        print("No articles scraped.")

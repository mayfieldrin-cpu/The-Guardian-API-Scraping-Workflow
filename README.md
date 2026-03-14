# Guardian Article Collector
A Python toolkit to search, scrape, clean, and split articles from The Guardian newspaper using their open API.

---

## Folder Structure
After running all steps, your project folder will look like this:

```
Your Project Folder\
    01_search_guardian.py
    02_scrape_articles.py
    03_clean_data.py
    04_split_articles.py
    guardian_api_key.txt
    README.md
    requirements.txt
    │
    ├── search results\
    │       guardian_urls.txt
    │       guardian_results.xlsx
    │
    └── scrape results\
            guardian_articles.xlsx
            guardian_articles_clean.xlsx
            │
            └── articles_split\
                    TGCC_20150103_001.txt
                    TGCC_20150103_002.txt
                    ...
```

---

## Setup

### 1. Install Python dependencies
Open a terminal in this folder and run:
```
pip install -r requirements.txt
```

### 2. Add your API key
Open `guardian_api_key.txt` and replace the placeholder with your actual Guardian API key.
Get a free key at: https://open-platform.theguardian.com/access/

---

## Workflow

Run the scripts in order. Each one feeds into the next.

---

### Step 1 — Search the API
```
python 01_search_guardian.py
```
Searches the Guardian API and collects article URLs and metadata.

**Configure your search** by editing the bottom section of the script:

| Variable | Example | Notes |
|---|---|---|
| `SEARCH_QUERY` | `'"climate change"'` | Wrap phrases in inner double quotes for exact match |
| `FROM_DATE` | `"2015-01-01"` | YYYY-MM-DD format, or `None` |
| `TO_DATE` | `"2015-12-31"` | YYYY-MM-DD format, or `None` |
| `TAGS` | `"environment/climatechange"` | Optional tag filter, or `None` |
| `SECTION` | `"environment"` | Optional section filter, or `None` |
| `ORDER_BY` | `"oldest"` | `"oldest"`, `"newest"`, or `"relevance"` |
| `MAX_PAGES` | `None` | `None` fetches all pages |

**Output → `search results\`**
- `guardian_urls.txt` — one article URL per line
- `guardian_results.xlsx` — full metadata (title, date, author, section, URL)

---

### Step 2 — Scrape article text
```
python 02_scrape_articles.py
```
Visits each URL and scrapes the full article body text.
Dates, authors, and titles are taken from the Step 1 API results — not from the HTML — so metadata is always accurate.

You can adjust `DELAY` (seconds between requests) if you hit rate limits.

**Output → `scrape results\`**
- `guardian_articles.xlsx` — date, author, title, body text, URL
- `guardian_articles.txt` — all articles in one file, separated by `@@@@@@@@@@`

---

### Step 3 — Clean the data
```
python 03_clean_data.py
```
Cleans and deduplicates the scraped data:
- Trims whitespace from all fields
- Collapses consecutive whitespace in body text
- Removes duplicate URLs
- Removes duplicate body text (catches same article under different URLs)
- Removes articles with empty or errored body text

**Output → `scrape results\`**
- `guardian_articles_clean.xlsx` — final cleaned spreadsheet

---

### Step 4 — Split into individual files
```
python 04_split_articles.py
```
Splits the cleaned Excel file into one `.txt` file per article, with customizable file naming.

**Configure naming** at the bottom of the script:

| Setting | Example | Notes |
|---|---|---|
| `name_parts` | `["prefix", "date", "seq"]` | Parts to include, in order |
| `prefix` | `"TGCC"` | Your custom label |
| `separator` | `"_"` | Character between parts |
| `seq_digits` | `3` | Padding width: `3` → `001`, `4` → `0001` |
| `title_max_length` | `50` | Max characters taken from title slug |

Available parts for `name_parts`:

| Part | Output example |
|---|---|
| `"prefix"` | `TGCC` |
| `"date"` | `20230415` |
| `"year"` | `2023` |
| `"month"` | `202304` |
| `"seq"` | `001` |
| `"title"` | `scientists_warn_of_tipping_points` |

**Output → `scrape results\articles_split\`**
- One `.txt` file per article, e.g. `TGCC_20150103_001.txt`

Each file contains:
```
TITLE: Climate scientists warn of tipping points
DATE: 2015-01-03
AUTHOR: Damian Carrington
URL: https://theguardian.com/...

[full article body text]
```

---

## Search Query Syntax

| Syntax | Example | Result |
|---|---|---|
| Single word | `climate` | Contains "climate" |
| Exact phrase | `'"climate change"'` | Exact phrase match |
| AND | `'climate AND policy'` | Both words present |
| OR | `'climate OR weather'` | Either word present |
| NOT | `'climate AND NOT denial'` | Exclude a word |
| Grouped | `'climate AND (policy OR legislation)'` | Grouped logic |

---

## Section IDs

The `SECTION` filter uses internal IDs that don't always match what you see on the website. Using the wrong name returns zero results.

| What you'd expect | Correct section ID |
|---|---|
| Opinion / Comment | `commentisfree` |
| Environment | `environment` |
| Science | `science` |
| World News | `world` |
| UK News | `uk-news` |
| US News | `us-news` |
| Politics | `politics` |
| Business | `business` |
| Technology | `technology` |
| Culture | `culture` |
| Sport | `sport` |

To see the full list of all valid section IDs, paste this into your browser (replace with your actual key):
```
https://content.guardianapis.com/sections?api-key=YOUR_KEY_HERE
```

### Filtering by article type with tags

If you want opinion articles across all sections (not just the Opinion section), use the `TAGS` filter instead of `SECTION`:

```python
SECTION = None
TAGS    = "tone/comment"
```

Other useful tone tags:

| Tag | Article type |
|---|---|
| `tone/comment` | Opinion / comment pieces |
| `tone/news` | News articles |
| `tone/features` | Feature articles |
| `tone/analysis` | Analysis pieces |
| `tone/obituaries` | Obituaries |
| `tone/interview` | Interviews |

You can also combine a section and a tone tag at the same time:
```python
SECTION = "environment"
TAGS    = "tone/comment"
```
This returns only opinion pieces published under the Environment section.

---

## Tips for Large Collections

- The free API key allows around **500 requests/day**. Each page of results = 1 request.
- For multi-year searches (e.g. 10 years of climate change), **run one year at a time**.
- After each year's run, rename the output files before starting the next year to avoid overwriting:
  - `guardian_urls.txt` → `guardian_urls_2015.txt`
  - `guardian_results.xlsx` → `guardian_results_2015.xlsx`
  - `guardian_articles_clean.xlsx` → `guardian_articles_clean_2015.xlsx`
- With 3000+ articles per year, scraping takes roughly 1 hour per year at the default 1-second delay.

# Lead Generation Automation — NGO Dataset

## Approach & Tools

This script automates the collection, cleaning, and storage of lead data for 30 non-governmental organisations (NGOs). Data is gathered from a curated seed list of well-known NGOs and supplemented via live scraping of Wikipedia's public NGO directory using `requests` and `BeautifulSoup`. All records are cleaned (whitespace stripping, deduplication by normalised name, missing-value fills) and exported to a formatted Excel workbook (`ngo_leads_output.xlsx`) using `openpyxl`, with a "Leads" sheet (auto-filter, frozen header, alternating row colours, hyperlinks) and a "Summary" stats sheet.

**Bonus features implemented:**
- **Email format generation** — where an email is absent, the script derives a guessed `info@domain.tld` from the organisation's website URL and validates it with a regex before storing.
- **Scheduled run** — `scheduler.py` shows how to run the pipeline automatically every 24 hours using the `schedule` library (one-liner addition).

## Files

| File | Purpose |
|---|---|
| `lead_collector.py` | Main automation script (run this) |
| `scheduler.py` | Bonus: scheduled daily run wrapper |
| `ngo_leads_output.xlsx` | Output Excel file with 30 leads |
| `README.md` | This file |

## How to Run

```bash
pip install requests beautifulsoup4 pandas openpyxl schedule
python lead_collector.py          # one-shot collection
python scheduler.py               # runs every 24 h automatically
```

## Stack

- **Python 3.10+**
- `requests` + `BeautifulSoup4` — HTTP & HTML scraping
- `pandas` — data cleaning and deduplication
- `openpyxl` — Excel formatting and export
- `schedule` — cron-style automation trigger (bonus)

# Google Maps Lead Scraper

Pipeline: search term + `cities.csv` → Google Maps search per city → scroll &
extract listings → visit each business website → pull emails/phones → save
to one Excel file.

Two ways to run it:
1. **GUI** (`lead_scraper_gui.py`) — type your search term, browse for the
   cities CSV, browse for where to save the output, click Start. Recommended
   for everyday use.
2. **Command line** (`scrape_leads.py`) — for scripting/automation.

## Setup

```bash
pip install -r requirements.txt
playwright install chromium
```

## Using the GUI

```bash
python lead_scraper_gui.py
```

`lead_scraper_gui.py` must be in the same folder as `scrape_leads.py` — it
imports the scraping logic from it.

In the window:
- **Search Term** — e.g. `Industrial Heater Manufacturers`
- **Cities CSV File** — click Browse, pick your CSV (needs a `city` column)
- **Save Leads To** — click Browse, pick where to save the `.xlsx` output
- **Max results per city** — cap on how many businesses to pull per city
- **Limit to first N cities** — leave blank to process every city in the CSV, or set e.g. `2` for a quick test
- **Show browser window while scraping** — leave checked the first few times so you can see what's happening (and catch any Google consent screen); uncheck once you trust it, to run faster in the background
- **Resume from checkpoint if available** — if a previous run was cancelled or crashed partway through, checking this (default on) picks up from the last completed city instead of starting over. A `<output>.checkpoint.json` file next to your output tracks this; it's deleted automatically once a run finishes all cities.
- **Parallel cities** — scrape more than one city at once, each in its own browser instance. Faster, but higher parallelism increases the chance Google temporarily blocks/CAPTCHAs you. Start at 1-2.
- **Phone region** — 2-letter country code (e.g. `IN`, `US`, `GB`) used to normalize phone numbers into a consistent, validated format via the `phonenumbers` library.
- **Cancel button** — stops the run after any currently-in-progress cities finish (their partial results are discarded, not saved half-done, so they'll be retried cleanly next time). Everything completed so far is still saved to your Excel file.

Click **Start Scraping** and watch progress (city count + %) in the log box at the bottom. You'll get a popup when it's done, cancelled, or if something failed.

## What's new: reliability & data quality features

- **Duplicate detection** — after scraping, businesses that share a phone number, share a website domain, or have a very similar name within the same city are automatically merged into one row (missing fields get filled in from whichever duplicate had them).
- **Retries** — both Google Maps page navigation and business website fetches retry automatically on timeout/network errors before giving up on that listing.
- **Normalized phone numbers** — numbers from both Google Maps and scraped websites are parsed and formatted consistently (e.g. `+91 98765 43210`) using the region you set; numbers that don't validate are left as-is rather than dropped.


## Command-line test run (1-2 cities)

```bash
python scrape_leads.py --cities cities_sample.csv --query "Industrial Heater Manufacturers" --limit-cities 2 --max-results 10 --output test_leads.xlsx
```

Add `--show-browser` the first time you run it so you can watch it work and
confirm Google isn't showing you a CAPTCHA/consent screen instead of results.

## Command-line full run

```bash
python scrape_leads.py --cities cities.csv --query "Industrial Heater Manufacturers" --output leads.xlsx
```

`cities.csv` just needs a `city` column:

```csv
city
Pune
Ahmedabad
Chennai
```

## Output columns

City, Search Query, Business Name, Category, Address, Phone (Google Maps),
Rating, Review Count, Website, Latitude, Longitude, Google Map Link,
Open/Closed Status, City (as on Google Maps), State (as on Google Maps),
Emails Found, Phones Found (site).

- **Review Count** — number of Google reviews behind the star rating.
- **Latitude / Longitude** — parsed from the listing's resolved Maps URL.
- **Google Map Link** — a direct link back to that business's Maps listing.
- **Open/Closed Status** — whatever status Google showed at scrape time
  (e.g. `Open ⋅ Closes 9 pm`) — a snapshot, not a live status.
- **City (as on Google Maps) / State (as on Google Maps)** — parsed from
  the listing's Plus Code text (e.g. "Pune, Maharashtra" or "Kanjhawala
  Industrial Area, Kanjhawala Village, Delhi"). The last comma-separated
  part is always the state; the part right before it is the city (any
  neighborhood/area names further back are ignored). If there's only one
  part (e.g. just "Delhi"), City and State are both set to it. Handy for
  flagging listings Google has geocoded to a different area than the city
  you searched for.

## Things you'll likely need to tune

1. **Google consent/CAPTCHA screen** — on a fresh browser profile Google
   sometimes shows a cookie-consent page before Maps loads. If your test run
   comes back empty, run with `--show-browser` once and click through it
   manually, or add a `context.add_cookies(...)` step once you've captured
   the accepted-consent cookie.
2. **Selectors going stale** — Google changes Maps' DOM structure now and
   then. If extraction breaks, inspect the page (right-click → Inspect) on a
   listing card and update the CSS selectors in `search_google_maps` and
   `extract_details`.
3. **Rate limiting** — the script already sleeps between requests. If you're
   scraping many cities, consider adding longer/randomized delays, and don't
   run multiple instances in parallel against Google Maps from the same IP.
4. **Email coverage will be partial** — a lot of manufacturer sites don't
   publish an email address directly (they use contact forms instead). The
   script also checks common contact/about pages, but expect gaps.
5. **Terms of Service** — scraping Google Maps this way isn't sanctioned by
   Google. For anything beyond light personal/testing use, the official
   [Places API](https://developers.google.com/maps/documentation/places/web-service/overview)
   is the legitimate and more reliable path (it returns names, addresses,
   phone numbers, and websites directly as structured JSON — no scrolling or
   selector-guessing required, just an API key and a per-request cost).

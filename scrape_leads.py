#!/usr/bin/env python3
"""
scrape_leads.py
================
Pipeline:
  cities.csv -> Google Maps search per city -> scroll & extract businesses
  -> visit each business website -> extract emails & phone numbers
  -> dedupe -> save everything into one Excel workbook.

Features:
  - Resume/checkpoint support: progress is saved after each completed city
    to <output>.checkpoint.json. If the run is interrupted or cancelled,
    re-running with the same cities file + search term + output path picks
    up where it left off instead of starting over.
  - Retries on navigation failures (Maps pages and business websites).
  - Duplicate detection: businesses that show up more than once (same
    phone, same website domain, or a very similar name in the same city)
    are merged into a single row.
  - Phone numbers are normalized/validated with the `phonenumbers` library.
  - Cities can be processed in parallel (each in its own browser instance)
    to speed things up -- use this carefully, see --parallel-cities below.
  - Supports graceful cancellation via a threading.Event (used by the GUI).

Usage:
  python scrape_leads.py --cities cities.csv --query "Industrial Heater Manufacturers" \
      --output leads.xlsx --limit-cities 2 --max-results 20 --parallel-cities 2

Install dependencies first:
  pip install -r requirements.txt
  playwright install chromium

Notes / caveats (read before running at scale):
- Scraping Google Maps programmatically is against Google's Terms of Service.
  This script is provided for educational / small-scale personal use. For
  production or high-volume use, use the official Google Places API instead
  (https://developers.google.com/maps/documentation/places/web-service/overview),
  which is legal, more reliable, and returns structured data directly.
- Google's page structure (CSS selectors) changes periodically. If extraction
  stops working, the selectors in `search_google_maps` and `extract_details`
  are the first place to check/update.
- Email/phone extraction from websites is best-effort: many sites don't
  publish an email at all, or hide it behind a contact form.
- Running multiple cities in parallel means multiple simultaneous requests to
  Google from your IP. Higher parallelism = faster, but higher risk of
  CAPTCHAs / temporary blocks. Start at 1-2 and only raise it if it's working
  reliably for you.
- Resume works at the CITY level, not the individual-business level: if a
  city is interrupted partway through, its partial results are discarded and
  that whole city is retried on the next run (so you never get duplicate
  half-scraped rows for the same city).
"""

import argparse
import csv
import difflib
import json
import multiprocessing
import os
import random
import re
import shutil
import socket
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import datetime
from urllib.parse import quote_plus, urljoin, urlparse

import pandas as pd
import phonenumbers
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)

# --- EDIT THIS to point at your cities file (used only for CLI runs without --cities) ---
DEFAULT_CITIES_CSV = r"C:\Users\nakka\Documents\My Files\Soham documents\Coding\files\cities_sample.csv"
# -----------------------------------------------------------------------------

EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")
PHONE_RE = re.compile(
    r"(\+?\d{1,3}[\s.\-]?)?(\(?\d{2,4}\)?[\s.\-]?)?\d{3,5}[\s.\-]?\d{3,5}"
)
CONTACT_PATH_HINTS = ["contact", "contact-us", "about", "about-us", "get-in-touch"]

COMMON_BUSINESS_SUFFIXES = [
    "private limited", "pvt ltd", "pvt.ltd", "limited", "ltd",
    "industries", "industry", "enterprises", "enterprise", "corporation",
    "corp", "company", "co", "llp", "inc", "incorporated",
]

CHECKPOINT_SUFFIX = ".checkpoint.json"

# --- Lead Quality column (Sheet1) + lookup lists (Sheet2) -------------------
# The formula assumes Business Name is column C and Category is column D in
# Sheet1 -- true as long as those stay the first two fields after City/Search
# Query in Business.to_row() below. If that column order ever changes, this
# formula needs to be updated to match.
LEAD_QUALITY_HEADER = "Lead Quality"

LEAD_QUALITY_FORMULA_TEMPLATE = (
    # Human-readable formula (row 2 version), shown to the user in a cell
    # comment on the Lead Quality header so they can paste it in themselves.
    # Typed directly into Excel like this, Excel handles all the internal
    # "_xlfn."-style storage details on its own -- no prefixes needed here.
    '=LET(\n'
    '    biz, C2,\n'
    '    cat, D2,\n'
    '    listA, FILTER(Sheet2!$A$2:$A$100, Sheet2!$A$2:$A$100<>""),\n'
    '    listB, FILTER(Sheet2!$B$2:$B$100, Sheet2!$B$2:$B$100<>""),\n'
    '    listD, FILTER(Sheet2!$D$2:$D$100, Sheet2!$D$2:$D$100<>""),\n'
    '    listE, FILTER(Sheet2!$E$2:$E$100, Sheet2!$E$2:$E$100<>""),\n'
    '    isD, OR(ISNUMBER(SEARCH(listD, biz))),\n'
    '    isA, OR(ISNUMBER(SEARCH(listA, biz & " " & cat))),\n'
    '    isB, AND(OR(ISNUMBER(SEARCH(listB, biz))), ISNUMBER(MATCH(cat, listE, 0))),\n'
    '    IFS(\n'
    '        isD, "D",\n'
    '        isA, "A",\n'
    '        isB, "B",\n'
    '        TRUE, "C"\n'
    '    )\n'
    ')'
)

LEAD_QUALITY_COMMENT = (
    "Paste this formula in row 2 of this column, then drag/fill it down "
    "for the rest of the rows:\n\n" + LEAD_QUALITY_FORMULA_TEMPLATE
)

SHEET2_NAME = "Sheet2"
SHEET2_HEADERS = [
    "List of A Items",
    "List of B Items",
    "List of C Items",
    "List of D Items",
    "Most Probable Category",
]

# How long to back off after we detect Google is blocking/CAPTCHA-ing us,
# and how often to poll for internet connectivity while paused.
BLOCK_COOLDOWN_SECONDS = 90
INTERNET_CHECK_INTERVAL = 5

# Hard wall-clock ceiling for extracting a single listing's details. This
# exists because some listings load extra third-party JS (e.g. a "Delivery"
# widget) that can wedge that tab's renderer entirely -- and Playwright calls
# like query_selector()/query_selector_all() take no `timeout` argument at
# all, so a wedged tab can block them forever with nothing built-in to catch
# it. See extract_details_with_watchdog() below.
# Hard wall-clock ceiling for scraping one whole city (search + every listing
# + every website visit). Some listings load extra third-party JS (e.g. a
# "Delivery" widget) that can wedge that tab's renderer entirely -- and
# Playwright calls like query_selector()/query_selector_all() take no
# `timeout` argument at all, so a wedged tab can block them forever with
# nothing built-in to catch it.
#
# This MUST be enforced from a separate OS process, not a thread: Playwright's
# sync API is bound to the one thread that created it, and calling
# page/browser/context methods from any *other* thread corrupts that
# browser's connection permanently (that's exactly the "Cannot switch to a
# different thread" / greenlet errors that showed up when an earlier version
# of this script tried to watchdog a single listing via a background
# thread -- it broke navigation for every remaining listing in that city).
# A child process has its own independent Playwright connection, so the
# parent can safely kill it from the outside without touching any Playwright
# object across a thread boundary.
CITY_HARD_TIMEOUT_SECONDS = 20 * 60  # 20 minutes

# Phrases Google shows on its "unusual traffic" interstitial / soft-block page.
BLOCK_PAGE_SIGNS = [
    "unusual traffic",
    "our systems have detected unusual traffic",
    "/sorry/index",
    "recaptcha",
]


class GoogleBlockedError(Exception):
    """Raised when a page looks like Google's block/CAPTCHA interstitial
    instead of real results."""


@dataclass
class Business:
    city: str = ""
    query: str = ""
    name: str = ""
    category: str = ""
    address: str = ""
    phone_maps: str = ""
    rating: str = ""
    review_count: str = ""
    website: str = ""
    latitude: str = ""
    longitude: str = ""
    maps_link: str = ""
    open_status: str = ""
    plus_code: str = ""
    maps_city: str = ""
    maps_state: str = ""
    emails_found: list = field(default_factory=list)
    phones_found: list = field(default_factory=list)

    def to_row(self):
        return {
            "City": self.city,
            "Search Query": self.query,
            "Business Name": self.name,
            "Category": self.category,
            "Address": self.address,
            "Phone (Google Maps)": self.phone_maps,
            "Rating": self.rating,
            "Review Count": self.review_count,
            "Website": self.website,
            "Latitude": self.latitude,
            "Longitude": self.longitude,
            "Google Map Link": self.maps_link,
            "Open/Closed Status": self.open_status,
            "City (as on Google Maps)": self.maps_city,
            "State (as on Google Maps)": self.maps_state,
            "Emails Found": "; ".join(sorted(set(self.emails_found))),
            "Phones Found (site)": "; ".join(sorted(set(self.phones_found))),
        }


# ---------------------------------------------------------------------------
# Step 1: read cities
# ---------------------------------------------------------------------------

def read_cities(path, limit=None):
    cities = []
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        col = "city" if "city" in (reader.fieldnames or []) else reader.fieldnames[0]
        for row in reader:
            val = (row.get(col) or "").strip()
            if val:
                cities.append(val)
    if limit:
        cities = cities[:limit]
    return cities


# ---------------------------------------------------------------------------
# Connectivity helpers
# ---------------------------------------------------------------------------

def has_internet(timeout=3):
    """Best-effort check for a working internet connection (not just
    'can reach Google', since Google itself may be rate-limiting us)."""
    for host, port in (("8.8.8.8", 53), ("1.1.1.1", 53)):
        try:
            socket.create_connection((host, port), timeout=timeout).close()
            return True
        except OSError:
            continue
    return False


def wait_for_internet(cancel_event=None, check_interval=INTERNET_CHECK_INTERVAL):
    """Block until internet connectivity is back (or cancellation is
    requested). Returns False if we gave up because of cancellation,
    True otherwise (including if we were already connected)."""
    if has_internet():
        return True
    print("     [!] No internet connection detected -- pausing until it's back...")
    while not has_internet():
        if cancel_event is not None and cancel_event.is_set():
            return False
        time.sleep(check_interval)
    print("     [OK] Internet connection restored -- resuming...")
    return True


def looks_blocked(page):
    """Heuristic check for Google's 'unusual traffic' / CAPTCHA interstitial,
    as opposed to a real (even if empty) results page."""
    try:
        if "/sorry/" in (page.url or "").lower():
            return True
        text = page.content().lower()
    except Exception:
        return False
    return any(sign in text for sign in BLOCK_PAGE_SIGNS)


class AdaptiveLimiter:
    """A concurrency limiter whose capacity can be reduced at runtime.

    Used so that when we detect Google is blocking us, we can drop down to
    fewer simultaneous cities (e.g. all the way to 1) without tearing down
    the thread pool -- already-running workers finish normally, but no new
    ones start until capacity frees back up.
    """

    def __init__(self, limit):
        self._lock = threading.Condition()
        self._limit = max(1, limit)
        self._active = 0

    def acquire(self, cancel_event=None, poll_interval=1.0):
        with self._lock:
            while self._active >= self._limit:
                if cancel_event is not None and cancel_event.is_set():
                    return False
                self._lock.wait(timeout=poll_interval)
            self._active += 1
            return True

    def release(self):
        with self._lock:
            self._active = max(0, self._active - 1)
            self._lock.notify_all()

    def reduce_to(self, new_limit):
        with self._lock:
            new_limit = max(1, new_limit)
            if new_limit < self._limit:
                print(f"     [!] Reducing parallel cities to {new_limit} to cool down.")
            self._limit = new_limit
            self._lock.notify_all()


# ---------------------------------------------------------------------------
# Retry helpers
# ---------------------------------------------------------------------------

def goto_with_retry(page, url, retries=2, timeout=30000, wait_between=2.0, cancel_event=None):
    """Navigate to a URL, retrying on timeout/network errors. If a failure
    looks like a dropped internet connection, pause (without burning a
    retry) until connectivity is back, then keep trying."""
    attempt = 0
    while attempt <= retries:
        try:
            page.goto(url, timeout=timeout)
            return True
        except PlaywrightTimeoutError as e:
            print(f"     [!] Navigation timeout (attempt {attempt + 1}/{retries + 1}): {e}")
        except Exception as e:
            print(f"     [!] Navigation error (attempt {attempt + 1}/{retries + 1}): {e}")
            if not has_internet():
                if not wait_for_internet(cancel_event=cancel_event):
                    return False  # cancelled while waiting for connectivity
                continue  # connection's back -- retry now, don't count this as a used attempt
        if cancel_event is not None and cancel_event.is_set():
            return False
        attempt += 1
        if attempt <= retries:
            time.sleep(wait_between * attempt)
    return False


def fetch_page_text(url, timeout=10, retries=1, cancel_event=None):
    """GET a page's HTML, retrying once on transient failures. Pauses (without
    burning a retry) if the internet connection appears to be down."""
    attempt = 0
    while attempt <= retries:
        try:
            resp = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=timeout)
            resp.raise_for_status()
            return resp.text
        except requests.RequestException:
            if not has_internet():
                if not wait_for_internet(cancel_event=cancel_event):
                    return None
                continue
        if cancel_event is not None and cancel_event.is_set():
            return None
        attempt += 1
        if attempt <= retries:
            time.sleep(1.0)
    return None


# ---------------------------------------------------------------------------
# Phone number normalization
# ---------------------------------------------------------------------------

def format_phone(raw, default_region="IN"):
    """Parse and normalize a phone number using libphonenumber. Falls back
    to the raw string (stripped) if it can't be parsed."""
    if not raw:
        return ""
    raw = raw.strip()
    try:
        parsed = phonenumbers.parse(raw, default_region)
        if phonenumbers.is_valid_number(parsed):
            return phonenumbers.format_number(parsed, phonenumbers.PhoneNumberFormat.E164)
        return phonenumbers.format_number(parsed, phonenumbers.PhoneNumberFormat.INTERNATIONAL)
    except phonenumbers.NumberParseException:
        return raw


# ---------------------------------------------------------------------------
# Step 2-4: Google Maps search, scroll, extract listings
# ---------------------------------------------------------------------------

def search_google_maps(page, query, city, max_results=30, scroll_pause=1.5, max_scrolls=40, cancel_event=None):
    """Open Google Maps search for `query in city`, scroll the results panel
    until no new results load (or max_scrolls reached), and return a list of
    partially-filled Business objects."""
    full_query = f"{query} in {city}"
    url = f"https://www.google.com/maps/search/{quote_plus(full_query)}"
    print(f"  -> Navigating to Maps for: {full_query}")

    if not goto_with_retry(page, url, retries=2, timeout=60000, cancel_event=cancel_event):
        print("     [!] Failed to load Maps search after retries, skipping city.")
        return []

    if looks_blocked(page):
        raise GoogleBlockedError(f"Google showed a block/CAPTCHA page for city={city!r}")

    try:
        page.wait_for_selector('div[role="feed"]', timeout=15000)
    except PlaywrightTimeoutError:
        if looks_blocked(page):
            raise GoogleBlockedError(f"Google showed a block/CAPTCHA page for city={city!r}")
        print("     [!] No results feed found, page may have loaded a single result or blocked us.")
        return []

    feed = page.query_selector('div[role="feed"]')

    try:
        initial_height = page.evaluate("(el) => el.scrollHeight", feed)
        print(f"     [debug] results panel initial scrollHeight: {initial_height}px")
    except Exception:
        pass

    # IMPORTANT: Google Maps virtualizes this list -- as new cards render
    # while scrolling, older ones get removed from the DOM entirely to save
    # memory. If we only read cards once at the very end, we lose everything
    # that scrolled out of view. So we collect (href -> name) after every
    # scroll step and keep a running, de-duplicated set instead.
    collected = {}
    stagnant_rounds = 0

    for scroll_i in range(max_scrolls):
        if cancel_event is not None and cancel_event.is_set():
            print("     Cancelled while collecting listings -- stopping scroll early.")
            break

        cards = feed.query_selector_all('a.hfpxzc')
        new_found = 0
        for card in cards:
            href = card.get_attribute("href") or ""
            name = card.get_attribute("aria-label") or ""
            if href and name and href not in collected:
                collected[href] = name.strip()
                new_found += 1

        if len(collected) >= max_results:
            break

        # Scroll the results sidebar directly by manipulating its scrollTop.
        # (page.mouse.wheel() scrolls whatever the mouse cursor happens to be
        # sitting over, which is NOT reliably the results panel -- this was
        # the actual reason scrolling wasn't working.)
        try:
            before_height = page.evaluate("(el) => el.scrollHeight", feed)
            page.evaluate("(el) => { el.scrollTop = el.scrollHeight; }", feed)
        except Exception as e:
            print(f"     [!] Could not scroll results panel: {e}")
            before_height = None

        time.sleep(scroll_pause + random.uniform(0, 0.5))

        if before_height is not None:
            try:
                after_height = page.evaluate("(el) => el.scrollHeight", feed)
                if scroll_i < 3 or after_height != before_height:
                    print(f"     [debug] scroll {scroll_i + 1}: scrollHeight {before_height}px -> {after_height}px, {len(collected)} collected so far")
            except Exception:
                pass

        if new_found == 0:
            stagnant_rounds += 1
            if stagnant_rounds >= 3:
                break  # no new results after a few tries -> reached the end
        else:
            stagnant_rounds = 0

    print(f"     Found {len(collected)} listing links")
    businesses = []
    for href, name in list(collected.items())[:max_results]:
        b = Business(city=city, query=query, name=name)
        businesses.append((b, href))

    return businesses


LATLNG_RE = re.compile(r"@(-?\d+\.\d+),(-?\d+\.\d+)")
# Google embeds coordinates in the URL's data= parameter as "!3d<lat>!4d<lng>"
# on essentially every listing page -- the "@lat,lng,17z" form only shows up
# some of the time (e.g. typically the first listing navigated to in a fresh
# browser instance) so it can't be relied on alone. Try the !3d/!4d form
# first since it's the reliable one.
LATLNG_3D4D_RE = re.compile(r"!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)")


def parse_plus_code_label(label):
    """Split a Plus-code aria-label like 'Plus code: 7JXR+2Q Pune, Maharashtra'
    into (code, locality). Falls back gracefully if the format doesn't match."""
    if not label:
        return "", ""
    text = label.strip()
    text = re.sub(r"^plus code:\s*", "", text, flags=re.IGNORECASE).strip()
    # Plus codes are of the form XXXX+XX (optionally with a leading area code
    # like "7JXR+2Q" or "8Q7XR+2Q"), followed by a space and the locality.
    m = re.match(r"^([A-Z0-9]{4,8}\+[A-Z0-9]{2,3})\s*(.*)$", text, flags=re.IGNORECASE)
    if m:
        code, locality = m.group(1), m.group(2).strip()
        return code, locality
    return text, ""


def parse_city_state(locality):
    """Split a Plus-code locality string into (city, state).

    Google's locality text is a comma-separated list running from most
    specific to least specific, e.g. "Kanjhawala Industrial Area,
    Kanjhawala Village, Delhi" or just "Pune, Maharashtra" or a single
    "Delhi". The last part is always the state; the second-to-last part
    (skipping over any neighborhood/area names before it) is the city. If
    there's only one part, city and state are the same.
    """
    if not locality:
        return "", ""
    parts = [p.strip() for p in locality.split(",") if p.strip()]
    if not parts:
        return "", ""
    if len(parts) == 1:
        return parts[0], parts[0]
    return parts[-2], parts[-1]


def extract_details(page, href, panel_retries=1, cancel_event=None):
    """Navigate to a listing and pull category / address / phone / website / rating
    / coordinates / maps link / open-closed status / plus code / maps locality.
    Retries the whole navigation+read if the panel comes back empty."""
    details = {
        "category": "", "address": "", "phone_maps": "", "rating": "", "review_count": "", "website": "",
        "latitude": "", "longitude": "", "maps_link": "", "open_status": "",
        "plus_code": "", "maps_city": "", "maps_state": "",
    }

    for attempt in range(panel_retries + 1):
        if not goto_with_retry(page, href, retries=1, timeout=30000, cancel_event=cancel_event):
            print(f"     [!] Could not load listing page: {href[:60]}...")
            break
        if looks_blocked(page):
            raise GoogleBlockedError(f"Google showed a block/CAPTCHA page loading: {href[:60]}...")
        try:
            page.wait_for_selector("h1.DUwDvf", timeout=8000)
        except PlaywrightTimeoutError:
            pass
        page.wait_for_timeout(800)

        # Category label (e.g. "Manufacturer", "Wholesaler", "Heating Equipment
        # Supplier") shown just below the business name. Google's class name
        # for this ("DkEaL") isn't a stable public API and may change --
        # if this stops finding anything, inspect a listing page (right-click
        # the category text -> Inspect) and update the selector below.
        category_el = page.query_selector("button.DkEaL")
        if category_el:
            details["category"] = category_el.inner_text().strip()

        addr_el = page.query_selector('button[data-item-id="address"]')
        if addr_el:
            details["address"] = addr_el.get_attribute("aria-label") or addr_el.inner_text()

        phone_el = page.query_selector('button[data-item-id^="phone:tel:"]')
        if phone_el:
            details["phone_maps"] = phone_el.get_attribute("aria-label") or phone_el.inner_text()

        site_el = page.query_selector('a[data-item-id="authority"]')
        if site_el:
            details["website"] = site_el.get_attribute("href") or ""

        # Rating + Review Count both live inside the same "F7nice" block:
        # typically <span aria-hidden="true">4.5</span> (rating) followed by
        # <span aria-hidden="true">(123)</span> (review count in parens).
        # Class name isn't a stable public API -- if this stops finding
        # anything, inspect the stars/review-count area on a listing page.
        rating_block_spans = page.query_selector_all('div.F7nice span[aria-hidden="true"]')
        if len(rating_block_spans) >= 1:
            details["rating"] = rating_block_spans[0].inner_text().strip()
        if len(rating_block_spans) >= 2:
            details["review_count"] = re.sub(r"[^\d]", "", rating_block_spans[1].inner_text())
        if not details["review_count"]:
            # Fallback: some listings expose it via an aria-label instead,
            # e.g. aria-label="123 reviews".
            review_el = page.query_selector('span[aria-label*="review" i]')
            if review_el:
                label = review_el.get_attribute("aria-label") or review_el.inner_text()
                digits = re.sub(r"[^\d]", "", label)
                if digits:
                    details["review_count"] = digits

        # Google Map Link + Latitude/Longitude. See LATLNG_3D4D_RE comment
        # above for why we check that pattern first.
        current_url = page.url
        details["maps_link"] = current_url
        latlng_match = LATLNG_3D4D_RE.search(current_url) or LATLNG_RE.search(current_url)
        if latlng_match:
            details["latitude"], details["longitude"] = latlng_match.group(1), latlng_match.group(2)

        # Open/Closed status -- shown near the hours, e.g. "Open ⋅ Closes 9 pm"
        # or "Closed ⋅ Opens 9 am Tue". Class name ("ZDu9vd") is not a stable
        # public API and may change -- if this stops finding anything, inspect
        # the text near the hours on a listing page and update the selector.
        status_el = page.query_selector("span.ZDu9vd > span")
        if status_el:
            status_text = status_el.inner_text().strip()
            details["open_status"] = status_text
        else:
            # Fallback: some listings show it in the top info row instead.
            alt_status_el = page.query_selector('span[aria-label*="Open" i], span[aria-label*="Closed" i]')
            if alt_status_el:
                details["open_status"] = (alt_status_el.get_attribute("aria-label") or alt_status_el.inner_text()).strip()

        # Plus Code -- Google's global short-address code for the location,
        # e.g. "Plus code: 7JXR+2Q Pune, Maharashtra". The locality after the
        # code is split into "City (as on Google Maps)" and
        # "State (as on Google Maps)" -- see parse_city_state() for the rule.
        plus_code_el = page.query_selector('button[data-item-id="oloc"]')
        if plus_code_el:
            label = plus_code_el.get_attribute("aria-label") or plus_code_el.inner_text()
            code, locality = parse_plus_code_label(label)
            details["plus_code"] = code
            details["maps_city"], details["maps_state"] = parse_city_state(locality)

        if any(details.values()) or attempt >= panel_retries:
            break
        page.wait_for_timeout(1000)

    return details


# ---------------------------------------------------------------------------
# Step 5-7: visit each website, extract emails/phones
# ---------------------------------------------------------------------------

def find_contact_links(html, base_url):
    soup = BeautifulSoup(html, "html.parser")
    links = set()
    for a in soup.find_all("a", href=True):
        href = a["href"]
        low = href.lower()
        if any(hint in low for hint in CONTACT_PATH_HINTS):
            links.add(urljoin(base_url, href))
    return list(links)[:3]


def extract_contacts_from_html(html):
    """Pull candidate emails and phone numbers out of a page's HTML.

    Emails come from two sources: a regex sweep of the raw text (catches
    plain-text addresses), plus explicit ``mailto:`` links (catches
    addresses that are only present as a link target -- e.g. an icon-only
    "Email us" button with no visible address text, which the regex sweep
    alone would miss entirely).
    """
    emails = set(EMAIL_RE.findall(html))

    soup = BeautifulSoup(html, "html.parser")
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if href.lower().startswith("mailto:"):
            addr = href[7:].split("?")[0].strip()
            if addr:
                emails.add(addr)

    emails = {e for e in emails if not e.lower().endswith((".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp"))}

    phones = set()
    for m in PHONE_RE.findall(html):
        candidate = "".join(m).strip()
        digits = re.sub(r"\D", "", candidate)
        if 7 <= len(digits) <= 13:
            phones.add(candidate.strip())
    return emails, phones


def scrape_website_contacts(website_url, delay_range=(1, 2.5), cancel_event=None):
    emails, phones = set(), set()
    if not website_url:
        return emails, phones

    parsed = urlparse(website_url)
    if not parsed.scheme:
        website_url = "https://" + website_url

    html = fetch_page_text(website_url, cancel_event=cancel_event)
    if html:
        e, p = extract_contacts_from_html(html)
        emails |= e
        phones |= p

        if not emails:
            for link in find_contact_links(html, website_url):
                time.sleep(random.uniform(*delay_range))
                sub_html = fetch_page_text(link, cancel_event=cancel_event)
                if sub_html:
                    e2, p2 = extract_contacts_from_html(sub_html)
                    emails |= e2
                    phones |= p2

    return emails, phones


# ---------------------------------------------------------------------------
# Duplicate detection
# ---------------------------------------------------------------------------

def normalize_name(name):
    name = (name or "").lower()
    name = re.sub(r"[^\w\s]", " ", name)
    for suffix in COMMON_BUSINESS_SUFFIXES:
        name = re.sub(rf"\b{re.escape(suffix)}\b", " ", name)
    name = re.sub(r"\s+", " ", name).strip()
    return name


def dedupe_rows(rows):
    """Merge rows that look like the same business: matching phone number,
    matching website domain, or a very similar name within the same city."""
    deduped = []
    seen = []
    dup_count = 0

    for row in rows:
        norm_name = normalize_name(row.get("Business Name", ""))
        phone_digits = re.sub(r"\D", "", row.get("Phone (Google Maps)", "") or "")
        website = (row.get("Website") or "").strip()
        domain = ""
        if website:
            p = urlparse(website if "://" in website else "https://" + website)
            domain = p.netloc.lower().replace("www.", "")

        match = None
        for entry in seen:
            same_phone = bool(phone_digits) and phone_digits == entry["phone"]
            same_domain = bool(domain) and domain == entry["domain"]
            same_city = row.get("City") == entry["row"].get("City")
            name_sim = (
                difflib.SequenceMatcher(None, norm_name, entry["name"]).ratio()
                if norm_name and entry["name"] else 0
            )
            if same_phone or same_domain or (same_city and name_sim > 0.85):
                match = entry
                break

        if match:
            dup_count += 1
            for k, v in row.items():
                if not match["row"].get(k) and v:
                    match["row"][k] = v
        else:
            entry = {"name": norm_name, "phone": phone_digits, "domain": domain, "row": row}
            seen.append(entry)
            deduped.append(row)

    if dup_count:
        print(f"     Removed {dup_count} duplicate listing(s).")
    return deduped


# ---------------------------------------------------------------------------
# Checkpointing
# ---------------------------------------------------------------------------

def checkpoint_path_for(output_path):
    return output_path + CHECKPOINT_SUFFIX


def load_checkpoint(output_path, cities_path, query):
    path = checkpoint_path_for(output_path)
    if not os.path.exists(path):
        return None
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if data.get("cities_path") == cities_path and data.get("query") == query:
            return data
        print("     [!] Checkpoint found but doesn't match this cities file/search term -- starting fresh.")
        return None
    except Exception:
        return None


def save_checkpoint(output_path, cities_path, query, completed_cities, rows):
    path = checkpoint_path_for(output_path)
    data = {
        "cities_path": cities_path,
        "query": query,
        "completed_cities": sorted(completed_cities),
        "rows": rows,
    }
    tmp_path = path + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(data, f)
    os.replace(tmp_path, path)


def clear_checkpoint(output_path):
    path = checkpoint_path_for(output_path)
    if os.path.exists(path):
        os.remove(path)


def backup_existing_output(output_path):
    """If output_path already exists, copy it aside before this run
    potentially overwrites it. This is the safety net for exactly the
    mistake that prompted it: reusing an output filename from an earlier,
    unrelated run (different cities file/search term) -- the checkpoint
    won't match, so the run "starts fresh" and would otherwise silently
    overwrite the old file's leads with the new run's (initially empty)
    results as it saves progress after each city.

    Returns the backup path on success, or None if there was nothing to
    back up (or the backup itself failed, in which case we just warn and
    let the run continue rather than blocking it).
    """
    if not os.path.exists(output_path):
        return None
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    root, ext = os.path.splitext(output_path)
    backup_path = f"{root}.backup_{ts}{ext}"
    try:
        shutil.copy2(output_path, backup_path)
        print(f"     [safety] Existing output file backed up to: {backup_path}")
        return backup_path
    except Exception as e:
        print(f"     [!] Could not back up existing output file before overwriting it: {e}")
        return None


OUTPUT_COLUMNS = [
    "City", "Search Query", "Business Name", "Category", "Address",
    "Phone (Google Maps)", "Rating", "Review Count", "Website",
    "Latitude", "Longitude", "Google Map Link", "Open/Closed Status",
    "City (as on Google Maps)", "State (as on Google Maps)",
    "Emails Found", "Phones Found (site)",
]


def _read_existing_sheet2(output_path):
    """If output_path already exists and has a Sheet2, return its rows
    (as a list of value-lists) so we can carry the user's lookup lists
    forward instead of overwriting them on every save."""
    if not os.path.exists(output_path):
        return None
    try:
        wb = load_workbook(output_path, data_only=False)
    except Exception:
        return None
    if SHEET2_NAME not in wb.sheetnames:
        return None
    ws2 = wb[SHEET2_NAME]
    return [[cell.value for cell in row] for row in ws2.iter_rows()]


def save_excel(rows, output_path):
    existing_sheet2_rows = _read_existing_sheet2(output_path)

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Sheet1"

    columns = OUTPUT_COLUMNS + [LEAD_QUALITY_HEADER]
    ws1.append(columns)

    lead_quality_col = len(columns)
    header_cell = ws1.cell(row=1, column=lead_quality_col)
    header_cell.comment = Comment(LEAD_QUALITY_COMMENT, "Lead Scraper")

    for row_dict in rows:
        values = [row_dict.get(col) for col in OUTPUT_COLUMNS]
        ws1.append(values + [None])  # Lead Quality left blank -- paste formula manually, see header comment

    ws2 = wb.create_sheet(SHEET2_NAME)
    if existing_sheet2_rows:
        for r_idx, row_vals in enumerate(existing_sheet2_rows, start=1):
            for c_idx, val in enumerate(row_vals, start=1):
                ws2.cell(row=r_idx, column=c_idx, value=val)
    else:
        ws2.append(SHEET2_HEADERS)

    wb.save(output_path)


# ---------------------------------------------------------------------------
# Per-city scraping (runs inside its own browser instance/thread)
# ---------------------------------------------------------------------------

def valid_phones_only(raw_phones, default_region):
    """Format and keep only phone-number candidates that libphonenumber
    actually considers valid. PHONE_RE is deliberately loose (it has to
    catch numbers in all sorts of formats), so plenty of what it matches
    on a business website is really prices, dates, SKUs, etc. -- filtering
    on validity here is what keeps that noise out of the final output."""
    kept = []
    for raw in raw_phones:
        formatted = format_phone(raw, default_region)
        try:
            parsed = phonenumbers.parse(formatted, default_region)
            if phonenumbers.is_valid_number(parsed):
                kept.append(formatted)
        except phonenumbers.NumberParseException:
            continue
    return kept


def _new_page_with_dialog_guard(context):
    """Open a fresh page/tab and make sure it auto-dismisses any native JS
    dialog, so we're never left waiting on one (belt-and-suspenders -- see
    the dialog handler set up in process_city() for the main page too)."""
    page = context.new_page()
    page.on("dialog", lambda dialog: dialog.dismiss())
    return page


def scrape_one_city(context, page, query, city, max_results, default_region, cancel_event=None):
    listings = search_google_maps(page, query, city, max_results=max_results, cancel_event=cancel_event)
    businesses = []

    for business, href in listings:
        if cancel_event is not None and cancel_event.is_set():
            print(f"     Cancelled mid-city ({city}) -- discarding partial results for this city.")
            return None

        print(f"  - {business.name}")
        if href:
            details = extract_details(page, href, cancel_event=cancel_event)
            business.category = details["category"]
            business.address = details["address"]
            business.phone_maps = format_phone(details["phone_maps"], default_region)
            business.rating = details["rating"]
            business.review_count = details["review_count"]
            business.website = details["website"]
            business.latitude = details["latitude"]
            business.longitude = details["longitude"]
            business.maps_link = details["maps_link"]
            business.open_status = details["open_status"]
            business.plus_code = details["plus_code"]
            business.maps_city = details["maps_city"]
            business.maps_state = details["maps_state"]
            if not any(details.values()):
                print("      [debug] no category/address/phone/website/rating captured for this listing")

        if business.website:
            emails, phones = scrape_website_contacts(business.website, cancel_event=cancel_event)
            business.emails_found = list(emails)
            business.phones_found = valid_phones_only(phones, default_region)
            if emails:
                print(f"      found email(s): {emails}")

        businesses.append(business)
        time.sleep(random.uniform(1, 2))

    # Catch cancellation that landed on (or after) the very last listing --
    # the in-loop check above only fires before starting the *next* item, so
    # without this, a cancel during the final listing would slip through and
    # get this city wrongly marked complete in the checkpoint.
    if cancel_event is not None and cancel_event.is_set():
        print(f"     Cancelled mid-city ({city}) -- discarding partial results for this city.")
        return None

    return businesses


def _city_worker(city, query, max_results, default_region, headless, log_queue, result_queue):
    """Entry point for the child PROCESS that scrapes one whole city.

    This has to be its own OS process (launched via multiprocessing), not a
    thread, so that the parent can enforce CITY_HARD_TIMEOUT_SECONDS by
    killing it from the outside if it hangs -- see the comment on that
    constant for why a thread-based watchdog corrupts Playwright's
    connection instead of fixing anything.

    Puts exactly one result onto result_queue:
      ("ok", [row_dict, ...])   -- success, already converted to plain dicts
                                   (so nothing but built-in types has to
                                   cross the process boundary)
      ("blocked", message)      -- Google showed a block/CAPTCHA page
      ("error", message)        -- anything else went wrong

    All print() output is forwarded onto log_queue so the parent process can
    display it (prints made in this child process would otherwise vanish --
    they don't go through the GUI's redirected sys.stdout, which only
    watches the main process).
    """

    class _QueueWriter:
        def write(self, text):
            if text:
                log_queue.put(text)

        def flush(self):
            pass

    sys.stdout = _QueueWriter()
    sys.stderr = _QueueWriter()

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=headless)
            context = browser.new_context(user_agent=USER_AGENT, locale="en-US")
            context.set_default_timeout(30000)  # applies to goto/wait_for_selector/etc.
            page = _new_page_with_dialog_guard(context)
            businesses = scrape_one_city(
                context, page, query, city, max_results, default_region, cancel_event=None
            )
            browser.close()
        if businesses is None:
            result_queue.put(("error", "worker returned no results"))
        else:
            result_queue.put(("ok", [b.to_row() for b in businesses]))
    except GoogleBlockedError as e:
        result_queue.put(("blocked", str(e)))
    except Exception as e:
        result_queue.put(("error", str(e)))


# ---------------------------------------------------------------------------
# Orchestration
# ---------------------------------------------------------------------------

def run(
    cities_path,
    query,
    output_path,
    limit_cities=None,
    max_results=20,
    headless=True,
    parallel_cities=1,
    resume=True,
    default_region="IN",
    progress_callback=None,
    cancel_event=None,
):
    """
    progress_callback(done_cities, total_cities, message) is called after
    each city finishes (or is skipped). cancel_event, if provided, is a
    threading.Event -- setting it stops new cities from starting; cities
    already in progress finish (or abandon partial results) gracefully.
    """
    cities = read_cities(cities_path, limit=limit_cities)
    if not cities:
        print("No cities found in input file.")
        return

    checkpoint = load_checkpoint(output_path, cities_path, query) if resume else None
    if checkpoint:
        completed_cities = set(checkpoint["completed_cities"])
        all_rows = checkpoint["rows"]
        print(f"Resuming from checkpoint: {len(completed_cities)} cities already done, {len(all_rows)} rows loaded.")
    else:
        # Starting fresh -- if a file already sits at output_path (e.g. you
        # reused a filename from an earlier, unrelated run), back it up
        # before anything here can overwrite it.
        backup_existing_output(output_path)
        completed_cities = set()
        all_rows = []

    remaining_cities = [c for c in cities if c not in completed_cities]
    total_cities = len(cities)
    done_count = len(completed_cities)

    print(f"Loaded {len(cities)} cities: {cities}")
    if progress_callback:
        progress_callback(done_count, total_cities, "Starting...")

    if not remaining_cities:
        print("All cities already completed per checkpoint. Re-saving output...")
    else:
        print(f"Processing {len(remaining_cities)} remaining cities (parallel_cities={parallel_cities})...")
        lock = threading.Lock()
        # Lets us drop concurrency down (e.g. to 1) at runtime if Google starts
        # blocking/CAPTCHA-ing us, without tearing down the thread pool.
        limiter = AdaptiveLimiter(max(1, parallel_cities))

        def process_city(city):
            if cancel_event is not None and cancel_event.is_set():
                return city, None

            if not limiter.acquire(cancel_event=cancel_event):
                return city, None  # cancelled while waiting for a free slot -- nothing to release

            try:
                if cancel_event is not None and cancel_event.is_set():
                    return city, None

                if not wait_for_internet(cancel_event=cancel_event):
                    return city, None  # cancelled while waiting for connectivity

                print(f"\n=== City: {city} ===")

                log_queue = multiprocessing.Queue()
                result_queue = multiprocessing.Queue()
                proc = multiprocessing.Process(
                    target=_city_worker,
                    args=(city, query, max_results, default_region, headless, log_queue, result_queue),
                    daemon=True,
                )
                proc.start()

                def drain_logs():
                    while not log_queue.empty():
                        print(log_queue.get().rstrip("\n"))

                deadline = time.monotonic() + CITY_HARD_TIMEOUT_SECONDS
                outcome = None
                while True:
                    drain_logs()

                    if not result_queue.empty():
                        outcome = result_queue.get()
                        break

                    if cancel_event is not None and cancel_event.is_set():
                        print(
                            f"     Cancel requested -- stopping city {city} immediately "
                            "(in-progress work is discarded, not saved half-done)."
                        )
                        proc.terminate()
                        proc.join(timeout=5)
                        return city, None

                    if time.monotonic() >= deadline:
                        print(
                            f"     [!] City {city} exceeded the {CITY_HARD_TIMEOUT_SECONDS}s hard "
                            "timeout (a listing's page likely got wedged, e.g. by a Delivery "
                            "widget's JS) -- killing this city's browser and retrying it next run."
                        )
                        proc.terminate()
                        proc.join(timeout=5)
                        if proc.is_alive():
                            proc.kill()
                        return city, None

                    if not proc.is_alive():
                        drain_logs()
                        print(f"     [!] City {city}'s worker process ended unexpectedly.")
                        return city, None

                    time.sleep(0.5)

                drain_logs()  # catch any log lines that arrived alongside the result

                kind, payload = outcome
                if kind == "ok":
                    return city, payload  # already a list of row-dicts
                elif kind == "blocked":
                    print(f"     [!] {payload}")
                    limiter.reduce_to(1)
                    print(f"     Cooling down for {BLOCK_COOLDOWN_SECONDS}s before retrying other cities...")
                    for _ in range(BLOCK_COOLDOWN_SECONDS):
                        if cancel_event is not None and cancel_event.is_set():
                            break
                        time.sleep(1)
                    return city, None  # not marked completed -- will be retried next run
                else:
                    print(f"     [!] City {city} failed entirely: {payload}")
                    return city, None
            finally:
                # We only reach here after a successful acquire() above, so
                # it's always safe (and necessary) to release exactly once.
                limiter.release()

        with ThreadPoolExecutor(max_workers=max(1, parallel_cities)) as executor:
            futures = {executor.submit(process_city, city): city for city in remaining_cities}
            for future in as_completed(futures):
                city = futures[future]
                try:
                    _, row_dicts = future.result()
                except Exception as e:
                    print(f"     [!] Unexpected error processing {city}: {e}")
                    row_dicts = None

                if row_dicts is None:
                    continue  # cancelled, blocked, failed, timed out, or discarded -- don't mark completed

                with lock:
                    all_rows.extend(row_dicts)  # already row-dicts, built inside the child process
                    completed_cities.add(city)
                    done_count += 1
                    save_checkpoint(output_path, cities_path, query, completed_cities, all_rows)
                    # Save a live (undeduped) snapshot so the Excel file has
                    # something to look at mid-run -- the expensive dedupe pass
                    # only runs once, right before we finish (see below).
                    save_excel(list(all_rows), output_path)

                if progress_callback:
                    progress_callback(done_count, total_cities, f"Finished {city}")

    # Dedupe happens exactly once here -- whether the run finished naturally
    # or was cancelled (cancellation just makes the loop above end sooner).
    final_rows = dedupe_rows(all_rows)
    save_excel(final_rows, output_path)
    print(f"\nSaved {len(final_rows)} rows (after dedupe) to {output_path}")

    if cancel_event is not None and cancel_event.is_set():
        print("Run was cancelled. Checkpoint kept -- re-run with the same settings to resume.")
    elif len(completed_cities) >= total_cities:
        # Checkpoint is kept (not cleared) even on full completion: if you add
        # more cities to your cities.csv later and re-run with the same
        # output file, the cities already done here will be skipped instead
        # of re-scraped from scratch.
        save_checkpoint(output_path, cities_path, query, completed_cities, all_rows)
        print("All cities completed -- checkpoint kept in case you add more cities to this cities.csv later.")
    else:
        print("Run ended early. Checkpoint kept -- re-run with the same settings to resume.")


def main():
    parser = argparse.ArgumentParser(description="Scrape business leads from Google Maps + websites.")
    parser.add_argument("--cities", default=DEFAULT_CITIES_CSV, help="Path to cities CSV (column named 'city').")
    parser.add_argument("--query", default="Industrial Heater Manufacturers", help="Search phrase.")
    parser.add_argument("--output", default="leads.xlsx", help="Output Excel file path.")
    parser.add_argument("--limit-cities", type=int, default=None, help="Only process the first N cities.")
    parser.add_argument("--max-results", type=int, default=20, help="Max businesses to pull per city.")
    parser.add_argument("--parallel-cities", type=int, default=1, help="How many cities to scrape at once (1-3 recommended).")
    parser.add_argument("--no-resume", action="store_true", help="Ignore any existing checkpoint and start fresh.")
    parser.add_argument("--region", default="IN", help="Default 2-letter region code for phone parsing, e.g. IN, US, GB.")
    parser.add_argument("--show-browser", action="store_true", help="Run with a visible browser window.")
    args = parser.parse_args()

    def cli_progress(done, total, message):
        pct = int((done / total) * 100) if total else 0
        print(f"[progress] {done}/{total} cities ({pct}%) -- {message}")

    run(
        cities_path=args.cities,
        query=args.query,
        output_path=args.output,
        limit_cities=args.limit_cities,
        max_results=args.max_results,
        headless=not args.show_browser,
        parallel_cities=args.parallel_cities,
        resume=not args.no_resume,
        default_region=args.region,
        progress_callback=cli_progress,
    )


if __name__ == "__main__":
    multiprocessing.freeze_support()  # harmless no-op on a normal run; only
    # matters if this script is ever packaged into a frozen .exe on Windows.
    main()
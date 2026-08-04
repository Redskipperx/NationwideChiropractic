"""
Enrich the Nevada chiropractor license export with phone, website URL, and email.

How it works:
  1. Reads Nevada Chiro.xlsx (no header row: license, first, last, city, profession, status)
  2. For each person, searches Google Places API (New): "First Last chiropractor City, NV"
  3. Grabs phone + website from the top result
  4. Visits the website (mailto: links first, then homepage/contact pages) for an email
  5. Writes to an output CSV, saving as it goes
     (safe to stop and re-run -- it skips rows already done,
      but RETRIES rows that came back completely empty)

Setup:
  pip install requests pandas openpyxl beautifulsoup4
  Paste your Google API key below (the same one your Texas script uses).

Usage:
  python ChiroEnrich.py
"""

import os
import re
import sys
import time
from urllib.parse import urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook

# ============================================================
API_KEY = "AIzaSyDhgF4_y6RHttugF8mvAoUuIzSAHrNrzLQ"

# Test mode: only process this many rows. Set to None to run the full list.
LIMIT = None
# ============================================================

INPUT_FILE = "Nevada Chiro.xlsx"
OUTPUT_FILE = "nevada_chiro_enriched.csv"

SKIP_NA_CITY = True          # skip the ~173 rows whose city is "N/A"
DELAY_SECONDS = 0.3          # pause between API calls
REQUEST_TIMEOUT = 12         # seconds for website fetches
SAVE_EVERY = 10              # flush to disk every N rows

# The export has a mailing city but no state. Cities in this set get ", NV"
# appended to the query; anything else is searched without a state, so
# sanity-check the Address column in the output for those.
NEVADA_CITIES = {
    "las vegas", "n. las vegas", "north las vegas", "henderson", "reno",
    "sparks", "carson city", "pahrump", "parhump", "minden", "mesquite",
    "fallon", "elko", "ely", "winnemucca", "gardnerville", "incline village",
    "boulder city", "laughlin", "dayton", "fernley", "yerington", "logandale",
    "moapa", "overton", "battle mountain", "lovelock", "tonopah", "hawthorne",
    "shurz", "schurz", "gerlach", "silver springs", "spring creek", "wells",
    "zephyr cove", "stateline", "verdi", "genoa", "washoe valley",
    "amargosa valley", "indian springs", "beatty", "caliente", "eureka",
}

EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")
EMAIL_BLACKLIST = ("example.com", "sentry.io", "wixpress.com", "yourdomain",
                   "squarespace.com", "godaddy", "domain.com", "noreply",
                   "no-reply", ".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg")

HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}


def load_rows(path):
    """The export has no header row. Columns: license, first, last, city, profession, status."""
    wb = load_workbook(path, read_only=True)
    ws = wb.active
    rows, seen = [], set()
    for r in ws.iter_rows(values_only=True):
        if not r or not r[0]:
            continue                                   # blank spacer rows
        lic = str(r[0]).strip()
        first = (r[1] or "").strip().title()
        last = (r[2] or "").strip().title()
        city = (r[3] or "").strip().title()
        status = (r[5] or "").strip()
        if not first or not last:
            continue
        if SKIP_NA_CITY and city.upper() in {"N/A", "NA", ""}:
            continue
        if lic in seen:                                # duplicate license numbers
            continue
        seen.add(lic)
        rows.append({"License": lic, "First": first, "Last": last,
                     "City": city, "Status": status})
    return pd.DataFrame(rows)


def build_query(first, last, city):
    if city.lower() in NEVADA_CITIES:
        city = f"{city}, NV"
    return f"{first} {last} chiropractor {city}"


def places_search(query):
    """Google Places (New) Text Search. Returns (phone, website, address, name)."""
    url = "https://places.googleapis.com/v1/places:searchText"
    headers = {
        "Content-Type": "application/json",
        "X-Goog-Api-Key": API_KEY,
        "X-Goog-FieldMask": (
            "places.displayName,places.nationalPhoneNumber,"
            "places.websiteUri,places.formattedAddress"
        ),
    }
    body = {"textQuery": query, "maxResultCount": 1}
    # 403s can be transient right after enabling the API (propagation lag),
    # and 429/5xx are always worth retrying.
    for attempt in range(1, 4):
        try:
            r = requests.post(url, json=body, headers=headers, timeout=REQUEST_TIMEOUT)
            if r.status_code == 200:
                places = r.json().get("places", [])
                if not places:
                    print("    (no results for this query)")
                    return None, None, None, None
                p = places[0]
                return (p.get("nationalPhoneNumber"),
                        p.get("websiteUri"),
                        p.get("formattedAddress"),
                        (p.get("displayName") or {}).get("text"))
            if r.status_code in (403, 429) or r.status_code >= 500:
                print(f"    ! Places API HTTP {r.status_code} "
                      f"(attempt {attempt}/3): {r.text[:200]}")
                if attempt < 3:
                    time.sleep(2 * attempt)          # 2s, then 4s
                continue
            # Non-retryable error (bad request, etc.)
            print(f"    ! Places API HTTP {r.status_code}: {r.text[:300]}")
            return None, None, None, None
        except requests.RequestException as e:
            print(f"    ! Places API error (attempt {attempt}/3): {e}")
            if attempt < 3:
                time.sleep(2 * attempt)
    return None, None, None, None


def extract_emails(html):
    found = []
    for email in EMAIL_RE.findall(html):
        low = email.lower()
        if any(bad in low for bad in EMAIL_BLACKLIST):
            continue
        if low not in found:
            found.append(low)
    return found


def scrape_email(website):
    """mailto: links first (most reliable), then regex over the page text."""
    if not website:
        return None
    base = website.rstrip("/")
    host = urlparse(base).netloc
    root = ".".join(host.split(".")[-2:]) if host else ""
    candidates = [base, base + "/contact", base + "/contact-us",
                  base + "/contactus", base + "/about", base + "/about-us",
                  base + "/new-patients"]
    for url in candidates:
        try:
            r = requests.get(url, headers=HEADERS, timeout=REQUEST_TIMEOUT)
            if r.status_code != 200:
                continue
            soup = BeautifulSoup(r.text, "html.parser")
            for a in soup.select('a[href^="mailto:"]'):
                addr = a["href"].split("mailto:")[1].split("?")[0].strip()
                if addr and EMAIL_RE.fullmatch(addr):
                    return addr.lower()
            emails = extract_emails(r.text)
            if emails:
                # prefer an address on the practice's own domain
                emails.sort(key=lambda e: root not in e.split("@")[-1])
                return emails[0]
        except requests.RequestException:
            continue
    return None


def main():
    if API_KEY.startswith("PASTE_"):
        sys.exit("Please paste your API key into the API_KEY variable at the top of the script.")
    if not os.path.exists(INPUT_FILE):
        sys.exit(f"Can't find {INPUT_FILE} next to this script.")

    df = load_rows(INPUT_FILE)
    print(f"Loaded {len(df)} usable records from {INPUT_FILE}.")

    if LIMIT is not None:
        df = df.head(LIMIT)
        print(f"TEST MODE: only processing the first {LIMIT} rows. Set LIMIT = None for the full run.")

    # Resume support: a row only counts as "done" if it actually got data.
    # Rows that came back completely empty (e.g. from a failed earlier run)
    # are dropped from the saved CSV and retried.
    if os.path.exists(OUTPUT_FILE):
        done = pd.read_csv(OUTPUT_FILE)
        data_cols = [c for c in ("Phone", "Website", "Email") if c in done.columns]
        if data_cols and "License" in done.columns:
            has_data = done[data_cols].notna().any(axis=1)
            retry_count = int((~has_data).sum())
            if retry_count:
                print(f"Retrying {retry_count} previously-empty rows.")
            done = done[has_data].reset_index(drop=True)
            done_keys = set(done["License"].astype(str))
        else:
            done = pd.DataFrame()
            done_keys = set()
        print(f"Resuming -- {len(done_keys)} rows already have data.")
    else:
        done = pd.DataFrame()
        done_keys = set()

    results = []
    total = len(df)

    for i, row in df.iterrows():
        if str(row["License"]) in done_keys:
            continue

        query = build_query(row["First"], row["Last"], row["City"])
        print(f"[{i + 1}/{total}] {query}")

        phone, website, address, matched = places_search(query)
        email = scrape_email(website) if website else None

        print(f"    phone: {phone or '-'} | url: {website or '-'} | email: {email or '-'}")
        print(f"    matched: {matched or '-'} | {address or '-'}")

        out_row = row.to_dict()
        out_row["Phone"] = phone
        out_row["Email"] = email
        out_row["Website"] = website
        out_row["Matched Name"] = matched
        out_row["Address"] = address
        results.append(out_row)

        if len(results) % SAVE_EVERY == 0:
            pd.concat([done, pd.DataFrame(results)], ignore_index=True).to_csv(OUTPUT_FILE, index=False)

        time.sleep(DELAY_SECONDS)

    final = pd.concat([done, pd.DataFrame(results)], ignore_index=True)
    final.to_csv(OUTPUT_FILE, index=False)
    print(f"\nDone. Saved {len(final)} rows to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
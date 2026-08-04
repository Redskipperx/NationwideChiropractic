"""
Enrich Texas chiropractor list with phone, website URL, and email.

How it works:
  1. Reads your CSV (columns: License No., Last Name, First Name, City, State, ...)
  2. For each person, searches Google Places API: "First Last chiropractor City, State"
  3. Grabs the phone number and website from the top result
  4. Visits the website (homepage + /contact page) and scrapes an email address
  5. Writes everything to an output CSV, saving progress as it goes
     (safe to stop and re-run — it skips rows already done)

Setup:
  pip install requests pandas beautifulsoup4

  Paste your Google API key below (needs "Places API (New)" enabled).

Usage:
  python enrich_chiropractors.py texas_chiropractors.csv
"""

import re
import sys
import time
import os

import pandas as pd
import requests
from bs4 import BeautifulSoup

# ============================================================
API_KEY = "AIzaSyCeilibkGeEI1TTwFCGMw5_I53E-9hs0JI"

# Test mode: only process this many rows. Set to None to run the full list.
LIMIT = None
# ============================================================

OUTPUT_FILE = "chiropractors_enriched.csv"
DELAY_SECONDS = 0.3          # pause between API calls (be polite / avoid rate limits)
REQUEST_TIMEOUT = 12         # seconds for website fetches

EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")
# junk emails often embedded in site templates
EMAIL_BLACKLIST = ("example.com", "sentry.io", "wixpress.com", "yourdomain",
                   ".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg")

HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}


def places_search(query: str):
    """Search Google Places (New) Text Search. Returns (phone, website, address) or Nones."""
    url = "https://places.googleapis.com/v1/places:searchText"
    headers = {
        "Content-Type": "application/json",
        "X-Goog-Api-Key": API_KEY,
        "X-Goog-FieldMask": "places.displayName,places.nationalPhoneNumber,places.websiteUri,places.formattedAddress",
    }
    body = {"textQuery": query, "maxResultCount": 1}
    try:
        r = requests.post(url, json=body, headers=headers, timeout=REQUEST_TIMEOUT)
        r.raise_for_status()
        places = r.json().get("places", [])
        if not places:
            return None, None, None
        p = places[0]
        return p.get("nationalPhoneNumber"), p.get("websiteUri"), p.get("formattedAddress")
    except requests.RequestException as e:
        print(f"    ! Places API error: {e}")
        return None, None, None


def extract_emails(html: str):
    found = []
    for email in EMAIL_RE.findall(html):
        low = email.lower()
        if any(bad in low for bad in EMAIL_BLACKLIST):
            continue
        if low not in found:
            found.append(low)
    return found


def scrape_email(website: str):
    """Try homepage, then common contact pages, for an email address."""
    if not website:
        return None
    base = website.rstrip("/")
    candidates = [base, base + "/contact", base + "/contact-us", base + "/about"]
    for url in candidates:
        try:
            r = requests.get(url, headers=HEADERS, timeout=REQUEST_TIMEOUT)
            if r.status_code != 200:
                continue
            # check mailto links first (most reliable)
            soup = BeautifulSoup(r.text, "html.parser")
            for a in soup.select('a[href^="mailto:"]'):
                addr = a["href"].split("mailto:")[1].split("?")[0].strip()
                if addr and EMAIL_RE.fullmatch(addr):
                    return addr.lower()
            emails = extract_emails(r.text)
            if emails:
                return emails[0]
        except requests.RequestException:
            continue
    return None


def find_col(df, keywords):
    """Find the first column whose name contains all the given keywords (case-insensitive)."""
    for col in df.columns:
        low = str(col).lower()
        if all(k in low for k in keywords):
            return col
    return None


def main():
    if API_KEY.startswith("PASTE_"):
        sys.exit("Please paste your API key into the API_KEY variable at the top of the script.")

    input_file = sys.argv[1] if len(sys.argv) > 1 else "texas_chiropractors.csv"
    if input_file.lower().endswith((".xlsx", ".xls")):
        df = pd.read_excel(input_file)
    else:
        df = pd.read_csv(input_file)

    # Clean up header names (Excel exports often have stray spaces)
    df.columns = [str(c).strip() for c in df.columns]
    print("Columns found in file:", list(df.columns))

    # Flexible column matching
    lic_col = find_col(df, ["license"])
    first_col = find_col(df, ["first"])
    last_col = find_col(df, ["last", "name"]) or find_col(df, ["last"])
    name_col = find_col(df, ["name"]) if not (first_col and last_col) else None
    city_col = find_col(df, ["city"])
    state_col = find_col(df, ["state"])

    if not (first_col and last_col) and not name_col:
        sys.exit("Could not find name columns in the file. Check the column list printed above.")
    if city_col is None:
        sys.exit("Could not find a city column in the file. Check the column list printed above.")

    if lic_col is None:
        print("No license column found — using row numbers as IDs instead.")

    if LIMIT is not None:
        df = df.head(LIMIT)
        print(f"TEST MODE: only processing the first {LIMIT} rows. Set LIMIT = None for the full run.")

    # Resume support: load prior output if it exists
    if os.path.exists(OUTPUT_FILE):
        done = pd.read_csv(OUTPUT_FILE)
        if "_row_id" in done.columns:
            done_keys = set(done["_row_id"].astype(str))
        else:
            done_keys = set()
        print(f"Resuming — {len(done_keys)} rows already processed.")
    else:
        done = pd.DataFrame()
        done_keys = set()

    results = []
    total = len(df)

    for i, row in df.iterrows():
        row_id = str(row[lic_col]) if lic_col else str(i)
        if row_id in done_keys:
            continue

        if first_col and last_col:
            first = str(row.get(first_col, "") or "").strip()
            last = str(row.get(last_col, "") or "").strip()
            full_name = f"{first} {last}".strip()
        else:
            raw = str(row.get(name_col, "") or "").strip()
            if "," in raw:
                # "Last, First" or "Last, Jr., First" -> split on the LAST comma
                last_part, first_part = raw.rsplit(",", 1)
                last_part = last_part.replace(",", "").strip()  # "Jaggy, Jr." -> "Jaggy Jr."
                full_name = f"{first_part.strip()} {last_part}"
            else:
                full_name = raw

        city = str(row.get(city_col, "") or "").strip()
        state = str(row.get(state_col, "") or "TX").strip() if state_col else "TX"

        query = f"{full_name} chiropractor {city}, {state}"
        print(f"[{i + 1}/{total}] {query}")

        phone, website, address = places_search(query)
        email = scrape_email(website) if website else None

        print(f"    phone: {phone or '-'} | url: {website or '-'} | email: {email or '-'}")
        print(f"    address: {address or '-'}")

        out_row = row.to_dict()
        out_row["_row_id"] = row_id
        out_row["Phone"] = phone
        out_row["Website"] = website
        out_row["Email"] = email
        out_row["Address"] = address
        results.append(out_row)

        # save progress every 10 rows
        if len(results) % 10 == 0:
            pd.concat([done, pd.DataFrame(results)], ignore_index=True).to_csv(OUTPUT_FILE, index=False)

        time.sleep(DELAY_SECONDS)

    final = pd.concat([done, pd.DataFrame(results)], ignore_index=True)
    final.to_csv(OUTPUT_FILE, index=False)
    print(f"\nDone. Saved {len(final)} rows to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
"""
Enrich the combined Arizona chiropractor list with:
  - Website (personal / practice URL)
  - Email  (scraped from the matched website's contact/about pages)
  - Business Name
  - Street address (if available)
  - City / State / Zip
  - Phone number

TEST MODE: LIMIT is set to 5 so you can confirm it works before running the
whole file. Set LIMIT = None to process every row.

Usage (Windows command prompt):
    pip install pandas openpyxl requests beautifulsoup4
    python AZChiro_Lookup.py Arizona_Chiropractors_Combined.xlsx

Output: Arizona_Chiropractors_Combined_enriched.xlsx
Progress auto-saves every 25 rows, so you can safely re-run to resume.

SECURITY: The key below is your own. Regenerate it in the Google Cloud console
after testing, and prefer setting it as an environment variable:
    set GOOGLE_API_KEY=your_key_here
"""

import os, re, sys, time, json
import pandas as pd
import requests
from bs4 import BeautifulSoup


def save_atomic(df, outfile, done, progress_file):
    """Write to a temp file then rename, so an interrupt can't corrupt outfile.
    Also records completed row indices to a small sidecar file for exact resume."""
    try:
        tmp = outfile + ".tmp.xlsx"
        df.to_excel(tmp, index=False, engine="openpyxl")
        os.replace(tmp, outfile)           # atomic on Windows
        with open(progress_file, "w") as f:
            json.dump(sorted(done), f)
        return True
    except PermissionError:
        print("  [!] Could not save - is the enriched .xlsx open in Excel? "
              "Close it; will retry at the next checkpoint.")
        return False
    except Exception as e:
        print(f"  [!] Save failed ({e}); will retry at the next checkpoint.")
        return False

# --- config -----------------------------------------------------------------
API_KEY = os.environ.get("GOOGLE_API_KEY", "AIzaSyCeilibkGeEI1TTwFCGMw5_I53E-9hs0JI")
LIMIT = None          # <-- test on 5 rows first. Set to None for the full file.
# ----------------------------------------------------------------------------

PLACES_URL = "https://places.googleapis.com/v1/places:searchText"
FIELD_MASK = ("places.displayName,places.formattedAddress,places.websiteUri,"
              "places.nationalPhoneNumber,places.addressComponents")
BOARD_ZIP = "85007"   # AZ Board of Chiropractic default address = treat as missing

EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")
JUNK_EMAIL = re.compile(r"(example\.|sentry|wixpress|\.png|\.jpg|\.gif|\.webp|"
                        r"schema\.org|godaddy|@2x|noreply|no-reply)", re.I)
CONTACT_PATHS = ["", "/contact", "/contact-us", "/about", "/about-us"]
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}


def is_board_default(row):
    street = str(row.get("Street") or "").strip()
    zipc = str(row.get("Zip") or "").strip()
    return (not street) and zipc.startswith(BOARD_ZIP)


def places_search(query):
    try:
        r = requests.post(
            PLACES_URL,
            headers={"Content-Type": "application/json",
                     "X-Goog-Api-Key": API_KEY,
                     "X-Goog-FieldMask": FIELD_MASK},
            json={"textQuery": query, "regionCode": "US"},
            timeout=20)
        if r.status_code != 200:
            return None, f"HTTP {r.status_code}: {r.text[:150]}"
        places = r.json().get("places", [])
        return (places[0] if places else None), None
    except Exception as e:
        return None, str(e)


def parse_components(place):
    out = {"street": "", "city": "", "state": "", "zip": ""}
    num, route, suite = "", "", ""
    for c in place.get("addressComponents", []):
        types = c.get("types", [])
        text = c.get("longText", "")
        if "street_number" in types: num = text
        elif "route" in types: route = text
        elif "subpremise" in types: suite = text
        elif "locality" in types: out["city"] = text
        elif "administrative_area_level_1" in types:
            out["state"] = c.get("shortText", text)
        elif "postal_code" in types: out["zip"] = text
    street = (num + " " + route).strip()
    if suite:
        street = (street + ", " + suite).strip(", ")
    out["street"] = street
    return out


def scrape_emails(website):
    """Visit the website's homepage + common contact pages and pull emails."""
    if not website:
        return ""
    found = []
    base = website.rstrip("/")
    for path in CONTACT_PATHS:
        try:
            r = requests.get(base + path, headers=HEADERS, timeout=12)
            if r.status_code != 200:
                continue
            soup = BeautifulSoup(r.text, "html.parser")
            for a in soup.select('a[href^="mailto:"]'):      # mailto links first
                found.append(a["href"].replace("mailto:", "").split("?")[0].strip())
            found.extend(EMAIL_RE.findall(soup.get_text(" ")))  # then page text
        except Exception:
            continue
        if found:
            break
        time.sleep(0.4)
    clean = []
    for e in found:
        e = e.strip().lower()
        if e and not JUNK_EMAIL.search(e) and e not in clean:
            clean.append(e)
    return "; ".join(clean[:3])


def main():
    if not API_KEY:
        sys.exit("No API key set.")
    infile = sys.argv[1] if len(sys.argv) > 1 else "Arizona_Chiropractors_Combined.xlsx"
    outfile = infile.replace(".xlsx", "_enriched.xlsx")

    progress_file = outfile.replace(".xlsx", ".progress.json")

    src = outfile if os.path.exists(outfile) else infile
    df = pd.read_excel(src, dtype=str).fillna("")
    if "Email" not in df.columns:
        df["Email"] = ""
    if "Website" not in df.columns:
        df["Website"] = ""

    # Build the set of rows already finished, so a resume skips them:
    done = set()
    if os.path.exists(progress_file):                 # exact record from prior runs
        try:
            with open(progress_file) as f:
                done |= set(json.load(f))
        except Exception:
            pass
    # Also mark rows as finished based on how far the last run got. Because rows
    # are processed strictly top-to-bottom, every row up to and including the last
    # row that has a Website was already attempted (whether it matched or not).
    # Marking that whole block done avoids needlessly retrying "no match" rows.
    web_idx = [int(i) for i in df.index[df["Website"].str.strip() != ""]]
    if web_idx:
        done |= set(range(0, max(web_idx) + 1))

    todo = [i for i in df.index if int(i) not in done]
    if LIMIT is not None:
        todo = todo[:LIMIT]
    print(f"{len(done)} row(s) already done. Processing {len(todo)} remaining"
          + (f" (TEST LIMIT={LIMIT})" if LIMIT else "") + "...\n")

    for n, i in enumerate(todo, 1):
        row = df.loc[i]
        board_default = is_board_default(row)
        biz = row["Business Name"].strip()
        city = "" if board_default else row["City"].strip()
        zipc = "" if board_default else row["Zip"].strip()

        if biz:
            query = f"{biz} {city} AZ {zipc}".strip()
        else:
            loc = f"{city} AZ" if city and not board_default else "Arizona"
            query = f"{row['Name']} chiropractor {loc}"

        place, err = places_search(query)
        status = ""
        if err:
            status = f"API error: {err}"
        elif not place:
            status = "no match"
        else:
            comp = parse_components(place)
            gname = place.get("displayName", {}).get("text", "")
            if not df.at[i, "Business Name"]:
                df.at[i, "Business Name"] = gname
            if not df.at[i, "Phone"]:
                df.at[i, "Phone"] = place.get("nationalPhoneNumber", "")
            if board_default or not df.at[i, "Street"]:
                df.at[i, "Street"] = comp["street"]
                df.at[i, "City"] = comp["city"] or df.at[i, "City"]
                df.at[i, "State"] = comp["state"] or df.at[i, "State"]
                df.at[i, "Zip"] = comp["zip"] or df.at[i, "Zip"]
            website = place.get("websiteUri", "")
            df.at[i, "Website"] = website
            if not df.at[i, "Email"]:
                df.at[i, "Email"] = scrape_emails(website)
            status = f"matched '{gname}'"

        done.add(int(i))
        print(f"[{n}/{len(todo)}] {row['Name']}: {status}")
        print(f"        url   : {df.at[i,'Website'] or '(none)'}")
        print(f"        email : {df.at[i,'Email'] or '(none)'}")
        if n % 25 == 0:
            save_atomic(df, outfile, done, progress_file)
        time.sleep(0.2)

    save_atomic(df, outfile, done, progress_file)
    print(f"\nDone. Saved to {outfile}")
    if LIMIT is not None:
        print("This was a test run. Set LIMIT = None in the script to process everything.")


if __name__ == "__main__":
    main()
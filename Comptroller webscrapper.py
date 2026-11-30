"""
Texas Comptroller HB 1103 (bond and tax-rate election) data collection, v3.

WHAT THIS SCRIPT DOES
---------------------
It collects Texas local bond and tax-rate election data in three layers and
builds an Excel workbook from it:

  Layer 1  csv      the Comptroller's official CSV download (stable, documented)
  Layer 2  list     the website's list feed: one row per record, each with a
                    unique bondId (needed to look up details)
  Layer 3  details  one request per bondId for ballot language, votes, tax
                    rates and VATRE rates (undocumented feed; slowest layer)
 
STEPS (run one at a time, in this order the first time)
-------------------------------------------------------
  csv      download the official CSV and save it with today's date
  list     collect every record + bondId from the list feed (~10 minutes)
  details  download detail records for the records that match your filters
  status   show how many detail records are saved / failed / remaining,
           and where failures cluster (useful numbers for a report)
  build    details + quality flags + CSV cross-check + change report + Excel
  all      csv + list + build

EXAMPLES
--------
  python comptroller_hb1103_v3.py csv
  python comptroller_hb1103_v3.py list
  python comptroller_hb1103_v3.py build --since 2025-01-01 --types ISD
  python comptroller_hb1103_v3.py build --since 2025-01-01 --types ISD --no-fetch
  python comptroller_hb1103_v3.py status --since 2025-01-01 --types ISD
  python comptroller_hb1103_v3.py build --types          (everything; very long)

OPTIONS
-------
  --since DATE      only elections on or after DATE, e.g. 2025-01-01
  --types A B ...   entity types to get details for (default ISD).
                    Use --types with no values for all types.
  --no-fetch        do not download anything; build the workbook from the
                    detail files already saved (fast, safe to run any time)
  --retry-failed    retry records that failed in the last 24 hours instead of
                    skipping them

HOW IT HANDLES PROBLEMS
-----------------------
  * Every detail record is saved the moment it downloads, so you can stop
    (Ctrl+C) and rerun at any time; saved records are never downloaded again.
  * Records that fail are remembered for 24 hours and skipped, so broken
    records do not slow every run. After 24 hours they are tried again.
  * After 10 failures in a row the script pauses 60 seconds. After 30 in a
    row it stops, because the Comptroller's detail service is probably down.
    Everything saved so far is kept, and the workbook is still written.
  * If you press Ctrl+C during a download, the script stops downloading and
    still writes the workbook from what is saved.

NOTES
-----
  * The CSV is an official download. The list and detail feeds are what the
    Comptroller's own web page uses. They are public but not a documented
    API, so they could change without notice.
  * Set CONTACT_EMAIL in your environment so the User-Agent identifies you.
      Windows PowerShell:  $env:CONTACT_EMAIL = "you@example.com"
      Mac / Linux:         export CONTACT_EMAIL=you@example.com
"""
import argparse
import hashlib
import json
import os
import re
import time
from datetime import date
from pathlib import Path

import pandas as pd
import requests

# --------------------------------------------------------------------------
# Settings
# --------------------------------------------------------------------------
# Where the data lives. The first two are the Comptroller feeds; the CSV is the
# official download linked on the HB 1103 page.
CSV_URL = "https://assets.comptroller.texas.gov/bradi/HB103DataExport.csv"
LIST_URL = "https://comptroller.texas.gov/data-search/bonds/"
DETAIL_URL = "https://comptroller.texas.gov/data-search/bonds/{bond_id}"

# Folders (created next to the script on first run):
#   snapshots/    dated copies of the CSV and the list, plus change-tracking state
#   raw/details/  one saved JSON file per bondId (the cache)
#   raw/failed/   one empty marker file per bondId that recently failed
#   output/       the Excel workbook, change logs and failure logs
DATA_DIR = Path("data")
RAW_DIR = DATA_DIR / "raw"
DETAIL_DIR = RAW_DIR / "details"
BAD_DIR = RAW_DIR / "failed"
SNAP_DIR = DATA_DIR / "snapshots"
OUT_DIR = DATA_DIR / "output"
for d in (RAW_DIR, DETAIL_DIR, BAD_DIR, SNAP_DIR, OUT_DIR):
    d.mkdir(parents=True, exist_ok=True)

# The User-Agent tells the Comptroller who is making the requests.
CONTACT = os.environ.get("CONTACT_EMAIL", "your-email@example.com")
HEADERS = {"User-Agent": f"Mozilla/5.0 (research script; contact: {CONTACT})"}

PAGE_SIZE = 25               # the list feed rejects larger pages (HTTP 400)
REQUEST_DELAY = 2.0          # seconds between requests; be gentle with a state site

BAD_RETRY_HOURS = 24         # skip a failed record for this long before retrying
PAUSE_AFTER_FAILS = 10       # pause after this many failures in a row...
PAUSE_SECONDS = 60           # ...for this many seconds
STOP_AFTER_FAILS = 30        # stop the run after this many in a row (service down)

TODAY = date.today().isoformat()


# --------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------
def get_with_retry(url, params=None, retries=5, timeout=60):
    """GET a URL and return the response, or None if it keeps failing.
    HTTP 500 gets only two quick tries (usually a broken record, not
    throttling). 429/502/503/504 mean 'slow down' and wait longer each try."""
    last = None
    for attempt in range(retries):
        try:
            r = requests.get(url, params=params, headers=HEADERS, timeout=timeout)
            if r.status_code == 200:
                return r
            last = f"HTTP {r.status_code}"
            if r.status_code == 500:
                if attempt >= 1:
                    break
                time.sleep(3)
                continue
            if r.status_code in (429, 502, 503, 504):
                time.sleep(min(2 ** (attempt + 2), 60))
                continue
            print(f"  {last} for {url}")
            return None
        except requests.RequestException as e:
            last = str(e)[:100]
            time.sleep(min(2 ** (attempt + 2), 60))
    print(f"  FAILED ({last}): {url}")
    return None


def normalize_name(s):
    """Standardize entity names so the same district matches across sources
    (e.g. 'Abilene Independent School District' -> 'ABILENE ISD')."""
    s = re.sub(r"\s+", " ", str(s)).strip().upper()
    s = re.sub(r"\bI S D\b", "ISD", s)
    for long, short in [
        ("CONSOLIDATED INDEPENDENT SCHOOL DISTRICT", "CISD"),
        ("INDEPENDENT SCHOOL DISTRICT", "ISD"),
        ("MUNICIPAL UTILITY DISTRICT", "MUD"),
        ("MUNICIPAL MANAGEMENT DISTRICT", "MMD"),
    ]:
        s = s.replace(long, short)
    return s


def row_hash(row):
    """Fingerprint of a row, used to detect changes between runs."""
    blob = json.dumps(row, sort_keys=True, default=str)
    return hashlib.sha1(blob.encode()).hexdigest()


def latest_snapshot(pattern):
    """Newest file in the snapshots folder matching a pattern, or None."""
    files = sorted(SNAP_DIR.glob(pattern))
    return files[-1] if files else None


# --------------------------------------------------------------------------
# Layer 1: official CSV
# --------------------------------------------------------------------------
def download_csv():
    """Download the official CSV and save it with today's date."""
    print("Downloading official CSV...")
    r = get_with_retry(CSV_URL)
    if r is None:
        print("  CSV download failed; keeping the previous copy.")
        return None
    path = SNAP_DIR / f"HB103DataExport_{TODAY}.csv"
    path.write_bytes(r.content)
    print(f"  saved {path} ({len(r.content) / 1e6:.1f} MB)")
    return path


def load_csv():
    """Read the newest saved CSV and add a standardized name column."""
    path = latest_snapshot("HB103DataExport_*.csv")
    if path is None:
        raise SystemExit("No CSV snapshot yet. Run the 'csv' step first.")
    df = pd.read_csv(path)
    df["ElectionDate"] = pd.to_datetime(df["ElectionDate"], errors="coerce")
    df["AuthorizedAmount"] = pd.to_numeric(df["AuthorizedAmount"], errors="coerce")
    df["name_norm"] = df["EntityName"].map(normalize_name)
    return df


# --------------------------------------------------------------------------
# Layer 2: list feed (gives us a bondId for every record)
# --------------------------------------------------------------------------
def fetch_list():
    """Page through the list feed (25 rows per page) and save every record,
    including its bondId, to a dated CSV."""
    print("Fetching list feed...")
    rows, page, total = [], 1, None
    while True:
        r = get_with_retry(LIST_URL, params={
            "page": page, "pageSize": PAGE_SIZE,
            "sortBy": "taxingUnitName", "sortOrder": "ASC",   # fixed order for stable paging
        })
        if r is None:
            print("  stopping early; partial list saved")
            break
        payload = r.json()
        batch = payload.get("data", [])
        total = payload.get("count", total)      # the feed reports its own total
        if not batch:
            break
        rows += batch
        print(f"  page {page}: {len(rows)}/{total}")
        if total and len(rows) >= total:
            break
        page += 1
        time.sleep(REQUEST_DELAY)

    df = pd.DataFrame(rows)
    if df.empty:
        raise SystemExit("List feed returned nothing.")
    df["dateElection"] = pd.to_datetime(df["dateElection"], errors="coerce")
    df["name_norm"] = df["taxingUnitName"].map(normalize_name)
    path = SNAP_DIR / f"hb1103_list_{TODAY}.csv"
    df.to_csv(path, index=False)
    print(f"  saved {path}")
    if total and len(df) != total:
        print(f"  WARNING: got {len(df)} rows but the feed reports {total}")
    return df


def load_list():
    """Read the newest saved list file."""
    path = latest_snapshot("hb1103_list_*.csv")
    if path is None:
        raise SystemExit("No list snapshot yet. Run the 'list' step first.")
    df = pd.read_csv(path)
    df["dateElection"] = pd.to_datetime(df["dateElection"], errors="coerce")
    df["name_norm"] = df["taxingUnitName"].map(normalize_name)   # re-apply current name rules
    return df


def select_targets(list_df, since, types):
    """Keep only the records you want details for (by date and entity type)."""
    t = list_df.copy()
    if types:
        t = t[t["taxingUnitType"].isin(types)]
    if since:
        t = t[t["dateElection"] >= pd.Timestamp(since)]
    return t


# --------------------------------------------------------------------------
# Layer 3: detail records (one request per bondId, saved to disk)
# --------------------------------------------------------------------------
def read_saved_detail(bond_id):
    """Return a record from the saved files, or None if it is not saved.
    A half-written file (from stopping at a bad moment) is deleted so the
    record gets downloaded again."""
    f = DETAIL_DIR / f"{bond_id}.json"
    if not f.exists():
        return None
    try:
        return json.loads(f.read_text())
    except json.JSONDecodeError:
        f.unlink()
        return None


def recently_failed(bond_id):
    """True if this record failed within the last BAD_RETRY_HOURS."""
    marker = BAD_DIR / bond_id
    return marker.exists() and (time.time() - marker.stat().st_mtime) < BAD_RETRY_HOURS * 3600


def download_detail(bond_id):
    """Request one detail record. On success, save it and clear any failure
    marker. On failure, leave a marker so it is skipped for a while."""
    r = get_with_retry(DETAIL_URL.format(bond_id=bond_id))
    time.sleep(REQUEST_DELAY)
    body = None
    if r is not None:
        try:
            body = r.json()
        except ValueError:
            body = None
    if not body or not body.get("success"):
        (BAD_DIR / bond_id).touch()
        return None
    data = body["data"]
    tmp = DETAIL_DIR / f"{bond_id}.tmp"
    tmp.write_text(json.dumps(data))
    tmp.replace(DETAIL_DIR / f"{bond_id}.json")      # write-then-rename: no half files
    (BAD_DIR / bond_id).unlink(missing_ok=True)
    return data


def parse_requested_amount(lang):
    """First dollar figure of $100,000 or more in the ballot text. Used for
    bond elections instead of authorizedAmount, which districts report
    inconsistently (blank on carried bonds, filled on defeated ones)."""
    nums = []
    for x in re.findall(r"\$\s?([\d,]+(?:\.\d+)?)", lang or ""):
        x = x.replace(",", "")
        if x.replace(".", "").isdigit():
            nums.append(float(x))
    big = [n for n in nums if n >= 100_000]
    return big[0] if big else None


def flatten_detail(d):
    """Turn one nested detail record into one flat row of columns."""
    be = d.get("bondElection") or {}
    lang = re.sub(r"\s+", " ", d.get("ballotLanguage") or "").strip()
    is_bond = (d.get("electionType") or "").lower().startswith("bond")
    vm = d.get("vatreNonMO") or d.get("vatreMO") or {}     # VATRE rate fields
    if not isinstance(vm, dict):
        vm = {}
    return {
        "bondId": d.get("bondId"),
        "ballotLanguage": lang or None,
        "taxIncreaseFlag": "TAX INCREASE" in lang.upper(),   # reflects wording only
        "requestedAmountFromBallot": parse_requested_amount(lang) if is_bond else None,
        "authorizedAmount": d.get("authorizedAmount"),        # as reported by the district
        "votesSupport": d.get("votesSupport"),
        "votesAgainst": d.get("votesAgainst"),
        "bondElectionResult": d.get("bondElectionResult"),
        "bondType": be.get("bondType"),
        "isTaxRateChange": be.get("iSTaxRateChange"),
        "taxRateIncreaseDescription": be.get("descriptionISTaxRateIncrease"),
        "projectedISTaxRate": be.get("projectedISFundTaxRate"),   # usually per election
        "estDebtService": be.get("estimateDollarAmountDebtService"),
        "vatreType": "Non-M&O" if d.get("vatreNonMO") else ("M&O" if d.get("vatreMO") else None),
        "vatreAdoptedRate": vm.get("taxingUnitsCurrentAdoptedRate"),
        "vatreVoterApprovalRate": vm.get("taxingUnitsVoterApprovalRate"),
        "vatreRateDifference": vm.get("differenceBetweenAdoptedVoterApprovalRate"),
        "vatrePrecedingYearRate": vm.get("precedingYearTaxRate"),
        "vatreDefeatedRate": vm.get("PropositiondefeatedTaxingUnitRate"),
        "bondStatus": d.get("bondStatus"),
        "lastUpdated": d.get("lastUpdateTimeStamp"),
    }


def fetch_details(since, types, fetch=True, retry_failed=False):
    """Get detail records for every record that matches the filters.
    Saved records load from disk. Missing records are downloaded (unless
    fetch is False), skipping ones that failed recently. Returns the list
    rows joined to their details; records with no detail have blank columns."""
    targets = select_targets(load_list(), since, types)
    n = len(targets)
    print(f"{n} records match the filters.")

    rows, missing = [], []
    downloaded = skipped_bad = 0
    consecutive = 0
    stopped = None

    try:
        for i, bid in enumerate(targets["bondId"], 1):
            d = read_saved_detail(bid)                       # 1. already saved?
            if d is None and fetch:
                if recently_failed(bid) and not retry_failed:
                    skipped_bad += 1                          # 2. failed recently: skip
                else:
                    d = download_detail(bid)                  # 3. ask the server
                    if d is None:
                        consecutive += 1
                        if consecutive >= STOP_AFTER_FAILS:
                            stopped = (f"{STOP_AFTER_FAILS} failures in a row: the "
                                       "Comptroller's detail service looks down. Rerun later.")
                            missing.append(bid)
                            break
                        if consecutive % PAUSE_AFTER_FAILS == 0:
                            print(f"  {consecutive} failures in a row; "
                                  f"pausing {PAUSE_SECONDS} seconds")
                            time.sleep(PAUSE_SECONDS)
                    else:
                        consecutive = 0
                        downloaded += 1
            if d:
                rows.append(flatten_detail(d))
            else:
                missing.append(bid)
            if i % 25 == 0:
                print(f"  {i}/{n}  (saved/loaded: {len(rows)}, missing: {len(missing)})")
    except KeyboardInterrupt:
        stopped = "Stopped by you (Ctrl+C). Everything downloaded so far is saved."

    if stopped:
        print(f"  {stopped}")
    if missing:
        (OUT_DIR / f"failed_{TODAY}.txt").write_text("\n".join(missing))
    print(f"  Done: {len(rows)} with details ({downloaded} newly downloaded), "
          f"{len(missing)} without, {skipped_bad} skipped (failed in the last "
          f"{BAD_RETRY_HOURS}h).")

    detail_part = pd.DataFrame(rows) if rows else pd.DataFrame(columns=["bondId"])
    return targets.merge(detail_part, on="bondId", how="left")


# --------------------------------------------------------------------------
# Status: how far along are we, and where do failures cluster?
# --------------------------------------------------------------------------
def status(since, types):
    """Print counts of saved / failed / remaining records and a failure table
    by election year and entity type. Does not download anything."""
    t = select_targets(load_list(), since, types).copy()
    t["saved"] = [(DETAIL_DIR / f"{b}.json").exists() for b in t["bondId"]]
    t["failed"] = [(not s) and (BAD_DIR / b).exists() for b, s in zip(t["bondId"], t["saved"])]
    t["year"] = t["dateElection"].dt.year
    n, saved, failed = len(t), int(t["saved"].sum()), int(t["failed"].sum())
    print(f"Records matching filters:  {n}")
    print(f"  Saved (have details):    {saved}")
    print(f"  Failed (marked bad):     {failed}")
    print(f"  Not yet tried:           {n - saved - failed}")
    tried = saved + failed
    if tried:
        print(f"  Failure rate among tried: {failed / tried:.1%}")
    tried_df = t[t["saved"] | t["failed"]]
    if not tried_df.empty:
        print("\nFailures by year and entity type (failed / tried):")
        g = tried_df.groupby(["year", "taxingUnitType"])["failed"].agg(["sum", "count"])
        g.columns = ["failed", "tried"]
        print(g.to_string())


# --------------------------------------------------------------------------
# Build: details + quality flags + CSV cross-check + change report + workbook
# --------------------------------------------------------------------------
def build(since, types, fetch=True, retry_failed=False):
    """Get details, flag records that need review, cross-check against the
    official CSV, report what changed since the last run, and write Excel."""
    df = fetch_details(since, types, fetch=fetch, retry_failed=retry_failed)
    df["authorizedAmount"] = pd.to_numeric(df["authorizedAmount"], errors="coerce")

    # ---- Quality flags (each flag_ column is TRUE when a row needs a look) ----
    is_bond = df["electionType"].str.startswith("Bond", na=False)
    res = df["bondElectionResult"]
    amt = df["authorizedAmount"]
    req = df["requestedAmountFromBallot"]
    df["flag_no_detail"] = df["ballotLanguage"].isna()                 # detail missing
    df["flag_missing_result"] = res.isna() & (df["dateElection"] < pd.Timestamp.today())
    df["flag_carried_no_amount"] = is_bond & res.eq("Carried") & amt.fillna(0).eq(0)
    df["flag_defeated_with_amount"] = is_bond & res.eq("Defeated") & amt.fillna(0).gt(0)
    df["flag_amount_vs_ballot"] = (                                    # reported amount != ballot text
        is_bond & amt.fillna(0).gt(0) & req.notna() & (amt != req))

    # ---- Cross-check against the official CSV ----
    csv_df = load_csv()
    csv_keys = set(zip(csv_df["name_norm"], csv_df["ElectionDate"].dt.date))
    df["in_official_csv"] = [
        (n, d.date()) in csv_keys if pd.notna(d) else False
        for n, d in zip(df["name_norm"], df["dateElection"])
    ]
    csv_amt = (csv_df.groupby(["name_norm", csv_df["ElectionDate"].dt.date])
               ["AuthorizedAmount"].sum().reset_index())
    csv_amt.columns = ["name_norm", "election_day", "csv_total_amount"]
    df["election_day"] = df["dateElection"].dt.date
    df = df.merge(csv_amt, on=["name_norm", "election_day"], how="left")

    # ---- What changed since the previous run? ----
    report_changes(df)

    # ---- Write the workbook (Details tab + Flags tab) ----
    out = OUT_DIR / f"hb1103_{TODAY}.xlsx"
    flag_cols = [c for c in df.columns if c.startswith("flag_")]
    flags_df = df[df[flag_cols].any(axis=1) | ~df["in_official_csv"]]

    def tidy(frame):
        frame = frame.drop(columns=["election_day"]).copy()
        frame["dateElection"] = frame["dateElection"].dt.date      # no 00:00:00
        return frame

    with pd.ExcelWriter(out) as xw:
        tidy(df).to_excel(xw, sheet_name="Details", index=False)
        tidy(flags_df).to_excel(xw, sheet_name="Flags", index=False)

    # Make it readable: widen columns to fit and freeze the header row.
    from openpyxl import load_workbook
    wb = load_workbook(out)
    for ws in wb.worksheets:
        for col in ws.columns:
            longest = max((len(str(c.value)) for c in col if c.value is not None), default=8)
            ws.column_dimensions[col[0].column_letter].width = min(longest + 2, 60)
        ws.freeze_panes = "A2"
    wb.save(out)

    print(f"Wrote {out}  ({len(df)} rows, {len(flags_df)} flagged)")
    return df


def report_changes(df):
    """Compare today's rows with the last saved run (by bondId and a
    fingerprint of each row) and print how many are new, changed, removed.
    The first run only saves a baseline. A second run on the same day
    overwrites that day's baseline."""
    snap_today = SNAP_DIR / f"state_{TODAY}.json"
    prev_path = None
    for p in sorted(SNAP_DIR.glob("state_*.json")):
        if p != snap_today:
            prev_path = p
    current = {
        row["bondId"]: row_hash(row)
        for row in df.drop(columns=["election_day"], errors="ignore")
                     .astype(str).to_dict("records")
    }
    snap_today.write_text(json.dumps(current))

    if prev_path is None:
        print("First run: no previous snapshot to compare against.")
        return
    prev = json.loads(prev_path.read_text())
    new = [k for k in current if k not in prev]
    gone = [k for k in prev if k not in current]
    changed = [k for k in current if k in prev and current[k] != prev[k]]
    print(f"Changes since {prev_path.stem}: "
          f"{len(new)} new, {len(changed)} changed, {len(gone)} removed")
    log = {"new": new, "changed": changed, "removed": gone}
    (OUT_DIR / f"changes_{TODAY}.json").write_text(json.dumps(log, indent=2))


# --------------------------------------------------------------------------
# Command line
# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("step", choices=["csv", "list", "details", "status", "build", "all"])
    ap.add_argument("--since", default=None,
                    help="only elections on/after this date, e.g. 2025-01-01")
    ap.add_argument("--types", nargs="*", default=["ISD"],
                    help="entity types to fetch details for (default: ISD). "
                         "Use '--types' with no values for all types.")
    ap.add_argument("--no-fetch", action="store_true",
                    help="do not download; use only detail files already saved")
    ap.add_argument("--retry-failed", action="store_true",
                    help="retry records that failed in the last 24 hours")
    args = ap.parse_args()
    fetch = not args.no_fetch

    if args.step == "csv":
        download_csv()
    elif args.step == "list":
        fetch_list()
    elif args.step == "details":
        fetch_details(args.since, args.types, fetch=fetch, retry_failed=args.retry_failed)
    elif args.step == "status":
        status(args.since, args.types)
    elif args.step == "build":
        build(args.since, args.types, fetch=fetch, retry_failed=args.retry_failed)
    elif args.step == "all":
        download_csv()
        fetch_list()
        build(args.since, args.types, fetch=fetch, retry_failed=args.retry_failed)


if __name__ == "__main__":
    main()

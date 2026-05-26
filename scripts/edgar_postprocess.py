"""
Post-process the Ford ABS-EE download
======================================
1. Rename + reorganize CSVs (and raw XMLs) into per-deal subfolders with
   clean names that identify the deal and the reporting-period-end date.
2. Retry the failed downloads from filings_index.csv.
3. Pull the 424B5 prospectus for each unique CIK (one per deal).
4. Rewrite filings_index.csv with new names + retry results.

Modes:
    python edgar_postprocess.py rename
    python edgar_postprocess.py retry
    python edgar_postprocess.py 424b5
    python edgar_postprocess.py all     (default)
"""
import csv
import re
import sys
import time
import json
import shutil
import xml.etree.ElementTree as ET
from pathlib import Path
from collections import defaultdict

import requests

BASE = Path(__file__).resolve().parent
OUT = BASE / "edgar_abs_ee"
RAW = OUT / "raw_ex102"
TAPES = OUT / "loan_tapes"
BY_DEAL = OUT / "by_deal"          # new tidy layout
PROSPECTUS = OUT / "prospectuses"  # 424B5s land here per deal
BY_DEAL.mkdir(exist_ok=True)
PROSPECTUS.mkdir(exist_ok=True)

INDEX_CSV = OUT / "filings_index.csv"
ENUM_JSON = BASE / "EDGAR_Auto_CIKs.json"

HEADERS = {
    "User-Agent": "Whitehall Partners research@whitehallpartners.com",
    "Accept-Encoding": "gzip, deflate",
}
SLEEP = 0.15
SUBS = "https://data.sec.gov/submissions/CIK{}.json"
ARCHIVES = "https://www.sec.gov/Archives/edgar/data/{cik}/{acc_path}"
INDEX_JSON = ARCHIVES + "/index.json"

session = requests.Session()
session.headers.update(HEADERS)


def http_get(url, retries=3, sleep=SLEEP, backoff=2.0):
    last = None
    for i in range(retries):
        try:
            time.sleep(sleep)
            r = session.get(url, timeout=180)
            r.raise_for_status()
            return r
        except Exception as e:
            last = e
            sleep *= backoff
    raise last


# ─── helpers ─────────────────────────────────────────────────────────────────
def acc_path(acc: str) -> str:
    return acc.replace("-", "")


def deal_label(entity: str) -> str:
    """Map EDGAR entity name -> short deal label like 'FCAOT_2022-A'."""
    e = entity or ""
    el = e.lower()
    m = re.search(r"(20\d{2}-[A-Z]+)\b", e)
    series = m.group(1) if m else None
    if "auto owner trust" in el and series:
        return f"FCAOT_{series}"
    if "auto lease trust" in el and series:
        return f"FCALT_{series}"
    if "auto lease two" in el:
        return "FCALT_LegacyDepositor"
    # Fallback: compact entity name
    safe = re.sub(r"[^A-Za-z0-9_]+", "_", e).strip("_")
    return safe[:48] or "UNKNOWN"


def reformat_date(s: str) -> str:
    """MM-DD-YYYY -> YYYY-MM-DD, leave alone if already YYYY-MM-DD."""
    if not s:
        return ""
    s = s.strip()
    m = re.match(r"^(\d{2})-(\d{2})-(\d{4})$", s)
    if m:
        return f"{m.group(3)}-{m.group(1)}-{m.group(2)}"
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})$", s)
    if m:
        return s
    return s.replace("/", "-")


def read_period_end(csv_path: Path) -> str:
    """Read reportingPeriodEndDate from the first data row of a tape CSV."""
    try:
        with open(csv_path, "r", encoding="utf-8", newline="") as f:
            r = csv.DictReader(f)
            row = next(r)
            return reformat_date(row.get("reportingPeriodEndDate", "")
                                  or row.get("_filing_date", ""))
    except Exception:
        return ""


def load_index() -> list[dict]:
    with open(INDEX_CSV, "r", encoding="utf-8", newline="") as f:
        return list(csv.DictReader(f))


def save_index(rows: list[dict]):
    keys = []
    for r in rows:
        for k in r:
            if k not in keys:
                keys.append(k)
    with open(INDEX_CSV, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=keys)
        w.writeheader()
        for r in rows:
            w.writerow(r)


def cik_to_entity_map() -> dict:
    enum = json.loads(ENUM_JSON.read_text())
    return {t["cik"]: t["entity"] for t in enum["us_auto_trusts"]}


# ─── 1. rename + reorganize ─────────────────────────────────────────────────
def cmd_rename():
    rows = load_index()
    cik2entity = cik_to_entity_map()
    moved = skipped = 0

    for r in rows:
        if r["status"] != "ok":
            continue
        cik = r["cik"]
        entity = cik2entity.get(cik, f"CIK{cik}")
        label = deal_label(entity)

        # Locate the original CSV
        legacy_csv = TAPES / f"{cik}_{r['filing_date']}_{r['accession'].replace('-','')[-12:]}.csv"
        if not legacy_csv.exists():
            # Already renamed?
            new_name_in_index = r.get("csv_path", "")
            if new_name_in_index and (BASE / new_name_in_index).exists():
                skipped += 1
                continue
            print(f"  missing: {legacy_csv.name}")
            skipped += 1
            continue

        period = read_period_end(legacy_csv) or r["filing_date"]
        new_name = f"Ford_{label}_{period}.csv"

        deal_dir = BY_DEAL / label
        deal_dir.mkdir(exist_ok=True)
        new_path = deal_dir / new_name

        # Disambiguate by appending accession suffix when target already exists
        # (depositor LLCs can produce multiple filings with the same period).
        if new_path.exists():
            acc12 = r["accession"].replace("-", "")[-12:]
            new_name = f"Ford_{label}_{period}_{acc12}.csv"
            new_path = deal_dir / new_name

        if new_path.exists():
            skipped += 1
        else:
            shutil.move(str(legacy_csv), new_path)
            moved += 1

        r["csv_path"] = str(new_path.relative_to(BASE)).replace("\\", "/")
        r["deal_label"] = label
        r["reporting_period_end"] = period

        # Also rename the raw XML for parallel tidiness (kept locally, not pushed)
        legacy_xml = RAW / f"{cik}_{r['filing_date']}_{r['accession'].replace('-','')[-12:]}.xml"
        if legacy_xml.exists():
            xml_new = RAW / f"Ford_{label}_{period}.xml"
            if not xml_new.exists():
                shutil.move(str(legacy_xml), xml_new)
                r["xml_path"] = str(xml_new.relative_to(BASE)).replace("\\", "/")

    save_index(rows)
    print(f"\nRenamed: {moved}   skipped/already-renamed: {skipped}")


# ─── 2. retry failed downloads ───────────────────────────────────────────────
def find_ex102_in_filing(cik: str, accession: str) -> str | None:
    url = INDEX_JSON.format(cik=cik.lstrip("0"), acc_path=acc_path(accession))
    try:
        idx = http_get(url).json()
    except Exception:
        return None
    candidates = []
    for doc in idx.get("directory", {}).get("item", []):
        name = doc.get("name", "")
        nl = name.lower()
        try:
            size = int(doc.get("size") or 0)
        except Exception:
            size = 0
        if not nl.endswith(".xml"):
            continue
        if "index" in nl or "schema" in nl or nl.startswith("abs-ee"):
            continue
        candidates.append((size, name))
    if not candidates:
        return None
    candidates.sort(reverse=True)
    return candidates[0][1]


def parse_ex102_xml(content: bytes) -> tuple[list[str], list[dict]]:
    try:
        root = ET.fromstring(content)
    except ET.ParseError:
        text = content.decode("utf-8", errors="replace").lstrip("﻿")
        i = text.find("<")
        if i < 0:
            return [], []
        root = ET.fromstring(text[i:])
    ns_m = re.match(r"\{(.+?)\}", root.tag)
    ns = f"{{{ns_m.group(1)}}}" if ns_m else ""

    def strip(tag: str) -> str:
        return tag.replace(ns, "")

    rows = []
    # Auto LOAN schema wraps each record in <assets> (plural).
    # Auto LEASE schema wraps each record in <asset> (singular).
    for rname in ["assets", "asset", "Assets", "Asset", "ASSETS", "ASSET"]:
        elements = root.findall(f".//{ns}{rname}")
        if elements:
            for elem in elements:
                row = {}
                for desc in elem.iter():
                    if list(desc):
                        continue
                    key = strip(desc.tag)
                    if key.lower() == rname.lower():
                        continue
                    row[key] = (desc.text or "").strip()
                if row:
                    rows.append(row)
            if rows:
                break
    # Fallback: flatten direct children of root (handles schemas we haven't seen)
    if not rows:
        for child in root:
            row = {}
            for desc in child.iter():
                if list(desc):
                    continue
                key = strip(desc.tag)
                row[key] = (desc.text or "").strip()
            if len(row) > 2:
                rows.append(row)
    headers = []
    seen = set()
    for r in rows:
        for k in r:
            if k not in seen:
                seen.add(k)
                headers.append(k)
    return headers, rows


def cmd_retry():
    rows = load_index()
    cik2entity = cik_to_entity_map()
    retries = [r for r in rows if r["status"] != "ok"]
    print(f"Retrying {len(retries)} failed downloads...\n")

    fixed = 0
    for r in retries:
        cik = r["cik"]
        acc = r["accession"]
        fdate = r["filing_date"]
        entity = cik2entity.get(cik, "")
        label = deal_label(entity)
        ex102 = r.get("ex102_file") or find_ex102_in_filing(cik, acc)
        if not ex102:
            print(f"  {cik} {fdate} {acc}  no EX-102 found")
            continue
        url = f"{ARCHIVES.format(cik=cik.lstrip('0'), acc_path=acc_path(acc))}/{ex102}"
        try:
            resp = http_get(url, retries=4, sleep=0.3, backoff=2.5)
            content = resp.content
        except Exception as e:
            print(f"  {cik} {fdate}  retry FAILED: {type(e).__name__}: {str(e)[:80]}")
            continue

        headers, data_rows = parse_ex102_xml(content)
        if not data_rows:
            print(f"  {cik} {fdate}  retry parsed 0 rows")
            r["status"] = "no_rows"
            continue

        # Determine reporting period from first row, fall back to filing date
        period_raw = data_rows[0].get("reportingPeriodEndDate", "") if data_rows else ""
        period = reformat_date(period_raw) or fdate
        new_name = f"Ford_{label}_{period}.csv"
        deal_dir = BY_DEAL / label
        deal_dir.mkdir(exist_ok=True)
        csv_path = deal_dir / new_name

        with open(csv_path, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=["_cik", "_filing_date", "_accession"] + headers)
            w.writeheader()
            for row in data_rows:
                row["_cik"] = cik
                row["_filing_date"] = fdate
                row["_accession"] = acc
                w.writerow(row)

        # Save raw XML alongside the others (not pushed to git)
        xml_path = RAW / f"Ford_{label}_{period}.xml"
        xml_path.write_bytes(content)

        r["status"] = "ok"
        r["rows"] = len(data_rows)
        r["cols"] = len(headers)
        r["csv_path"] = str(csv_path.relative_to(BASE)).replace("\\", "/")
        r["xml_path"] = str(xml_path.relative_to(BASE)).replace("\\", "/")
        r["deal_label"] = label
        r["reporting_period_end"] = period
        fixed += 1
        print(f"  {cik} {fdate}  retry OK -> {len(data_rows):,} rows  ({new_name})")

    save_index(rows)
    print(f"\nRetry summary: {fixed}/{len(retries)} succeeded")


# ─── 3. download 424B5 prospectuses ──────────────────────────────────────────
def list_prospectus_filings(cik: str) -> list[dict]:
    """Return all prospectus-supplement filings (424B*, 424H) for a CIK."""
    cik_padded = cik.lstrip("0").zfill(10)
    sub = http_get(SUBS.format(cik_padded)).json()
    out = []

    def collect(block):
        forms = block.get("form", [])
        dates = block.get("filingDate", [])
        accs = block.get("accessionNumber", [])
        primary = block.get("primaryDocument", [])
        descs = block.get("primaryDocDescription", [])
        for f, d, a, p, desc in zip(forms, dates, accs, primary, descs):
            if f.startswith("424B") or f == "424H":
                out.append({"form": f, "accession": a, "filing_date": d,
                            "primary_doc": p, "description": desc})

    collect(sub["filings"]["recent"])
    for extra in sub["filings"].get("files", []):
        try:
            ex = http_get(f"https://data.sec.gov/submissions/{extra['name']}").json()
            collect(ex)
        except Exception:
            pass
    out.sort(key=lambda x: x["filing_date"])
    return out


def cmd_424b5():
    """User asked for '424b5s' but recent Ford trusts file under Rule 424(b)(2)
    rather than 424(b)(5); we pull any 424B* and 424H from each trust CIK.
    """
    cik2entity = cik_to_entity_map()
    rows = load_index()
    ciks_in_run = sorted({r["cik"] for r in rows})

    print(f"Pulling prospectus supplements (424B*/424H) for {len(ciks_in_run)} Ford CIKs...\n")
    pulled = 0
    log = []
    for cik in ciks_in_run:
        entity = cik2entity.get(cik, "")
        label = deal_label(entity)
        try:
            filings = list_prospectus_filings(cik)
        except Exception as e:
            print(f"  {label:<22}  submissions fetch failed: {e}")
            continue
        if not filings:
            print(f"  {label:<22}  no 424B*/424H found")
            continue
        deal_dir = BY_DEAL / label
        deal_dir.mkdir(exist_ok=True)
        for fl in filings:
            doc = fl["primary_doc"]
            ext = Path(doc).suffix.lower() or ".htm"
            target = deal_dir / f"Ford_{label}_{fl['form']}_{fl['filing_date']}{ext}"
            if target.exists():
                continue
            url = f"{ARCHIVES.format(cik=cik.lstrip('0'), acc_path=acc_path(fl['accession']))}/{doc}"
            try:
                resp = http_get(url)
                target.write_bytes(resp.content)
                pulled += 1
                kb = len(resp.content) / 1024
                print(f"  {label:<22}  {fl['filing_date']}  {fl['form']:<8}  "
                      f"-> {target.name}  ({kb:.0f} KB)")
                log.append({
                    "trust_cik": cik, "label": label, "form": fl["form"],
                    "filing_date": fl["filing_date"], "accession": fl["accession"],
                    "primary_doc": doc, "saved_as": target.name,
                    "bytes": len(resp.content),
                })
            except Exception as e:
                print(f"  {label:<22}  {fl['filing_date']}  download failed: {e}")

    if log:
        log_path = OUT / "prospectus_index.csv"
        with open(log_path, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=list(log[0].keys()))
            w.writeheader()
            w.writerows(log)
        print(f"\nSaved {log_path.name}  ({len(log)} prospectus rows, {pulled} new downloads)")


# ─── main ───────────────────────────────────────────────────────────────────
def run(mode: str):
    if mode == "rename":
        cmd_rename()
    elif mode == "retry":
        cmd_retry()
    elif mode == "424b5":
        cmd_424b5()
    elif mode == "all":
        print("=" * 70)
        print("STEP 1/3 - rename + reorganize into per-deal subfolders")
        print("=" * 70)
        cmd_rename()
        print()
        print("=" * 70)
        print("STEP 2/3 - retry failed downloads")
        print("=" * 70)
        cmd_retry()
        print()
        print("=" * 70)
        print("STEP 3/3 - download 424B5 prospectuses")
        print("=" * 70)
        cmd_424b5()
    else:
        print(__doc__)


if __name__ == "__main__":
    run(sys.argv[1] if len(sys.argv) > 1 else "all")

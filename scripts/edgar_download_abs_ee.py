"""
EDGAR ABS-EE Downloader + EX-102 Extractor  -  Step 2 of the pipeline
======================================================================
For each US auto trust CIK in EDGAR_Auto_CIKs.json, fetch every ABS-EE
accession, download the EX-102 asset-data XML, parse to a per-period CSV.

Modes:
  python edgar_download_abs_ee.py test          one CIK / latest filing only
  python edgar_download_abs_ee.py cik=1946472   one specific CIK, all filings
  python edgar_download_abs_ee.py full          all 334 CIKs (long-running)
  python edgar_download_abs_ee.py sponsor=Ford  all Ford trusts

Output layout:
    edgar_abs_ee/
        filings_index.csv                    master CIK / accession / EX-102 file
        loan_tapes/<cik>_<date>_<acc>.csv    one CSV per filing period
        raw_ex102/<cik>_<date>_<acc>.xml     preserved raw XML
"""
import sys
import time
import json
import re
import csv
import xml.etree.ElementTree as ET
from pathlib import Path
from collections import defaultdict

import requests

HEADERS = {
    "User-Agent": "Whitehall Partners research@whitehallpartners.com",
    "Accept-Encoding": "gzip, deflate",
}
SLEEP = 0.15
SUBS = "https://data.sec.gov/submissions/CIK{}.json"
ARCHIVES = "https://www.sec.gov/Archives/edgar/data/{cik}/{acc_path}"
INDEX_JSON = ARCHIVES + "/index.json"  # filing-level document list

BASE = Path(__file__).resolve().parent        # script's own folder
OUT = BASE / "edgar_abs_ee"
OUT.mkdir(exist_ok=True)
(OUT / "loan_tapes").mkdir(exist_ok=True)
(OUT / "raw_ex102").mkdir(exist_ok=True)

s = requests.Session()
s.headers.update(HEADERS)


def http_get(url, **kw):
    time.sleep(SLEEP)
    r = s.get(url, timeout=120, **kw)
    r.raise_for_status()
    return r


def acc_path(acc: str) -> str:
    return acc.replace("-", "")


def list_abs_ee_filings(cik: str) -> list:
    """Return list of dicts: {accession, filing_date, primary_doc}."""
    cik_padded = cik.lstrip("0").zfill(10)
    sub = http_get(SUBS.format(cik_padded)).json()
    out = []

    def collect(block):
        forms = block.get("form", [])
        dates = block.get("filingDate", [])
        accs = block.get("accessionNumber", [])
        primary = block.get("primaryDocument", [])
        for f, d, a, p in zip(forms, dates, accs, primary):
            if f == "ABS-EE":
                out.append({"accession": a, "filing_date": d, "primary_doc": p})

    collect(sub["filings"]["recent"])
    for extra in sub["filings"].get("files", []):
        ex = http_get(f"https://data.sec.gov/submissions/{extra['name']}").json()
        collect(ex)
    out.sort(key=lambda x: x["filing_date"], reverse=True)
    return out


def find_ex102(cik: str, accession: str) -> str | None:
    """Return filename of EX-102 (the asset-data XML).

    The index.json's 'type' field is unusable (returns 'text.gif' for every
    item).  EX-102 is reliably the largest non-index XML in the filing - the
    loan tape is 1-100+ MB while the EX-103 / schema / form-wrapper XMLs are
    tiny.
    """
    cik_num = cik.lstrip("0")
    url = INDEX_JSON.format(cik=cik_num, acc_path=acc_path(accession))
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
    """Parse Reg AB II EX-102 asset-data XML to (headers, rows)."""
    try:
        root = ET.fromstring(content)
    except ET.ParseError:
        # Strip BOM / leading junk
        text = content.decode("utf-8", errors="replace").lstrip("﻿")
        i = text.find("<")
        if i < 0:
            return [], []
        root = ET.fromstring(text[i:])

    # Strip namespace prefix
    ns_m = re.match(r"\{(.+?)\}", root.tag)
    ns = f"{{{ns_m.group(1)}}}" if ns_m else ""

    def strip(tag: str) -> str:
        return tag.replace(ns, "")

    # Reg AB II EX-102 root: <assetData>, with <asset> children
    # Each <asset> contains many leaf <fieldName>value</fieldName> elements.
    record_tags = ["asset", "Asset", "ASSET", "AssetData", "assetRecord"]
    rows = []
    for rname in record_tags:
        elements = root.findall(f".//{ns}{rname}")
        if elements and rname.lower() == "asset":
            for elem in elements:
                row = {}
                for desc in elem.iter():
                    if list(desc):
                        continue  # not a leaf
                    key = strip(desc.tag)
                    if key == "asset":
                        continue
                    row[key] = (desc.text or "").strip()
                if row:
                    rows.append(row)
            break
    # Fallback: flatten children of root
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

    # Build ordered header preserving first-seen field order
    headers = []
    seen = set()
    for r in rows:
        for k in r:
            if k not in seen:
                seen.add(k)
                headers.append(k)
    return headers, rows


def download_one(cik: str, acc: str, fdate: str, ex102_name: str) -> dict:
    cik_num = cik.lstrip("0")
    url = f"{ARCHIVES.format(cik=cik_num, acc_path=acc_path(acc))}/{ex102_name}"
    short_acc = acc.replace("-", "")[-12:]
    stem = f"{cik}_{fdate}_{short_acc}"

    try:
        r = http_get(url)
    except Exception as e:
        return {"status": "download_failed", "error": str(e), "url": url}

    raw_path = OUT / "raw_ex102" / f"{stem}.xml"
    raw_path.write_bytes(r.content)

    headers, rows = parse_ex102_xml(r.content)
    if not rows:
        return {"status": "no_rows", "raw": str(raw_path), "url": url}

    csv_path = OUT / "loan_tapes" / f"{stem}.csv"
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["_cik", "_filing_date", "_accession"] + headers)
        w.writeheader()
        for row in rows:
            row["_cik"] = cik
            row["_filing_date"] = fdate
            row["_accession"] = acc
            w.writerow(row)

    return {
        "status": "ok", "raw": str(raw_path), "csv": str(csv_path),
        "rows": len(rows), "cols": len(headers), "url": url,
    }


def run(mode: str):
    # Load enumeration
    enum = json.loads((BASE / "EDGAR_Auto_CIKs.json").read_text())
    all_trusts = enum["us_auto_trusts"]

    # Select target CIKs
    if mode == "test":
        # Pick one Ford CIK with recent filings - useful sanity check
        ford = [t for t in all_trusts if t["sponsor"] == "Ford"
                and t["filings"] >= 8]
        ford.sort(key=lambda t: t["last"], reverse=True)
        targets = ford[:1]
        only_latest = True
    elif mode.startswith("cik="):
        c = mode.split("=", 1)[1].lstrip("0") or "0"
        targets = [t for t in all_trusts if t["cik"] == c]
        only_latest = False
    elif mode.startswith("sponsor="):
        sp = mode.split("=", 1)[1]
        targets = [t for t in all_trusts if t["sponsor"].lower() == sp.lower()]
        only_latest = False
    else:  # full
        targets = all_trusts
        only_latest = False

    print(f"Mode: {mode}    targets: {len(targets)} CIKs")
    if not targets:
        print("No CIKs match the selector.")
        return

    index_rows = []
    for i, t in enumerate(targets, 1):
        cik = t["cik"]
        print(f"\n[{i}/{len(targets)}] CIK {cik}   {t['entity']}")
        try:
            filings = list_abs_ee_filings(cik)
        except Exception as e:
            print(f"   submissions fetch failed: {e}")
            continue
        if only_latest:
            filings = filings[:1]
        print(f"   {len(filings)} ABS-EE filings to process")

        for j, fl in enumerate(filings, 1):
            acc = fl["accession"]
            fdate = fl["filing_date"]
            ex102 = find_ex102(cik, acc)
            if not ex102:
                print(f"   [{j}] {fdate}  {acc}  -> EX-102 not found in filing index")
                index_rows.append({"cik": cik, "accession": acc, "filing_date": fdate,
                                   "status": "no_ex102", "ex102_file": "", "rows": 0})
                continue
            res = download_one(cik, acc, fdate, ex102)
            tag = res.get("status")
            rows = res.get("rows", 0)
            print(f"   [{j}] {fdate}  {acc}  {ex102}  -> {tag}  {rows:,} rows")
            index_rows.append({"cik": cik, "accession": acc, "filing_date": fdate,
                               "status": tag, "ex102_file": ex102,
                               "rows": rows, "cols": res.get("cols", 0)})

    # Master index
    idx_path = OUT / "filings_index.csv"
    if index_rows:
        with open(idx_path, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=list(index_rows[0].keys()))
            w.writeheader()
            w.writerows(index_rows)
        print(f"\nSaved master index: {idx_path}  ({len(index_rows)} filings)")

    # Summary
    by_status = defaultdict(int)
    total_rows = 0
    for r in index_rows:
        by_status[r["status"]] += 1
        total_rows += r.get("rows", 0)
    print(f"\nStatus summary: {dict(by_status)}")
    print(f"Total loan-level records extracted: {total_rows:,}")


if __name__ == "__main__":
    mode = sys.argv[1] if len(sys.argv) > 1 else "test"
    run(mode)

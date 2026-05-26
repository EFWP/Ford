"""
EDGAR ABS-EE Enumeration  -  Step 1 of the loan-level pipeline extension
=========================================================================
Bulk-enumerates every active ABS-EE filer on SEC EDGAR using the quarterly
master form.idx files (covers the last ~7 months by default), classifies
each filer against the US auto sponsor map, and emits a clean target list.

This bulk-index approach replaces per-sponsor full-text search because:
  - Bloomberg issuer names in AUTOList.xlsx are truncated to 30 chars
  - EDGAR registrant names embed deal year/series (e.g. "Toyota Auto
    Receivables 2024-A Owner Trust"), so exact-phrase matching fails for
    most sponsors. The form.idx route is direct and complete.

Also verifies CIK 0001821685 (World Omni Select Auto Trust 2020-A) - the
deal the existing pipeline was built around - to confirm ABS-EE filings
exist that edgar_10d_downloader.py (form=='10-D' filter) silently skips.

Outputs:
    EDGAR_Auto_CIKs.xlsx           Human-review workbook
    EDGAR_Auto_CIKs.json           Machine-readable feed for step 2
"""
import json
import re
import time
from collections import Counter, defaultdict
from pathlib import Path

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

BASE = Path(__file__).resolve().parent  # so outputs land next to the script
HEADERS = {
    "User-Agent": "Whitehall Partners research@whitehallpartners.com",
    "Accept-Encoding": "gzip, deflate",
}
SLEEP = 0.15
SUBS = "https://data.sec.gov/submissions/CIK{}.json"
IDX = "https://www.sec.gov/Archives/edgar/full-index/{year}/QTR{q}/form.idx"

# Cover last ~14 months (today is 2026-Q2) so even quarterly-filing trusts appear
QUARTERS = [(2026, 2), (2026, 1), (2025, 4), (2025, 3)]

s = requests.Session()
s.headers.update(HEADERS)


def http_get(url, **kw):
    time.sleep(SLEEP)
    r = s.get(url, timeout=60, **kw)
    r.raise_for_status()
    return r


# Mapping: lowercased substring of EDGAR entity name  ->  (sponsor, product)
US_AUTO = [
    ('ford credit auto owner', 'Ford', 'auto loan'),
    ('ford credit auto lease', 'Ford', 'auto lease'),
    ('ford credit floorplan', 'Ford', 'floorplan'),
    ('toyota auto receivables', 'Toyota', 'auto loan'),
    ('toyota auto finance receivables', 'Toyota', 'auto loan'),  # depositor LLC
    ('toyota lease owner', 'Toyota', 'auto lease'),
    ('toyota auto loan extended', 'Toyota', 'auto loan'),
    ('honda auto receivables', 'Honda', 'auto loan'),
    ('american honda receivables', 'Honda', 'auto loan'),
    ('honda auto lease', 'Honda', 'auto lease'),
    ('nissan auto receivables', 'Nissan', 'auto loan'),
    ('nissan auto lease', 'Nissan', 'auto lease'),
    ('nissan auto leasing', 'Nissan', 'auto lease'),  # depositor LLC II
    ('hyundai auto receivables', 'Hyundai', 'auto loan'),
    ('hyundai auto lease', 'Hyundai', 'auto lease'),
    ('gm financial securitized', 'GM Financial', 'auto loan'),
    ('gm financial automobile leasing', 'GM Financial', 'auto lease'),
    ('gm financial consumer', 'GM Financial', 'auto loan'),
    ('americredit automobile', 'GM Financial (AmeriCredit)', 'auto loan'),
    ('mercedes-benz auto receivables', 'Mercedes-Benz', 'auto loan'),
    ('mercedes-benz auto lease', 'Mercedes-Benz', 'auto lease'),
    ('bmw vehicle owner', 'BMW', 'auto loan'),
    ('bmw vehicle lease', 'BMW', 'auto lease'),
    ('volkswagen auto loan', 'Volkswagen', 'auto loan'),
    ('volkswagen auto lease', 'Volkswagen', 'auto lease'),
    ('porsche financial auto', 'Porsche', 'auto loan'),
    ('porsche innovative lease', 'Porsche', 'auto lease'),
    ('tesla auto lease', 'Tesla', 'auto lease'),
    ('tesla electric vehicle', 'Tesla', 'auto loan'),
    ('stellantis financial', 'Stellantis', 'auto loan'),
    ('world omni auto receivables', 'World Omni', 'auto loan'),
    ('world omni automobile lease', 'World Omni', 'auto lease'),
    ('world omni select auto', 'World Omni', 'auto loan'),
    ('carmax auto owner', 'CarMax', 'auto loan'),
    ('carmax select', 'CarMax', 'auto loan'),
    ('capital one prime auto', 'Capital One', 'auto loan'),
    ('capital one auto receivables', 'Capital One', 'auto loan'),  # depositor LLC
    ('chase auto owner', 'JPMorgan Chase', 'auto loan'),
    ('bank of america auto', 'Bank of America', 'auto loan'),
    ('bofa auto trust', 'Bank of America', 'auto loan'),
    ('ally auto receivables', 'Ally', 'auto loan'),
    ('fifth third auto', 'Fifth Third', 'auto loan'),
    ('huntington auto', 'Huntington', 'auto loan'),
    ('usb auto owner', 'U.S. Bank', 'auto loan'),
    ('m&t bank auto', 'M&T Bank', 'auto loan'),
    ('citizens auto receivables', 'Citizens', 'auto loan'),
    ('usaa auto owner', 'USAA', 'auto loan'),
    ('sbna auto receivables', 'Santander Bank', 'auto loan'),
    ('sbna auto lease', 'Santander Bank', 'auto lease'),
    ('santander drive auto', 'Santander Consumer', 'auto loan'),
    ('santander consumer auto', 'Santander Consumer', 'auto loan'),
    ('drive auto receivables', 'Santander Consumer', 'auto loan'),
    ('carvana auto receivables', 'Carvana', 'auto loan'),
    ('exeter automobile', 'Exeter', 'auto loan'),
    ('exeter select', 'Exeter', 'auto loan'),
    ('gls auto receivables', 'Global Lending Services', 'auto loan'),
    ('gls auto select', 'Global Lending Services', 'auto loan'),
    ('american credit acceptance', 'American Credit Acceptance', 'auto loan'),
    ('cps auto', 'Consumer Portfolio Services', 'auto loan'),
    ('westlake automobile', 'Westlake', 'auto loan'),
    ('dt auto owner', 'DriveTime', 'auto loan'),
    ('bridgecrest lending auto', 'DriveTime / Bridgecrest', 'auto loan'),
    ('flagship credit auto', 'Flagship Credit', 'auto loan'),
    ('prestige auto receivables', 'Prestige Financial', 'auto loan'),
    ('first investors auto', 'First Investors', 'auto loan'),
    ('united auto credit', 'United Auto Credit', 'auto loan'),
    ('lobel automobile', 'Lobel Financial', 'auto loan'),
    ('veros auto', 'Veros Credit', 'auto loan'),
    ('arivo acceptance', 'Arivo', 'auto loan'),
    ('first help financial', 'First Help Financial', 'auto loan'),
    ('foursight capital', 'Foursight', 'auto loan'),
    ('tricolor auto', 'Tricolor', 'auto loan'),
    ('autonation finance', 'AutoNation', 'auto loan'),
    ('lad auto receivables', 'Lithia (LAD)', 'auto loan'),
    ('credit acceptance auto', 'Credit Acceptance', 'auto loan'),
    ('onemain direct auto', 'OneMain', 'auto loan'),
    ('pagaya motor', 'Pagaya', 'auto loan'),
    ('lendbuzz', 'Lendbuzz', 'auto loan'),
]


def classify(name):
    nl = name.lower()
    for sub, sponsor, prod in US_AUTO:
        if sub in nl:
            return sponsor, prod
    return None, None


# ===== Step A: verify ABS-EE gap on CIK 0001821685 =====
print("=" * 78)
print("VERIFICATION   CIK 0001821685   World Omni Select Auto Trust 2020-A")
print("=" * 78)

wo = http_get(SUBS.format("0001821685")).json()
forms_all = list(wo['filings']['recent']['form'])
for extra in wo['filings'].get('files', []):
    ex = http_get(f"https://data.sec.gov/submissions/{extra['name']}").json()
    forms_all.extend(ex.get('form', []))

ct = Counter(forms_all)
print(f"Entity     : {wo.get('name')}   |   SIC {wo.get('sic')} - {wo.get('sicDescription')}")
print(f"Submissions: {len(forms_all)} total\n")
for f, c in sorted(ct.items()):
    flag = "   <<< loan-level EX-102 lives here (current 10-D pipeline skips)" if f == "ABS-EE" else ""
    print(f"  {f:<25} {c:>4}{flag}")
print(f"\n>>> Current edgar_10d_downloader pulls {ct.get('10-D', 0)} '10-D' filings")
print(f">>> but skips {ct.get('ABS-EE', 0)} 'ABS-EE' filings that carry the loan tape.")

# ===== Step B: bulk enumerate ABS-EE filers from quarterly form.idx =====
print()
print("=" * 78)
print("ENUMERATION   pulling SEC quarterly form.idx files (bulk approach)")
print("=" * 78)

filers = defaultdict(lambda: {'name': '', 'count': 0, 'first': '', 'last': ''})
total_abs_ee = 0
for y, q in QUARTERS:
    url = IDX.format(year=y, q=q)
    print(f"  {url} ...", end=" ", flush=True)
    try:
        r = http_get(url)
    except Exception as e:
        print(f"FAIL: {e}")
        continue
    lines = r.text.splitlines()
    # Header is followed by a dashed separator
    start = 0
    for i, ln in enumerate(lines[:20]):
        if ln.startswith('---'):
            start = i + 1
            break
    abs_ee_lines = [ln for ln in lines[start:] if ln.startswith('ABS-EE ')]
    print(f"{len(abs_ee_lines):>5} ABS-EE filings")
    total_abs_ee += len(abs_ee_lines)
    for ln in abs_ee_lines:
        # form.idx is fixed-width with trailing spaces; rstrip before matching
        m = re.match(r'^(\S+)\s+(.+?)\s{2,}(\d+)\s+(\d{4}-\d{2}-\d{2})\s+(\S+)$',
                     ln.rstrip())
        if not m:
            continue
        form, company, cik, dt, path = m.groups()
        company = company.strip()
        cik = cik.lstrip('0') or '0'
        filers[cik]['name'] = company
        filers[cik]['count'] += 1
        if not filers[cik]['first'] or dt < filers[cik]['first']:
            filers[cik]['first'] = dt
        if dt > filers[cik]['last']:
            filers[cik]['last'] = dt

print(f"\nTotal ABS-EE filings in window : {total_abs_ee}")
print(f"Unique CIKs filing ABS-EE      : {len(filers)}")

# ===== Step C: classify against US auto sponsor map =====
us_auto = []
non_auto = []
for cik, d in filers.items():
    sponsor, prod = classify(d['name'])
    rec = dict(cik=cik, entity=d['name'], filings=d['count'],
               first=d['first'], last=d['last'],
               sponsor=sponsor or '', product=prod or '')
    if sponsor:
        us_auto.append(rec)
    else:
        non_auto.append(rec)

us_auto.sort(key=lambda x: (x['sponsor'], x['entity']))
non_auto.sort(key=lambda x: -x['filings'])
print(f"\nClassified as US auto loan/lease: {len(us_auto)} trusts")
print(f"Other ABS-EE filers (RMBS/CMBS/etc.): {len(non_auto)}")

# Sponsor rollup
sp = defaultdict(lambda: {'trusts': 0, 'filings': 0, 'products': set()})
for r in us_auto:
    sp[r['sponsor']]['trusts'] += 1
    sp[r['sponsor']]['filings'] += r['filings']
    sp[r['sponsor']]['products'].add(r['product'])
print(f"\nSponsors with active ABS-EE filings: {len(sp)}")
for sponsor, d in sorted(sp.items(), key=lambda x: -x[1]['trusts']):
    print(f"  {sponsor:<35}  {d['trusts']:>3} trusts  {d['filings']:>5} filings  "
          f"({' + '.join(sorted(d['products']))})")

# ===== Step D: write workbook + JSON =====
NAVY = PatternFill('solid', fgColor='1F4E78')
WB_ = Font(bold=True, color='FFFFFF')
thin = Side(style='thin', color='D9D9D9')
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
CEN = Alignment(horizontal='center', vertical='center', wrap_text=True)


def hdr(ws, cols, row=1):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row, i, c)
        cell.fill, cell.font, cell.alignment = NAVY, WB_, CEN


out = openpyxl.Workbook()

# Verification
v = out.active
v.title = 'Verification'
v['A1'] = "VERIFICATION   CIK 0001821685   World Omni Select Auto Trust 2020-A"
v['A1'].font = Font(bold=True, size=12)
v['A2'] = (f"Entity: {wo.get('name')}   |   SIC {wo.get('sic')} "
           f"{wo.get('sicDescription')}   |   Total submissions: {len(forms_all)}")
v['A2'].font = Font(italic=True)
hdr(v, ['Form Type', 'Filings', 'Note'], 4)
for i, (f, c) in enumerate(sorted(ct.items()), 1):
    note = ('<<< loan-level EX-102 lives here - the current 10-D pipeline skips it'
            if f == 'ABS-EE' else '')
    for col, val in enumerate([f, c, note], 1):
        cell = v.cell(4 + i, col, val)
        cell.border = BOX
        if f == 'ABS-EE' and col == 1:
            cell.font = Font(bold=True)
for col, w in zip('ABC', [22, 12, 78]):
    v.column_dimensions[col].width = w

# US Auto Trusts
ua = out.create_sheet('US Auto Trusts')
ua['A1'] = (f"US auto loan/lease ABS-EE filers on EDGAR  "
            f"({len(us_auto)} trusts across {len(sp)} sponsors)")
ua['A1'].font = Font(bold=True, size=12)
ua['A2'] = "Active filers identified from quarterly form.idx; each = one EX-102 download target"
ua['A2'].font = Font(italic=True, size=9)
hdr(ua, ['Sponsor', 'Product', 'EDGAR Entity Name', 'CIK',
         'ABS-EE filings (window)', 'First', 'Last'], 4)
for i, r in enumerate(us_auto, 1):
    vals = [r['sponsor'], r['product'], r['entity'], r['cik'],
            r['filings'], r['first'], r['last']]
    for j, val in enumerate(vals, 1):
        ua.cell(4 + i, j, val).border = BOX
for col, w in zip('ABCDEFG', [26, 12, 50, 12, 13, 12, 12]):
    ua.column_dimensions[col].width = w
ua.freeze_panes = 'A5'

# Sponsors
sp_sheet = out.create_sheet('Sponsors')
sp_sheet['A1'] = "US auto sponsors - active ABS-EE filers (rollup)"
sp_sheet['A1'].font = Font(bold=True, size=12)
hdr(sp_sheet, ['Sponsor', 'Trusts', 'ABS-EE filings (window)', 'Products'], 3)
for i, (sponsor, d) in enumerate(sorted(sp.items(), key=lambda x: -x[1]['trusts']), 1):
    for j, v_ in enumerate([sponsor, d['trusts'], d['filings'],
                            ' + '.join(sorted(d['products']))], 1):
        sp_sheet.cell(3 + i, j, v_).border = BOX
for col, w in zip('ABCD', [34, 9, 18, 22]):
    sp_sheet.column_dimensions[col].width = w
sp_sheet.freeze_panes = 'A4'

# Non-auto ABS-EE (RMBS, CMBS, debt securities, etc.)
na = out.create_sheet('Non-Auto ABS-EE')
na['A1'] = "Other Reg AB II asset-level filers (not classified as US auto)"
na['A1'].font = Font(bold=True, size=11)
na['A2'] = "Most are RMBS / CMBS / debt securities trusts - candidates if you expand scope"
na['A2'].font = Font(italic=True, size=9)
hdr(na, ['EDGAR Entity Name', 'CIK', 'ABS-EE filings', 'First', 'Last'], 4)
for i, r in enumerate(non_auto[:1000], 1):  # cap to 1000 for sheet size
    for j, v_ in enumerate([r['entity'], r['cik'], r['filings'],
                            r['first'], r['last']], 1):
        na.cell(4 + i, j, v_).border = BOX
for col, w in zip('ABCDE', [50, 12, 14, 12, 12]):
    na.column_dimensions[col].width = w
na.freeze_panes = 'A5'

# Read Me
rm = out.create_sheet('Read Me')
rm.column_dimensions['A'].width = 110
notes = [
    ('EDGAR ABS-EE ENUMERATION  -  STEP 1', True, 13),
    ('', False, 10),
    ('Purpose: build the (sponsor -> trust CIK) map needed to pull Reg AB II EX-102', False, 10),
    ('loan-level data from form ABS-EE on EDGAR.', False, 10),
    ('', False, 10),
    ('Method', True, 11),
    ('Bulk approach using SEC quarterly form.idx files (last 4 quarters). Each ABS-EE', False, 10),
    ('filing yields one (CIK, entity name) pair; deduped to unique trusts and', False, 10),
    ('classified against the US auto sponsor name map.', False, 10),
    ('', False, 10),
    ('Why bulk index, not per-sponsor full-text search?', True, 11),
    ('Bloomberg truncates issuer names to ~30 chars (e.g. "Toyota Auto Receivables', False, 10),
    ('Owner"), and EDGAR registrant names embed deal year ("Toyota Auto Receivables', False, 10),
    ('2024-A Owner Trust") - so exact-phrase queries miss most sponsors.', False, 10),
    ('', False, 10),
    ('Why this script exists', True, 11),
    ('Pre-existing edgar_10d_downloader.py filters submissions to form=="10-D".', False, 10),
    ('EX-102 asset data is NOT inside the 10-D - it is filed as a separate form,', False, 10),
    ('ABS-EE, submitted concurrently. The Verification tab proves this gap on the', False, 10),
    ('World Omni CIK the prior pipeline was built around.', False, 10),
    ('', False, 10),
    ('Step 2 (next)', True, 11),
    ('For each CIK on the "US Auto Trusts" tab, fetch all ABS-EE accessions, download', False, 10),
    ('the EX-102 XML loan-tape exhibit, parse to per-period CSV (reusing the XML', False, 10),
    ('parser already in edgar_parse_submissions.py).', False, 10),
]
for i, (t, b, sz) in enumerate(notes, 1):
    rm.cell(i, 1, t).font = Font(bold=b, size=sz)

out.save(BASE / "EDGAR_Auto_CIKs.xlsx")
print(f"\nSaved: {BASE / 'EDGAR_Auto_CIKs.xlsx'}")

payload = {
    'verification_cik': '0001821685',
    'verification_form_counts': dict(ct),
    'window_quarters': QUARTERS,
    'us_auto_trusts': us_auto,
    'non_auto_filers_top1000': non_auto[:1000],
    'sponsor_rollup': {sp_name: {**d, 'products': sorted(d['products'])}
                       for sp_name, d in sp.items()},
}
(BASE / "EDGAR_Auto_CIKs.json").write_text(json.dumps(payload, indent=2))
print(f"Saved: {BASE / 'EDGAR_Auto_CIKs.json'}")

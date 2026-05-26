# Ford Credit Auto ABS — Loan-Level Pipeline

Code + small metadata for pulling **public SEC-registered Ford Credit auto loan
& lease ABS** loan-level data from EDGAR.

The bulk dataset (~10 GB of monthly EX-102 loan tapes and 424B2/424H prospectus
supplements across 23 trusts) lives in **OneDrive**, not in this repo.

## Repository layout

```
scripts/
    edgar_enumerate_abs_ee.py    Step 1: enumerate ABS-EE filers from EDGAR
                                 quarterly form.idx, classify by US auto
                                 sponsor, write target-CIK list
    edgar_download_abs_ee.py     Step 2: per CIK, fetch all ABS-EE accessions,
                                 download the EX-102 XML, parse to CSV
    edgar_postprocess.py         Rename / reorganize / retry / pull 424B*
    edgar_verify_subprime.py     One-off check that "missing" subprime
                                 sponsors really have no public ABS-EE
                                 (they're 144A private)

metadata/
    EDGAR_Auto_CIKs.xlsx         Target-list workbook (337 US auto trusts
                                 across 19 sponsors, classified)
    EDGAR_Auto_CIKs.json         Same, machine-readable
    filings_index.csv            Per-filing index of the Ford run
    prospectus_index.csv         Per-prospectus index of the Ford run
```

## Where the data lives

`C:\Users\edfit\OneDrive - Whitehall Partners\Clearview Test\edgar_abs_ee\by_deal\`

23 deal subfolders under `by_deal/`, each containing monthly loan-tape CSVs
named `Ford_<Shelf>_<Series>_<YYYY-MM-DD>.csv` plus the 424H preliminary and
424B2 final prospectus supplements.

## Coverage

| Shelf | Trusts |
|---|---|
| Ford Credit Auto Owner Trust (FCAOT) — auto loan | 2022-A through 2026-A (14) |
| Ford Credit Auto Lease Trust (FCALT) — auto lease | 2023-A through 2026-A (8) |
| Ford Credit Auto Lease Two LLC — depositor for earlier lease deals | 2017–2026 (1) |

23 trust CIKs · 609 monthly EX-102 tapes · 104 prospectus documents.

## Pipeline summary

1. **`edgar_enumerate_abs_ee.py`** pulls SEC's quarterly `form.idx` for the
   last four quarters, dedupes to unique ABS-EE-filing CIKs, and classifies
   each entity name against a US auto sponsor map. Writes
   `EDGAR_Auto_CIKs.xlsx` + `.json`.

2. **`edgar_download_abs_ee.py`** takes that target list and, for each CIK,
   walks every ABS-EE accession via the SEC submissions JSON, identifies the
   EX-102 asset-data XML (largest non-index XML in the filing — `index.json`'s
   `type` field is unusable), downloads it, and parses to a per-period CSV via
   ElementTree. Modes: `test` / `cik=N` / `sponsor=Name` / `full`.

3. **`edgar_postprocess.py`** renames the resulting CSVs into per-deal
   subfolders using the `reportingPeriodEndDate` from the XML, retries any
   download failures, and pulls every `424B*` / `424H` prospectus the trust
   CIK filed (Ford uses `424B2` not `424B5`).

## Schema notes worth remembering

- **Auto loan** EX-102 wraps each record in `<assets>` (plural); **auto lease**
  uses `<asset>` (singular). The parser handles both plus a fallback that
  flattens direct children of the root.
- The submissions form-type filter in the original pipeline (which only
  looked at `10-D`) silently skipped the entire ABS-EE form — EX-102 lives in
  a *separate* filing submitted concurrently.
- `form.idx` lines have trailing spaces — `rstrip()` before regex.
- Reg AB II loan-level disclosure (EX-102) is filed only by **auto loan, auto
  lease, RMBS, CMBS, and debt-securities** ABS. Credit-card / student-loan /
  equipment / consumer ABS file pool-level only via 10-D + EX-99.x.

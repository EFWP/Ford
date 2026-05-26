"""
Quick EDGAR check: do the 'missing' subprime / non-captive auto sponsors
have ANY ABS-EE filings, or are they 144A private?

Queries EDGAR full-text search (no quotes -> word-AND match, handles year
embedded in registrant names) for each sponsor + form ABS-EE.
"""
import time
import requests

HEADERS = {"User-Agent": "Whitehall Partners research@whitehallpartners.com"}
EFTS = "https://efts.sec.gov/LATEST/search-index"

NAMES = [
    'westlake automobile', 'cps auto', 'consumer portfolio',
    'gls auto', 'american credit acceptance', 'tricolor',
    'prestige auto', 'stellantis financial', 'tesla auto',
    'tesla electric vehicle', 'usaa auto', 'chase auto owner',
    'bank of america auto', 'huntington auto', 'm&t bank auto',
    'citizens auto', 'usb auto', 'pagaya motor', 'lendbuzz',
    'autonation finance', 'lad auto', 'sbna auto',
    'foursight capital', 'flagship credit auto',
    'first investors auto', 'first help financial',
    'credit acceptance auto', 'onemain direct auto',
    'arivo acceptance', 'veros auto', 'lobel automobile',
    'united auto credit',
]

s = requests.Session()
s.headers.update(HEADERS)

print(f"{'Sponsor / name fragment':<32}  {'ABS-EE hits':>11}  {'Last filing':>14}")
print("-" * 65)
for name in NAMES:
    time.sleep(0.15)
    try:
        r = s.get(EFTS, params={"q": name, "forms": "ABS-EE"}, timeout=30)
        data = r.json()
        total = data.get('hits', {}).get('total', {}).get('value', 0)
        hits = data.get('hits', {}).get('hits', [])
        last = hits[0].get('_source', {}).get('file_date', '') if hits else ''
        flag = '  <- public (file EX-102)' if total > 0 else '  <- NO public ABS-EE (likely 144A private)'
        print(f"  {name:<30}  {total:>11}  {last:>14}{flag}")
    except Exception as e:
        print(f"  {name:<30}  ERROR: {e}")

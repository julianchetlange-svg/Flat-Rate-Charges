"""Fexa "Daily Fleet Asset Report" -> billing roster (who each unit bills to).

Rule (user, 11/30/2026): when Asset Location (column C) differs from Store Name (column B), the unit bills to the
location in Asset Location (e.g. 751016: Store Name Victoria, Asset Location "764 Region 4" -> bills to 764).
Asset Location is resolved to a location number in this order:
  1. starts with a code: "764 Region 4", "735 Fleet Loaner", "764 Region 4 - Felix Diesel" -> 764 / 735
  2. "Region N ..." -> 76N ("Region 1 Loaner" -> 761)
  3. matches a Store Name in the same report (case/spacing ignored) -> that Store Number
  4. ALIASES below (spelling variants of a store name)
  5. VENDORS below (repair shops, upfitters, lessees): the unit stays billed to its Store Number, flagged "at vendor"
  6. anything else: stays on Store Number, flagged "unresolved location" for review
Store numbers are normalized: "001" -> "1", "355CD" stays.

Vendors stay on their Store Number (user, 11/30/2026).

Usage: python3 scripts/roster.py Daily_Fleet_Asset_Report.xlsx [--out data/roster.json] [--csv changes.csv]
"""
import sys, re, json, csv, argparse, datetime as dt
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / 'data'
EX = {'353', '355', '355CD', '356', '359', '489', '450', '950'}

# spelling variants -> store number (confirm new ones with the user)
ALIASES = {
    'bee caves': '74', 'rosenburg': '38', 'north corpus': '17', 'manchaca': '62', 'dayton dist': '353',
    'midland distribution': '356', 'burnet': '359', 'burnet distribution center': '359', 'burnet relaod': '359', 'millwork': '450',
    'millworks': '450', 'new braunfels millwork': '450', 'central delivery': '355CD', 'fleet': '735',
}
# where a unit is physically sitting with an outside party; billing stays with its Store Number
VENDORS = {'ea construction', 'superior trailers', 'jrs road service', 'holt truck', 'integrity fleet', 'd&d', 'peak',
           'lava hill', 'rebar bender'}
# a location name that matches a store but needs the user's confirmation before it moves billing
CONFIRM = {}
# (Store Number, Asset Location) pairs that stay on their Store Number (user, 11/30/2026): the name refers to the
# unit's own site, not the store of that name
KEEP = {('353', 'dayton'),            # 754034: Dayton Distribution, not store 112 Dayton
        ('450', 'new braunfels'),     # 698013: New Braunfels Millwork site, not store 16
        ('355CD', 'pharr'),           # 247025, 758005, 380041, 386038: stay at Pharr Central Delivery
        ('25', 'sa'),                 # 757010: San Antonio = its own store
        ('450', 'nb window central delivery'),   # 599004, 383004 stay at 450 (user, 11/30/2026)
        ('450', 'baytown'),           # 754011 stays at 450
        ('19', 'midland distribution center'),   # 239010 stays at 019 Midland
        ('355CD', 'fleet')}           # 13064 stays at 355CD


def norm_store(s):
    s = str(s).strip()
    return str(int(s)) if s.isdigit() else s.upper()


def key(s):
    return re.sub(r'\s+', ' ', str(s or '').strip().lower())


def resolve(loc, store_no, store_name, names):
    """-> (billed_to, rule, flag)"""
    if key(loc) in ('', key(store_name)):
        return store_no, 'store', None
    m = re.match(r'^\s*(\d{3,4}[A-Za-z]{0,2})\b', str(loc))
    if m:
        return norm_store(m.group(1)), 'code', None
    m = re.match(r'^\s*region\s*(\d)\b', key(loc))
    if m:
        return f'76{m.group(1)}', 'region', None
    k = key(loc)
    if (store_no, k) in KEEP:
        return store_no, 'same site', None
    if k in names:
        to = names[k]
        return (to, 'store name', CONFIRM.get(k)) if to != store_no else (store_no, 'same store', None)
    if k in ALIASES:
        to = ALIASES[k]
        return (to, 'alias', None) if to != store_no else (store_no, 'same store', None)
    if k in VENDORS:
        return store_no, 'vendor', f'at vendor: {loc}'
    return store_no, 'unresolved', f'unresolved location: {loc}'


def known_locations():
    """Locations that have been on the flat-rate report before (user, 12/27/2026): billed in the 2026 monthly files or in
    the monthly run's history. A unit assigned anywhere else is listed for review, not billed."""
    known = set()
    ob = DATA / 'old_billing_2026.json'
    if ob.exists():
        for s, v in json.loads(ob.read_text())['stores'].items():
            if any((v[k][i] or 0) for k in ('base', 'variable', 'camera') for i in range(len(v['base']))):
                known.add(s)
    for f in (DATA / 'history').glob('*/billing_locations.csv'):
        for r in csv.DictReader(open(f)):
            known.add(r['location'])
    return known - EX


def load(path):
    raw = pd.read_excel(path, header=None, dtype=str)
    hdr = next(i for i in range(min(10, len(raw))) if 'Store Number' in [str(x).strip() for x in raw.iloc[i]])
    d = pd.read_excel(path, header=hdr, dtype=str)       # emailed .xls: headings on row 1; saved .xlsx copies: row 2
    d.columns = [str(c).strip() for c in d.columns]
    known = known_locations()
    names = {key(n): norm_store(s) for n, s in zip(d['Store Name'], d['Store Number'])}
    out = []
    for _, r in d.iterrows():
        sn = norm_store(r['Store Number'])
        to, rule, flag = resolve(r['Asset Location'], sn, r['Store Name'], names)
        cost = pd.to_numeric(r.get('Asset Original Value'), errors='coerce')
        new_loc = to not in EX and known and to not in known
        if new_loc:
            flag = (flag + '; ' if flag else '') + f'location {to} has not been on the flat-rate report: not billed, review'
        out.append(dict(unit=str(r['Asset Name']).strip(), template=r['Asset Template Name'], store=sn,
                        store_name=r['Store Name'], asset_location=r['Asset Location'], billed_to=to, rule=rule,
                        flag=flag, charge=to not in EX and not new_loc, status=r['Asset Status'], ownership=r['Asset Ownership'],
                        serial=r['Asset Serial Number'], origination=r['Asset Date of Origination'],
                        cost=None if pd.isna(cost) or cost <= 0 else float(cost)))
    return out


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('report'); ap.add_argument('--out', default=str(DATA / 'roster.json')); ap.add_argument('--csv')
    a = ap.parse_args()
    rows = load(a.report)
    Path(a.out).write_text(json.dumps(dict(meta=dict(file=Path(a.report).name, loaded=dt.date.today().isoformat()),
                                           units=rows), indent=0))
    import collections
    print(collections.Counter(r['rule'] for r in rows))
    moved = [r for r in rows if r['billed_to'] != r['store']]
    print(f'{len(rows)} units; {len(moved)} bill somewhere other than their Store Number; '
          f'{sum(r["charge"] for r in rows)} on flat rate')
    rev = [r for r in rows if r['flag'] and 'has not been on the flat-rate report' in r['flag']]
    print(f'new locations for review: {len(rev)}', [(r['unit'], r['billed_to'], r['asset_location']) for r in rev][:20])
    unres = [r for r in rows if r['rule'] == 'unresolved']
    print(f'unresolved locations: {len(unres)}', [(r['unit'], r['store'], r['asset_location']) for r in unres][:20])
    if a.csv:
        with open(a.csv, 'w', newline='') as fh:
            w = csv.DictWriter(fh, fieldnames=list(rows[0]), lineterminator='\n'); w.writeheader()
            w.writerows(r for r in rows if r['rule'] not in ('store', 'same store'))

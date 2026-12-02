"""Add a month's miles/hours to data/usage_2026.json (the calculator's 2026 back-test usage).

Per unit, from the monthly run's inputs:
  miles   data/miles/YYYY-MM.json (Geotab) for mile-rated templates
  hours   data/hours/YYYY-MM.json (hours of record) for hour-rated templates
  active  '1' when the unit is Active or Loaner on data/roster.json (or has miles/hours that month), else '0'
Flat-maintenance types keep use = None. Units on the roster but not yet in the file are added with '0' for the earlier
months. Re-running for a month already in the file replaces that month.

Usage: python3 scripts/add_usage_month.py 2026-11
"""
import sys, json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / 'data'
MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']


def main(ym):
    y, m = ym.split('-')
    mon = MON[int(m) - 1]
    U = json.loads((DATA / 'usage_2026.json').read_text())
    miles = json.loads((DATA / 'miles' / f'{ym}.json').read_text())['units']
    hours = json.loads((DATA / 'hours' / f'{ym}.json').read_text())['units']
    roster = {r['unit']: r for r in json.loads((DATA / 'roster.json').read_text())['units']}
    if mon in U['months']:
        i = U['months'].index(mon)
    else:
        U['months'].append(mon); i = len(U['months']) - 1
    n = len(U['months'])
    seen = set()
    for u in U['units']:
        uid, store, tmpl, mask, use = u[0], u[1], u[2], u[3], u[4]
        seen.add(uid)
        mask = (mask + '0' * n)[:n]
        r = roster.get(uid)
        mi = miles.get(uid, {}).get('miles')
        hr = hours.get(uid, {}).get('hours')
        val = None
        if use is not None:
            use = (use + [0.0] * n)[:n]
            if mi is not None:
                val = mi
            elif hr is not None:
                val = hr
            use[i] = round(val, 1) if val is not None else 0.0
        active = (r is not None and r['status'] in ('Active', 'Loaner')) or bool(val)
        mask = mask[:i] + ('1' if active else '0') + mask[i + 1:]
        u[3], u[4] = mask, use                         # store stays as is, so Jan-Oct results don't move
    added = 0
    for uid, r in roster.items():
        if uid in seen or r['status'] not in ('Active', 'Loaner'):
            continue
        mi = miles.get(uid, {}).get('miles'); hr = hours.get(uid, {}).get('hours')
        per_unit = mi is not None or hr is not None
        use = ([0.0] * n) if per_unit else None
        if per_unit:
            use[i] = round(mi if mi is not None else hr, 1)
        U['units'].append([uid, r['billed_to'], r['template'], '0' * i + '1' + '0' * (n - i - 1), use, 0])
        added += 1
    (DATA / 'usage_2026.json').write_text(json.dumps(U, separators=(',', ':')))
    act = sum(1 for u in U['units'] if u[3][i] == '1')
    print(f"usage_2026.json: {mon} added ({act} active units, {added} new units); months {U['months'][0]}..{U['months'][-1]}")


if __name__ == '__main__':
    main(sys.argv[1])

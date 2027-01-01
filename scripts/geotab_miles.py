"""Geotab "Asset Utilization Report" -> miles per unit for a month.

Layout: sheet "Report"; From/To/Days in rows 5-7 (column B); header row 12: Asset, VIN, Make, Model, Year, Groups,
Distance driven (G, miles), Hours used, ..., Odometer (N), Engine hours, Device ID.
Rows with no VIN are dropped (they read as 0). Match: VIN = Asset Serial Number on the billing roster
(data/roster.json from scripts/roster.py), falling back to the unit number inside Asset ("001-601002-pup" -> 601002).
Units not on the roster (sold, for sale, rentals) are ignored and listed. Roster road units with no Geotab row, or 0
miles, pay the fixed charge with $0 variable; their zero month does not count toward the rate average.

The report period must cover the whole month: From = the 1st, To = the last day (Geotab's To is inclusive; Days = To -
From). A report pulled on or before the last day (pull stamp in the file name, _YYYYMMDD_HHMMSS) is flagged "partial";
the miles are NOT scaled.

Usage: python3 scripts/geotab_miles.py Default_Asset_Utilization_Report_*.xlsx 2026-11 [--csv out.csv]
Writes data/miles/YYYY-MM.json.
"""
import re, json, csv, argparse, calendar, datetime as dt
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / 'data'
ROAD = ('Flatbed', 'Slide', 'Conveyor', 'Van Body', 'Tractor', 'Pickup', 'Car', 'Cargo Van')   # per-mile templates


def is_road(template):
    t = template or ''
    return any(k in t for k in ROAD) and 'Trailer' not in t and 'Golf Cart' not in t


def read_report(path):
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True)['Report']
    rows = list(ws.iter_rows(values_only=True))
    meta = {str(r[0]).strip(): r[1] for r in rows[:11] if r and r[0]}
    hdr = [str(h).strip() if h else '' for h in rows[11]]
    ix = {h: i for i, h in enumerate(hdr)}
    out = []
    for r in rows[12:]:
        if not r or not r[0]:
            continue
        vin = str(r[ix['VIN']] or '').strip().upper()
        if not vin:
            continue
        out.append(dict(asset=str(r[ix['Asset']]).strip(), vin=vin, groups=r[ix['Groups']],
                        miles=float(r[ix['Distance driven']] or 0), odometer=r[ix['Odometer']],
                        days_used=r[ix.get('Days used')] if 'Days used' in ix else None))
    return meta, out


def run(path, ym, roster_path):
    y, m = map(int, ym.split('-'))
    meta, rows = read_report(path)
    frm, to, days = meta.get('From'), meta.get('To'), meta.get('Days')
    # Geotab's To is an inclusive date (To 11/30 = through the end of 11/30; Days = To - From), so a full month reads
    # From = the 1st, To = the last day (or the 1st of next month). A report pulled ON the last day still says To = the
    # last day but stops at the pull time: its file name carries the pull stamp, checked below.
    last = dt.datetime(y, m, calendar.monthrange(y, m)[1])
    first = dt.datetime(y, m, 1)
    # Geotab writes To as midnight or as 23:59:59 on the last day (both mean through the end of it); compare dates.
    d = lambda x: x.date() if isinstance(x, dt.datetime) else None
    complete = d(frm) == first.date() and d(to) in (last.date(), (last + dt.timedelta(days=1)).date())
    stamp = re.search(r'_(\d{8})_\d{6}', Path(path).name)
    if complete and stamp and dt.datetime.strptime(stamp.group(1), '%Y%m%d') <= last:
        complete = False                                  # pulled before the month was over
    R = json.loads(Path(roster_path).read_text())['units']
    by_vin = {str(r['serial']).strip().upper(): r for r in R if r.get('serial')}
    by_unit = {r['unit']: r for r in R}
    units, unmatched, dup = {}, [], []
    for g in rows:
        r, how = by_vin.get(g['vin']), 'vin'
        if r is None:
            how = 'unit'
            r = next((by_unit[t] for t in re.findall(r'\d{4,6}', g['asset']) if t in by_unit), None)
        if r is None:
            unmatched.append(dict(asset=g['asset'], vin=g['vin'], miles=round(g['miles'], 1)))
            continue
        u = r['unit']
        if u in units:
            dup.append(u); units[u]['miles'] += g['miles']; continue
        units[u] = dict(miles=g['miles'], odometer=g['odometer'], match=how, geotab_asset=g['asset'],
                        template=r['template'], billed_to=r['billed_to'], charge=r['charge'], status=r['status'])
    for u in units.values():
        u['miles'] = round(u['miles'], 1)
    missing = [r['unit'] for r in R if is_road(r['template']) and r['unit'] not in units]
    for u in missing:
        r = by_unit[u]
        units[u] = dict(miles=0.0, odometer=None, match='no geotab row', geotab_asset=None, template=r['template'],
                        billed_to=r['billed_to'], charge=r['charge'], status=r['status'])
    m_meta = dict(month=ym, file=Path(path).name, report_from=str(frm), report_to=str(to), days=days,
                  complete=complete, built=dt.date.today().isoformat(),
                  note=None if complete else f'partial: report {frm:%m/%d} to {to:%m/%d} pulled before the month ended ({Path(path).name}); miles not scaled')
    (DATA / 'miles').mkdir(exist_ok=True)
    (DATA / 'miles' / f'{ym}.json').write_text(json.dumps(dict(meta=m_meta, units=units, unmatched=unmatched,
                                                               duplicates=dup), indent=1))
    return m_meta, units, unmatched, dup


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('report'); ap.add_argument('ym'); ap.add_argument('--roster', default=str(DATA / 'roster.json'))
    ap.add_argument('--csv')
    a = ap.parse_args()
    meta, units, unm, dup = run(a.report, a.ym, a.roster)
    import collections
    print(meta['note'] or f"{meta['month']}: full month")
    c = [u for u in units.values() if u['charge']]
    print(f"charge road units {len(c)}: with miles {sum(u['miles'] > 0 for u in c)}, zero {sum(u['miles'] == 0 for u in c)}; "
          f"miles {sum(u['miles'] for u in c):,.0f}")
    print('match:', collections.Counter(u['match'] for u in units.values()))
    print(f'Geotab rows not on roster: {len(unm)}; duplicate matches: {dup}')
    if a.csv:
        with open(a.csv, 'w', newline='') as fh:
            w = csv.writer(fh, lineterminator='\n'); w.writerow(['unit', 'template', 'billed_to', 'charge', 'miles', 'odometer', 'match', 'geotab_asset'])
            for k, u in sorted(units.items()):
                w.writerow([k, u['template'], u['billed_to'], u['charge'], u['miles'], u['odometer'], u['match'], u['geotab_asset']])

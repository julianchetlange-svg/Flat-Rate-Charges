"""HedronMX DVIR hour-meter readings -> monthly hours for hour-rated units (forklifts, TMFLs).

Feed: HedronMX "DVIR Report - YYYY-MM-DD" emails (automated@hedronmx.com -> mccoysfleet@gmail.com, ~6:30 AM CT the
next day), attachment DVIR-REPORT-MASTER-YYYY-MM-DD.csv. One row per vehicle per day: semicolon-separated with a
"sep=;" first line, "-" for blanks. Columns used: vehicleName ("070-383101-6K Yard Forklift"), globalGroup, distribution,
engineHours (the hour-meter reading keyed at that day's inspection; 0 = no inspection that day). The report date is
taken from the file name. Chet's DVIR-REPORT-MASTER-*.xlsx copies have the same columns and are read the same way.

engineHours is a running meter reading, not hours used, so monthly hours are a difference of readings:

  1. ingest   every non-zero reading is kept as-is in data/dvir_readings.json (unit -> date -> [readings]).
              Nothing is cleaned or dropped at this step, so history is never lost.
  2. clean    per unit, keep the longest chain of readings (at most one per day) that never goes down by more than
              0.5 h and rises no faster than MAX_PER_DAY hours a day. This throws out keying errors such as an extra
              digit (8843.6 -> 88489.0 -> 8851.9), an odometer typed in, or another unit's meter.
  3. month    hours(M) = last clean reading in M - last clean reading before M (the baseline).
              No baseline yet (first month of the feed, November 2026): (last - first clean reading in M) scaled to
              the full month by days covered, flagged "prorated".
              Fewer than two usable readings and no baseline: status "no reading" (the monthly run decides what to
              bill; the back-test used the unit's average month).

Units are matched to the asset list by unit number (Asset Name) anywhere in vehicleName, falling back to Asset Serial
Number. Only templates rated per hour in data/maint_rates.json are reported; rentals and units not on the roster are
listed as unmatched.

Usage:
  python3 scripts/dvir_hours.py ingest DVIR-REPORT-MASTER-2026-11-*.csv [*.xlsx]
  python3 scripts/dvir_hours.py month 2026-11 [--roster data/assets.json] [--csv out.csv]
Writes data/dvir_readings.json (ingest) and data/hours/YYYY-MM.json (month).
"""
import sys, re, json, csv, argparse, calendar, datetime as dt
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / 'data'
READINGS = DATA / 'dvir_readings.json'
MAX_PER_DAY = 20.0      # hours a meter can plausibly add per calendar day
DOWN_TOL = 0.5          # a reading may sit this far below the previous one (rounding / re-keying)
MIN_DAYS = 7            # a prorated month needs readings at least this many days apart
CHECK_X = 3.0           # flag hours above this multiple of the template's median for the month
TMFL_FLEET_AVG = 18.3   # h/month for TMFLs with no readings (user's workbook, through 11/28/2026)
EX = {'353', '355', '355CD', '356', '359', '489', '450', '950'}


# ---------------------------------------------------------------- reading the files
def read_report(path):
    """Rows of (vehicleName, globalGroup, distribution, engineHours) from a DVIR csv or xlsx."""
    path = Path(path)
    if path.suffix.lower() in ('.xlsx', '.xlsm'):
        import openpyxl
        ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
        it = ws.iter_rows(values_only=True)
        hdr = [str(h).strip() if h is not None else '' for h in next(it)]
        recs = [dict(zip(hdr, r)) for r in it]
    else:
        txt = path.read_text(encoding='utf-8-sig', errors='replace').splitlines()
        if txt and txt[0].lower().startswith('sep='):
            txt = txt[1:]
        recs = list(csv.DictReader(txt, delimiter=';'))
    out = []
    for r in recs:
        name = r.get('vehicleName')
        if name in (None, '', '-'):
            continue
        try:
            eh = float(str(r.get('engineHours')).replace(',', ''))
        except (TypeError, ValueError):
            eh = 0.0
        out.append((str(name).strip(), str(r.get('globalGroup') or ''), str(r.get('distribution') or ''), eh))
    return out


def report_date(path):
    m = re.search(r'(\d{4}-\d{2}-\d{2})', Path(path).name)
    if not m:
        sys.exit(f'{path}: no YYYY-MM-DD in the file name; rename it to DVIR-REPORT-MASTER-<date>.csv')
    return m.group(1)


def load_roster(path):
    A = json.loads(Path(path).read_text())
    by_unit = {str(r[3]): r for r in A}
    by_serial = {str(r[6]).strip().upper(): str(r[3]) for r in A if r[6]}
    return by_unit, by_serial


def match_unit(name, by_unit, by_serial):
    for t in re.findall(r'[A-Za-z0-9]+', name):
        if t in by_unit:
            return t
    for part in re.split(r'[,\s]+', name):
        if part.strip().upper() in by_serial:
            return by_serial[part.strip().upper()]
    return None


def hour_templates():
    try:
        return {m['t'] for m in json.loads((DATA / 'maint_rates.json').read_text()) if m.get('meas') == 'hour'}
    except FileNotFoundError:
        return set()


# ---------------------------------------------------------------- ingest
def ingest(files, roster):
    by_unit, by_serial = load_roster(roster)
    H = hour_templates()
    store = json.loads(READINGS.read_text()) if READINGS.exists() else {'readings': {}, 'unmatched': {}, 'files': {}}
    for f in files:
        day = report_date(f)
        rows = read_report(f)
        n = 0
        for name, grp, dist, eh in rows:
            if eh <= 0:
                continue
            u = match_unit(name, by_unit, by_serial)
            if not u:
                if grp == 'Forklift':                       # rentals, sold units, names that don't parse
                    store['unmatched'].setdefault(name, {})[day] = eh
                continue
            if H and by_unit[u][4] not in H:                # trucks/tractors: miles come from Geotab
                continue
            vals = store['readings'].setdefault(u, {}).setdefault(day, [])
            if eh not in vals:
                vals.append(eh)
            n += 1
        store['files'][day] = dict(file=Path(f).name, rows=len(rows), readings=n)
        print(f'{day}  {Path(f).name}: {len(rows)} rows, {n} matched readings')
    READINGS.write_text(json.dumps(store, separators=(',', ':'), sort_keys=True))
    return store


# ---------------------------------------------------------------- validated anchors from the user's workbook
def anchor(path):
    """Load "Hours (last validated)" + "Reading Date" per unit from the user's average-hours workbook
    (mccoys_avg_monthly_hours_by_asset_*.xlsx: Store Forklifts / Distribution Forklifts / TMFLs, header row 4) as
    validated meter readings, and "Avg Hrs / Month" as each unit's lifetime average (fallback for no-reading months)."""
    import openpyxl
    store = json.loads(READINGS.read_text()) if READINGS.exists() else {'readings': {}, 'unmatched': {}, 'files': {}}
    store.setdefault('anchors', {}); store.setdefault('unit_avg', {})
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    n = 0
    for s in ('Store Forklifts', 'Distribution Forklifts', 'TMFLs'):
        it = wb[s].iter_rows(values_only=True)
        for _ in range(3): next(it)
        hdr = list(next(it))
        for r in it:
            x = dict(zip(hdr, r))
            a, h, rd = x.get('Asset #'), x.get('Hours (last validated)'), x.get('Reading Date')
            if not isinstance(a, (int, float)):
                continue
            u = str(int(a))
            if isinstance(x.get('Avg Hrs / Month'), (int, float)):
                store['unit_avg'][u] = dict(avg=round(x['Avg Hrs / Month'], 2), basis=x.get('Basis'), file=Path(path).name)
            if isinstance(h, (int, float)) and h > 0 and rd is not None:
                day = (rd.date() if hasattr(rd, 'date') else d(str(rd)[:10])).isoformat()
                ua = store['anchors'].setdefault(u, {})
                for k in [k for k in ua if k[:7] == day[:7]]:    # a newer file supersedes that month's reading
                    del ua[k]
                ua[day] = float(h)
                n += 1
    READINGS.write_text(json.dumps(store, separators=(',', ':'), sort_keys=True))
    print(f'{n} validated readings, {len(store["unit_avg"])} unit averages from {Path(path).name}')


# ---------------------------------------------------------------- cleaning and monthly hours
def d(s):
    return dt.date.fromisoformat(s)


def clean_chain(series, anchors=None):
    """series: {date: [readings]} -> sorted [(date, reading)] on the longest plausible chain, and the dropped points.
    anchors: {date: reading} validated by the user (anchor command); they carry a large weight so the chain runs
    through them, and on their date they replace that day's raw readings."""
    anchors = anchors or {}
    pts = sorted({(d(day), v) for day, vals in series.items() if day not in anchors for v in vals} |
                 {(d(day), v) for day, v in anchors.items()})
    adates = {d(k) for k in anchors}
    w = [1000 if p[0] in adates else 1 for p in pts]
    n = len(pts)
    if n == 0:
        return [], []
    best, prev = w[:], [-1] * n
    for j in range(n):
        for i in range(j):
            gap = (pts[j][0] - pts[i][0]).days
            if gap <= 0:
                continue                                       # one reading per day on the chain
            rise = pts[j][1] - pts[i][1]
            if -DOWN_TOL <= rise <= MAX_PER_DAY * gap and best[i] + w[j] > best[j]:
                best[j], prev[j] = best[i] + w[j], i
    # longest chain; ties go to the one ending latest (most recent meter wins)
    j = max(range(n), key=lambda k: (best[k], pts[k][0], -pts[k][1]))
    keep = []
    while j >= 0:
        keep.append(pts[j]); j = prev[j]
    keep.reverse()
    kept = set(keep)
    dropped = [p for p in pts if p not in kept]
    return keep, dropped


def month_hours(chain, ym):
    y, m = map(int, ym.split('-'))
    first, last = dt.date(y, m, 1), dt.date(y, m, calendar.monthrange(y, m)[1])
    before = [p for p in chain if p[0] < first]
    inm = [p for p in chain if first <= p[0] <= last]
    r = dict(n_month=len(inm), first=None, last=None, baseline=None, hours=None, status=None)
    if inm:
        r['first'], r['last'] = [inm[0][0].isoformat(), inm[0][1]], [inm[-1][0].isoformat(), inm[-1][1]]
    if before and inm:
        b = before[-1]
        r['baseline'] = [b[0].isoformat(), b[1]]
        r['hours'] = round(max(inm[-1][1] - b[1], 0.0), 1)
        r['status'] = 'actual'
    elif len(inm) >= 2 and inm[-1][0] > inm[0][0]:
        span = (inm[-1][0] - inm[0][0]).days
        r['hours'] = round(max(inm[-1][1] - inm[0][1], 0.0) * last.day / span, 1)
        r['days_covered'] = span
        if span >= MIN_DAYS:
            r['status'] = 'prorated'
        else:                                   # a day or two scaled to a month is not a usable reading
            r['status'] = 'no reading'
            r['note'] = f'only {span} day(s) of readings; {r["hours"]} h/month indicative only'
            r['hours'] = None
    else:
        r['status'] = 'no reading'
    return r


def run_month(ym, roster, csv_out=None):
    by_unit, _ = load_roster(roster)
    store = json.loads(READINGS.read_text())
    H = hour_templates()
    units = sorted(u for u, a in by_unit.items() if a[4] in H)
    out, rows = {}, []
    for u in units:
        a = by_unit[u]
        chain, dropped = clean_chain(store['readings'].get(u, {}), store.get('anchors', {}).get(u))
        r = month_hours(chain, ym)
        r.update(template=a[4], store=str(a[0]), asset_location=a[11] if len(a) > 11 else None,
                 status_asset=a[8], charge=str(a[0]) not in EX,
                 dropped=[[p[0].isoformat(), p[1]] for p in dropped])
        if r['status'] != 'no reading' and r['hours'] == 0:
            r['flag'] = 'meter did not move'
        if r['status'] == 'no reading':             # fallback the user's workbooks use: unit lifetime avg, else TMFL fleet avg
            ua = store.get('unit_avg', {}).get(u)
            if ua:
                r['estimate'], r['estimate_basis'] = ua['avg'], 'unit lifetime average'
            elif 'Truck Mounted' in a[4]:
                r['estimate'], r['estimate_basis'] = TMFL_FLEET_AVG, 'TMFL fleet average'
        out[u] = r
    # outliers vs the template median (charge units with hours)
    import statistics
    med = {}
    for t in {r['template'] for r in out.values()}:
        h = [r['hours'] for r in out.values() if r['template'] == t and r['charge'] and r['hours']]
        med[t] = statistics.median(h) if len(h) >= 3 else None
    for u, r in out.items():
        m = med.get(r['template'])
        if m and r['hours'] and r['hours'] > CHECK_X * m:
            r['flag'] = f'check reading: {r["hours"]:.0f} h vs type median {m:.0f} h'
            if r['template'] in ('Truck Mounted Forklift', '4-Way Truck Mounted Forklift') and r['last'] and r['last'][1] > 8000:
                r['flag'] += ' (meter above 8,000 h: truck engine hours keyed?)'
        a = by_unit[u]
        rows.append([u, a[4], a[0], r['charge'], r['status'], r['hours'], r['n_month'],
                     r['first'] and r['first'][1], r['last'] and r['last'][1], len(r['dropped']),
                     r.get('flag', '') or r.get('note', '')])
    (DATA / 'hours').mkdir(exist_ok=True)
    meta = dict(month=ym, built=dt.date.today().isoformat(), feed_days=sorted(k for k in store['files'] if k.startswith(ym)),
                max_per_day=MAX_PER_DAY, method='last clean reading in month - last clean reading before month; '
                'prorated to the full month when there is no baseline')
    dest = DATA / 'hours' / f'{ym}.json'
    if dest.exists() and json.loads(dest.read_text()).get('meta', {}).get('source') == 'workbook':
        dest = DATA / 'hours' / f'{ym}.dvir.json'          # never overwrite the user's hours of record
    meta['source'] = 'dvir'
    dest.write_text(json.dumps(dict(meta=meta, units=out), indent=1))
    print(f'-> {dest.relative_to(ROOT)}')
    if csv_out:
        with open(csv_out, 'w', newline='') as fh:
            w = csv.writer(fh, lineterminator='\n')
            w.writerow(['unit', 'template', 'store', 'charge', 'status', 'hours', 'readings_in_month', 'first', 'last',
                        'readings_dropped', 'flag'])
            w.writerows(rows)
    return meta, out


def summarize(meta, out):
    import collections
    print(f"\n{meta['month']}: {len(meta['feed_days'])} feed days ({meta['feed_days'][0] if meta['feed_days'] else '-'} .. "
          f"{meta['feed_days'][-1] if meta['feed_days'] else '-'})")
    grp = collections.defaultdict(lambda: collections.Counter())
    hrs = collections.defaultdict(list)
    for u, r in out.items():
        if not r['charge'] or r['status_asset'] not in (None, 'Active'):
            continue
        t = r['template']
        grp[t][r['status']] += 1
        if r['hours'] is not None:
            hrs[t].append(r['hours'])
    print(f"{'template (charge, active)':32s} {'units':>5s} {'actual':>6s} {'prorat':>6s} {'none':>5s} {'avg hrs':>8s} {'median':>7s}")
    for t in sorted(grp, key=lambda k: -sum(grp[k].values())):
        c, h = grp[t], sorted(hrs[t])
        med = h[len(h) // 2] if h else None
        print(f"{t:32s} {sum(c.values()):5d} {c['actual']:6d} {c['prorated']:6d} {c['no reading']:5d} "
              f"{(sum(h) / len(h)) if h else 0:8.1f} {med if med is not None else 0:7.1f}")


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest='cmd', required=True)
    a = sub.add_parser('ingest'); a.add_argument('files', nargs='+'); a.add_argument('--roster', default=str(DATA / 'assets.json'))
    b = sub.add_parser('month'); b.add_argument('ym'); b.add_argument('--roster', default=str(DATA / 'assets.json'))
    b.add_argument('--csv')
    c = sub.add_parser('anchor'); c.add_argument('workbook')
    args = ap.parse_args()
    if args.cmd == 'ingest':
        ingest(args.files, args.roster)
    elif args.cmd == 'anchor':
        anchor(args.workbook)
    else:
        summarize(*run_month(args.ym, args.roster, args.csv))

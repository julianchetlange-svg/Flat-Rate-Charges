"""Forklift / TMFL hour meter readings -> validated readings -> monthly hours, following
docs/hour_meter_reading_rules.md (the user's rules, received 12/27/2026). Section numbers below refer to that file.

Daily:   python3 scripts/hour_meter.py ingest DVIR-REPORT-MASTER-2026-12-*.csv      (adds each day's readings; re-running a
                                                                                   day replaces it)
Monthly: python3 scripts/hour_meter.py month 2026-12 [--as-of 2026-12-26] [--roster data/roster.json] [--xlsx out.xlsx]
         writes data/hours/YYYY-MM.json (the hours of record the monthly run reads) and data/hours/YYYY-MM.log.csv
One-off: python3 scripts/hour_meter.py seed mccoys_avg_monthly_hours_by_asset_nov2026_1.xlsx
         loads the user's validated readings (11/30 workbook) as accepted readings, the 75 TMFL invoice readings and the
         7 store-forklift invoice readings as forced anchors, and the November raw DVIR readings.

Inputs: daily HedronMX DVIR CSVs (automated@hedronmx.com, "DVIR Report - YYYY-MM-DD", ~6:30 AM CT the next day);
data/roster.json from scripts/roster.py (Daily Fleet Asset Report: fleet by template and location, age from
Asset Date of Origination; user, 12/27/2026).
"""
import sys, re, csv, json, argparse, calendar, collections, datetime as dt
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / 'data'
STORE = DATA / 'dvir' / 'meter_readings.json'

CAP = {'store': 15.0, 'distribution': 15.0, 'tmfl': 4.0}           # hrs/day (section 2)
DIST_LOCS = {'353', '356', '359', '479', '489', '450'}                # distribution / millwork (section 2)
NEVER = {'383021'}                                                    # reach truck, store 17: never in forklift work
CLOSED_STORES = {'68'}
TMFL_TEMPLATES = {'Truck Mounted Forklift', '4-Way Truck Mounted Forklift'}
OFFSETS = {'378007': (dt.date(2025, 11, 26), 9318.0)}                # meter replaced (section 3.1)
STORE_INVOICE = {'383099': ('2026-10-30', 2307), '382014': ('2026-10-27', 3637), '380050': ('2026-08-12', 6519),
                 '383111': ('2026-10-28', 3181), '380057': ('2026-07-21', 5247), '382083': ('2026-05-26', 2126),
                 '381021': ('2026-10-05', 4416)}                      # section 3.2
DROP_TOL = 5.0                                                        # section 4 rule 1 / section 5
DAYS_MONTH = 30.44
OP_DAYS = 307


def d(s):
    return s if isinstance(s, dt.date) else dt.date.fromisoformat(str(s)[:10])


def load_store():
    if STORE.exists():
        return json.loads(STORE.read_text())
    return {'raw': {}, 'accepted_seed': {}, 'invoice': {}, 'files': {}, 'log_unmatched': {}}


def save_store(S):
    STORE.parent.mkdir(parents=True, exist_ok=True)
    STORE.write_text(json.dumps(S, separators=(',', ':'), sort_keys=True))


# ------------------------------------------------------------------ section 1: reading the DVIR export
def read_dvir(path):
    """-> {asset: (date, highest reading)} for one daily file."""
    txt = Path(path).read_text(encoding='utf-8-sig', errors='replace').splitlines()
    if txt and txt[0].lower().startswith('sep='):
        txt = txt[1:]
    out = {}
    for r in csv.DictReader(txt, delimiter=';'):
        if 'forklift' not in str(r.get('globalGroup') or '').lower():
            continue                                                  # 1.2 forklifts only
        name = str(r.get('vehicleName') or '')
        if 'yard dog' in name.lower():
            continue                                                  # 1.3
        try:
            eh = float(str(r.get('engineHours') or '').replace(',', ''))
        except ValueError:
            continue
        if not eh:
            continue                                                  # 1.4
        stamp = r.get('postTrip') if r.get('postTrip') not in (None, '', '-') else r.get('preTrip')
        m = re.search(r'(\d{2})/(\d{2})/(\d{4})', str(stamp or '').split(' / ')[-1])
        if not m:
            continue                                                  # 1.6
        day = dt.date(int(m.group(3)), int(m.group(1)), int(m.group(2)))
        for a in set(re.findall(r'(?<!\d)(\d{6})(?!\d)', name)):      # 1.5 every 6-digit number
            if a not in out or eh > out[a][1]:
                out[a] = (max(day, out[a][0]) if a in out else day, eh)   # 1.7 highest reading, latest date
            elif a in out:
                out[a] = (max(day, out[a][0]), out[a][1])
    return out


def ingest(files):
    S = load_store()
    for f in files:
        m = re.search(r'(\d{4}-\d{2}-\d{2})', Path(f).name)
        key = m.group(1) if m else Path(f).name
        # a re-run of the same day replaces that day's readings
        for a in list(S['raw']):
            S['raw'][a] = [x for x in S['raw'][a] if x[2] != key]
        rd = read_dvir(f)
        for a, (day, eh) in rd.items():
            S['raw'].setdefault(a, []).append([day.isoformat(), eh, key])
        S['files'][key] = dict(file=Path(f).name, readings=len(rd))
        print(f'{key}: {len(rd)} forklift/TMFL readings')
    save_store(S)


def seed(workbook):
    """User's 11/30 validated readings + invoice anchors + November raw readings (from dvir_hours.py's store)."""
    import openpyxl
    S = load_store()
    wb = openpyxl.load_workbook(workbook, read_only=True, data_only=True)
    n_acc = n_inv = 0
    for sheet in ('Store Forklifts', 'Distribution Forklifts', 'TMFLs'):
        it = wb[sheet].iter_rows(values_only=True)
        for _ in range(3): next(it)
        hdr = list(next(it))
        for r in it:
            x = dict(zip(hdr, r))
            if not isinstance(x.get('Asset #'), (int, float)):
                continue
            a = str(int(x['Asset #'])); h = x.get('Hours (last validated)'); rd = x.get('Reading Date')
            if isinstance(h, (int, float)) and h > 0 and rd:
                day = (rd.date() if hasattr(rd, 'date') else d(rd)).isoformat()
                if x.get('Basis') == 'Confirmed maintenance-invoice reading':
                    S['invoice'][a] = [day, float(h), 'TMFL check sheet (11/30 workbook)']
                    n_inv += 1
                else:
                    S['accepted_seed'][a] = [day, float(h), Path(workbook).name]
                    n_acc += 1
    for a, (day, h) in STORE_INVOICE.items():
        S['invoice'][a] = [day, float(h), 'maintenance invoice (rules 3.2)']
    old = DATA / 'dvir_readings.json'                                 # November raw readings (11/2-11/22)
    n_raw = 0
    if old.exists():
        O = json.loads(old.read_text())
        for a, days in O['readings'].items():
            for day, vals in days.items():
                if not any(x[0] == day for x in S['raw'].get(a, [])):
                    S['raw'].setdefault(a, []).append([day, max(vals), 'nov-' + day]); n_raw += 1
    save_store(S)
    print(f'seeded {n_acc} validated readings, {n_inv + len(STORE_INVOICE)} invoice anchors, {n_raw} November raw readings')


# ------------------------------------------------------------------ fleets, ages (section 2, 4)
def fleet_of(r):
    t = r['template'] or ''
    if r['unit'] in NEVER:
        return None, 'permanent exclusion'
    if r['store'] in CLOSED_STORES:
        return None, 'store closed'
    if t in TMFL_TEMPLATES:
        return 'tmfl', None
    if 'Forklift' in t:
        return ('distribution' if r['store'] in DIST_LOCS else 'store'), None
    return None, 'not in fleet'


def age_years(orig, day):
    if not orig:
        return None
    return max(0.1, (d(day) - d(orig)).days / 365.25)


# ------------------------------------------------------------------ section 3-5: candidates and the consistent series
def candidates(a, raw, fleet, orig):
    """Raw readings -> candidate points [(date, value, kind, raw, note)] with offsets, decimal corrections and the
    implausible checks of section 4 rules 3-5 applied (section 5 step 1)."""
    cap = CAP[fleet]; hi_yr = 1200 if fleet == 'tmfl' else 2500
    pts, rej = [], []
    for day, val, src in raw:
        day = d(day); v = float(val); note = []
        if a in OFFSETS and day >= OFFSETS[a][0]:
            v += OFFSETS[a][1]; note.append(f'offset +{OFFSETS[a][1]:,.0f}')
        age = age_years(orig, day)
        if age is not None:
            too_high = v > 2500 * age or (fleet == 'tmfl' and v / age > 1000)
            if too_high:
                c = round(v / 10, 1)
                if 30 <= c / age <= hi_yr:
                    pts.append((day, c, 'decimal corrected', val, note + ['decimal corrected']))
                else:
                    rej.append((day, val, 'implausible_absolute'))
                continue
            if age > 1 and v < 10 * age:
                rej.append((day, val, 'implausible_low')); continue
        pts.append((day, v, 'dvir', val, note))
        if fleet == 'distribution':                                   # rule 2: distribution units may be decimal-corrected
            pts.append((day, round(v / 10, 1), 'decimal corrected', val, note + ['decimal corrected (rate)']))
    return pts, rej


def chain(points, cap, forced):
    """Longest chain in date order: each step drops <= 5 h and climbs <= cap h/day; forced points carry overwhelming
    weight (section 5). One point per day. -> list of chosen points."""
    pts = sorted(points, key=lambda p: (p[0], p[1]))
    n = len(pts)
    if not n:
        return []
    # forced (invoice / validated) points carry overwhelming weight; a decimal-corrected copy of a reading weighs a
    # little less than the reading as reported, so it is used only where the reported value cannot fit the series
    w = [1_000_000 if p[2] in forced else (0.9 if p[2] == 'decimal corrected' and 'decimal corrected (rate)' in p[4] else 1)
         for p in pts]
    best, prev = w[:], [-1] * n
    for j in range(n):
        for i in range(j):
            gap = (pts[j][0] - pts[i][0]).days
            if gap <= 0:
                continue
            rise = pts[j][1] - pts[i][1]
            if -DROP_TOL <= rise <= cap * gap and best[i] + w[j] > best[j]:
                best[j], prev[j] = best[i] + w[j], i
    j = max(range(n), key=lambda k: (best[k], pts[k][0]))
    out = []
    while j >= 0:
        out.append(pts[j]); j = prev[j]
    return out[::-1]


# ------------------------------------------------------------------ section 8: month-end values
def value_at(series, E, cap):
    """Reading on date E from accepted series [(date, value)]: exact, interpolate, extend; else None."""
    E = d(E)
    for p in series:
        if p[0] == E:
            return p[1], 'exact'
    before = [p for p in series if p[0] < E]; after = [p for p in series if p[0] > E]
    if before and after:
        b, a = before[-1], after[0]
        if (a[0] - b[0]).days <= 12 and (E - b[0]).days <= 6 and (a[0] - E).days <= 6:
            f = (E - b[0]).days / (a[0] - b[0]).days
            return b[1] + f * (a[1] - b[1]), 'interpolated'
    near = sorted([p for p in series if abs((p[0] - E).days) <= 4], key=lambda p: abs((p[0] - E).days))
    if near:
        r = near[0]
        win = [p for p in series if abs((p[0] - r[0]).days) <= 35]
        pace = 0.0
        if len(win) >= 2 and (win[-1][0] - win[0][0]).days > 0:
            pace = (win[-1][1] - win[0][1]) / (win[-1][0] - win[0][0]).days
        pace = min(max(pace, 0.0), cap)
        return r[1] + pace * (E - r[0]).days, 'extended'
    return None, None


def lifetime_avg(series, orig, as_of):
    """Section 7: projected hours at as_of ÷ age in months."""
    if not series or not orig:
        return None
    rd, rv = series[-1]
    m_read = max(0.5, (rd - d(orig)).days / DAYS_MONTH)
    proj = rv if rd == d(as_of) else rv + (rv / m_read) * ((d(as_of) - rd).days / DAYS_MONTH)
    m_asof = max(0.5, (d(as_of) - d(orig)).days / DAYS_MONTH)
    return proj / m_asof


# ------------------------------------------------------------------ monthly run
def month(ym, as_of=None, roster_path=None, xlsx=None):
    y, m = map(int, ym.split('-'))
    E = dt.date(y, m, calendar.monthrange(y, m)[1])
    as_of = d(as_of) if as_of else E
    first = dt.date(y, m, 1); prevE = first - dt.timedelta(days=1)
    S = load_store()
    R = json.loads(Path(roster_path or DATA / 'roster.json').read_text())
    roster = {r['unit']: r for r in R['units']}
    out, log = {}, []
    unknown = sorted(a for a in S['raw'] if a not in roster and any(d(x[0]) >= first for x in S['raw'][a]))
    for a, r in roster.items():
        fleet, why = fleet_of(r)
        has_raw = bool(S['raw'].get(a))
        if fleet is None:
            if has_raw and why == 'not in fleet':
                log.append([a, '', '', '', 'not in fleet', r['template']])
            continue
        if r['status'] not in ('Active', 'Loaner'):
            continue
        cap = CAP[fleet]; orig = r.get('origination')
        raw = [x for x in S['raw'].get(a, []) if d(x[0]) <= as_of]
        pts, rej = candidates(a, raw, fleet, orig)
        forced = set()
        if a in S['invoice']:
            iday, iv, isrc = S['invoice'][a]
            if d(iday) <= as_of:
                pts = [p for p in pts if p[0] != d(iday)] + [(d(iday), float(iv), 'invoice', iv, [isrc])]
                forced.add('invoice')
        if a in S['accepted_seed']:
            sday, sv, ssrc = S['accepted_seed'][a]
            if d(sday) <= as_of:
                pts = [p for p in pts if p[0] != d(sday)] + [(d(sday), float(sv), 'validated', sv, [ssrc])]
                forced.add('validated')
        ch = chain(pts, cap, forced)
        on = {(p[0], p[1]) for p in ch}
        for p in sorted(pts, key=lambda p: p[0]):
            if p[0] < first or p[2] in ('invoice', 'validated'):
                continue
            if (p[0], p[1]) in on:
                log.append([a, p[0].isoformat(), p[3], p[1], 'accepted', '; '.join(p[4])])
            elif p[2] == 'dvir' or not any(q[0] == p[0] and (q[0], q[1]) in on for q in pts):
                if p[2] == 'decimal corrected' and any(q[0] == p[0] and q[2] == 'dvir' for q in pts):
                    continue                                          # its uncorrected twin is logged
                prev_ = [q for q in ch if q[0] < p[0]]
                code = 'not_on_consistent_series'
                if prev_:
                    gap = max(1, (p[0] - prev_[-1][0]).days)
                    if p[1] < prev_[-1][1] - DROP_TOL:
                        code = 'backward_meter'
                    elif (p[1] - prev_[-1][1]) / gap > cap:
                        code = 'implausible_rate'
                log.append([a, p[0].isoformat(), p[3], '', code, ''])
        for day, val, code in rej:
            if day >= first:
                log.append([a, day.isoformat(), val, '', code, ''])
        series = [(p[0], p[1]) for p in ch]
        endv, how_e = value_at(series, as_of, cap)
        prevv, how_p = value_at(series, prevE, cap)
        lavg = lifetime_avg(series, orig, as_of)
        days_in_month = (as_of - first).days + 1
        r_out = dict(fleet=fleet, template=r['template'], location=r['billed_to'], store=r['store'],
                     prior_month_end=None if prevv is None else round(prevv, 1), prior_how=how_p,
                     month_end=None if endv is None else round(endv, 1), month_end_how=how_e,
                     current=[series[-1][0].isoformat(), series[-1][1]] if series else None,
                     lifetime_avg=None if lavg is None else round(lavg, 1), accepted_in_month=sum(1 for p in ch if p[0] >= first),
                     rejected_in_month=sum(1 for x in log if x[0] == a and x[4] not in ('accepted',) and x[1] >= first.isoformat()))
        hours, status, basis = None, None, None
        if endv is not None and prevv is not None:
            h = endv - prevv
            if -1 <= h <= cap * 31:
                hours, status, basis = round(max(h, 0.0), 1), 'actual', f'DVIR month-end ({how_p} → {how_e})'
        if hours is None:
            status = 'estimate'
            if lavg is not None:
                # prorate partial months in service
                o = d(orig) if orig else None
                frac = 1.0
                if o and o > first:
                    frac = max(0.0, ((E - o).days + 1) / E.day)
                frac *= days_in_month / E.day if as_of < E else 1.0
                hours, basis = round(lavg * frac, 1), 'unit lifetime average'
            else:
                basis = 'TMFL fleet average' if fleet == 'tmfl' else 'no readings'
        r_out.update(hours=hours, status=status, basis=basis)
        # section 9 flags
        fl = []
        if status == 'actual' and hours == 0 and (lavg or 0) > 5:
            fl.append('0 hours this month with a normal lifetime average')
        if status == 'actual' and lavg and hours > 3 * lavg and hours > 60:
            fl.append('over 3× monthly average')
        if series and (as_of - series[-1][0]).days > 7:
            fl.append(f'stale: last accepted {series[-1][0]:%m/%d}')
        if fleet == 'tmfl' and r_out['rejected_in_month'] >= 3 and r_out['accepted_in_month'] == 0:
            fl.append('UNRESOLVED — needs an invoice reading')
        elif r_out['rejected_in_month'] >= 3:
            fl.append(f"{r_out['rejected_in_month']} readings rejected: get an invoice reading")
        r_out['flags'] = fl
        out[a] = r_out
    # TMFL fleet average for units with nothing at all
    tm = [v['lifetime_avg'] for v in out.values() if v['fleet'] == 'tmfl' and v['lifetime_avg'] is not None]
    tavg = round(sum(tm) / len(tm), 1) if tm else 18.3
    for v in out.values():
        if v['hours'] is None and v['basis'] == 'TMFL fleet average':
            v['hours'] = round(tavg * (((as_of - first).days + 1) / E.day if as_of < E else 1.0), 1)
    days_in = sorted(k for k in S['files'] if k[:7] == ym)
    meta = dict(month=ym, as_of=as_of.isoformat(), month_to_date=as_of < E, source='hour_meter',
                file=f"DVIR daily reports {len(days_in)} days, {days_in[0][5:] if days_in else ''} to {days_in[-1][5:] if days_in else ''}",
                rules='docs/hour_meter_reading_rules.md', dvir_days=sorted(k for k in S['files'] if k[:7] == ym),
                tmfl_fleet_avg=tavg, unknown_assets=unknown, built=dt.date.today().isoformat())
    dest = DATA / 'hours' / f'{ym}.json'
    dest.parent.mkdir(exist_ok=True)
    units = {a: dict(hours=v['hours'], status=v['status'], basis=v['basis'], fleet=v['fleet'], template=v['template'],
                     location=v['location'], detail=v) for a, v in out.items()}
    dest.write_text(json.dumps(dict(meta=meta, units=units), indent=1))
    with open(DATA / 'hours' / f'{ym}.log.csv', 'w', newline='') as fh:
        w = csv.writer(fh, lineterminator='\n'); w.writerow(['asset', 'date', 'reported', 'accepted', 'result', 'note'])
        w.writerows(sorted(log, key=lambda x: (x[0], x[1])))
    if xlsx:
        write_xlsx(xlsx, meta, out, log)
    return meta, out, log


def write_xlsx(path, meta, out, log):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook(); hdr = Font(bold=True, color='FFFFFF'); fill = PatternFill('solid', fgColor='415635')
    def sheet(ws, head, rows, num=()):
        ws.append(head)
        for c in ws[1]: c.font = hdr; c.fill = fill; c.alignment = Alignment(wrap_text=True, vertical='top')
        for r in rows: ws.append(r)
        for col in num:
            for c in ws[col][1:]: c.number_format = '#,##0.0'
        for c in ws[1]: ws.column_dimensions[c.column_letter].width = max(10, min(40, len(str(c.value)) + 3))
        ws.freeze_panes = 'B2'
    mon = calendar.month_name[int(meta['month'][5:])]
    ws = wb.active; ws.title = 'Summary'
    ws.append([f"Forklift & TMFL Hours – {mon} {meta['month'][:4]}" + (f" (month to date through {d(meta['as_of']):%m/%d})" if meta['month_to_date'] else '')])
    ws['A1'].font = Font(bold=True, size=14); ws.append(['Rules: hour_meter_reading_rules.md (12/27/2026). Sample – not billed.']); ws.append([])
    ws.append(['Fleet', 'Units', 'Actual', 'Estimate', 'Hours', 'Avg / unit', 'Flagged'])
    for c in ws[4]: c.font = Font(bold=True)
    names = {'store': 'Store forklifts', 'distribution': 'Distribution forklifts', 'tmfl': 'TMFLs'}
    for f in ('store', 'distribution', 'tmfl'):
        v = [x for x in out.values() if x['fleet'] == f]
        h = sum(x['hours'] or 0 for x in v)
        ws.append([names[f], len(v), sum(x['status'] == 'actual' for x in v), sum(x['status'] == 'estimate' for x in v),
                   round(h, 1), round(h / len(v), 1) if v else 0, sum(1 for x in v if x['flags'])])
    ws.append([]); ws.append([f"DVIR days loaded: {len(meta['dvir_days'])} ({', '.join(x[5:] for x in meta['dvir_days'])})"])
    ws.append([f"TMFL fleet average (units with no readings): {meta['tmfl_fleet_avg']} hrs/month"])
    ws.column_dimensions['A'].width = 26
    rows = []
    for a, v in sorted(out.items(), key=lambda kv: (kv[1]['fleet'], kv[1]['location'], kv[0])):
        rows.append([a, names[v['fleet']], v['template'], v['location'], v['prior_month_end'], v['prior_how'], v['month_end'],
                     v['month_end_how'], v['hours'], v['status'], v['basis'], v['lifetime_avg'], v['accepted_in_month'],
                     v['rejected_in_month'], v['current'][0] if v['current'] else None, '; '.join(v['flags'])])
    sheet(wb.create_sheet('By Unit'), ['Asset', 'Fleet', 'Template', 'Billed To', 'Prior Month-End', 'How', 'Month-End' if not meta['month_to_date'] else 'As-Of Value',
          'How', 'Hours', 'Status', 'Basis', 'Lifetime Avg / Mo', 'Accepted', 'Rejected', 'Last Accepted', 'Flags'], rows, num=('E', 'G', 'I', 'L'))
    sheet(wb.create_sheet('Flags'), ['Asset', 'Fleet', 'Template', 'Billed To', 'Flags'],
          [[a, names[v['fleet']], v['template'], v['location'], '; '.join(v['flags'])] for a, v in sorted(out.items()) if v['flags']])
    sheet(wb.create_sheet('Reading Log'), ['Asset', 'Date', 'Reported', 'Accepted', 'Result', 'Note'], sorted(log, key=lambda x: (x[0], x[1])))
    wb.save(path)


if __name__ == '__main__':
    ap = argparse.ArgumentParser(); sub = ap.add_subparsers(dest='cmd', required=True)
    a = sub.add_parser('ingest'); a.add_argument('files', nargs='+')
    b = sub.add_parser('month'); b.add_argument('ym'); b.add_argument('--as-of'); b.add_argument('--roster'); b.add_argument('--xlsx')
    c = sub.add_parser('seed'); c.add_argument('workbook')
    x = ap.parse_args()
    if x.cmd == 'ingest':
        ingest(x.files)
    elif x.cmd == 'seed':
        seed(x.workbook)
    else:
        meta, out, log = month(x.ym, x.as_of, x.roster, x.xlsx)
        c = collections.Counter((v['fleet'], v['status']) for v in out.values())
        print(json.dumps({k: meta[k] for k in ('month', 'as_of', 'month_to_date', 'tmfl_fleet_avg')}), dict(c))

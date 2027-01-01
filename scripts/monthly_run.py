"""Monthly flat-rate run: update the variable (maintenance) rates on the rolling 12 and bill the month just ended.

Run on the 1st (option B, user 11/23/2026): the run on the 1st of month N+1 bills month N. Rates come from the rolling
12 months ending with month N (Fexa spend from scripts/rolling12_spend.py) and are applied to month N's miles/hours.

Inputs (all in data/):
  rates_2027_locked.json   fixed charge by rate type, locked for 2027 (base + 0.40% buffer + registration + GPS + Lytx)
  roster.json              scripts/roster.py: who each unit bills to (Asset Location rule), status, template
  spend_r12.json           scripts/rolling12_spend.py: Fexa spend by unit and month for the 12-month window
  miles/YYYY-MM.json       scripts/geotab_miles.py
  hours/YYYY-MM.json       scripts/load_monthly_hours.py (user's workbook) or scripts/dvir_hours.py
  usage_history.json       miles/hours by unit and month (seeded from usage_2026.json + prior_miles.json; each run adds
                           the billed month)

Variable rates (same rules as the 2027 build):
  per mile / per hour   12-month Fexa spend / 12-month miles or hours of the type's units at flat-rate locations.
                        A unit-month counts only when it has usage (spend and usage both drop out otherwise), so a missing
                        reading never inflates the rate. Hour-rated units with no Dec 2025 reading use their own Jan-Oct
                        average month (as the build did); estimated hours count as usage.
  flat monthly          trailers, reach truck, scissor lifts: 12-month spend / active unit-months.
  held                  Pickup $0.14/mi and Car $0.09/mi (locked), 24' Conveyor $0.765/mi (held at its Jan-Oct rate);
                        small groups (1-3 flat-rate units: Van Trailer, Scissor Lift, Reach Truck, 3K/4K/10K Yard
                        Forklift, 16'/24' Van Body) held at the 2027 build rate (user, 12/1/2026);
                        16' Van Body borrows the 24' Van Body rate; unit 694028 is left out of the 24' Van Body rate.
  A type whose rolling 12 cannot be computed keeps its last rate (2027 build value on the first run), flagged.

Bill per unit (Active or Loaner, billed to a flat-rate location): locked fixed, shown as Base (the 0.40% buffer folded
in, user 12/2/2026) + Registration + GPS + Lytx, + variable rate x the month's miles/hours
(0 miles = fixed only), or + flat monthly maintenance. Totals by billed-to location.

History (never overwritten): data/history/YYYY-MM/ rates.json, billing_units.csv, billing_locations.csv, meta.json.
A month marked "sample" (Nov and Dec 2026 trial runs) can be re-run with --replace-sample; a billed month cannot.

Usage:
  python3 scripts/monthly_run.py 2026-11 --sample [--allow-partial] [--replace-sample] [--xlsx report.xlsx]
  python3 scripts/monthly_run.py seed      # build usage_history.json and the 2026 Jan-Oct old-billing history
  python3 scripts/monthly_run.py damages-from-old Flat_Rate_November_2026.xlsx 2026-11   # damage events -> data/damages

Damages (user, 12/2/2026): data/damages/YYYY-MM.json events (store, unit, description, amount) are billed as their own
line to the unit's billed-to location when $2,500 or more (smaller events are covered by the rate). From 2027 the
events come from a Fexa damage report (format to come).
"""
import sys, re, json, csv, argparse, calendar, datetime as dt, collections
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / 'data'
HIST = DATA / 'history'
EX = {'353', '355', '355CD', '356', '359', '489', '450', '950'}
COMBINE = {"24' TA Flatbed": "24' TA Flatbed & Slide", "24' TA Slide Flatbed": "24' TA Flatbed & Slide",
           'Truck Mounted Forklift': 'Truck Mounted Forklift & 4-Way',
           '4-Way Truck Mounted Forklift': 'Truck Mounted Forklift & 4-Way',
           'Tractor TA': 'Tractor (TA & SA)', 'Tractor SA': 'Tractor (TA & SA)'}
LOCKED_VAR = {'Pickup': 0.14, 'Car': 0.09, "24' Conveyor": 0.765}
# types with only 1-3 flat-rate units swing on one repair: held at the 2027 build rate all year (user, 12/1/2026)
HOLD_BUILD = {'Van Trailer', 'Scissor Lift', 'Reach Truck', '3K Yard Forklift', '4K Yard Forklift', '10K Yard Forklift',
              "16' Van Body", "24' Van Body"}
BORROW = {"16' Van Body": "24' Van Body"}
MAINT_EXCLUDE = {'694028'}
MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']


def rtype(template):
    return COMBINE.get(template, template)


def j(p):
    return json.loads(Path(p).read_text())


def window(ym):
    y, m = map(int, ym.split('-'))
    out = []
    for k in range(11, -1, -1):
        mm = m - k
        yy = y + (mm - 1) // 12
        mm = (mm - 1) % 12 + 1
        out.append(f'{yy}-{mm:02d}')
    return out


# ---------------------------------------------------------------- seed
def seed():
    """usage_history.json from usage_2026.json (Jan-Oct 2026) + prior_miles.json (Nov-Dec 2025), and the 2026 Jan-Oct
    old-program billing by location as history."""
    U, PM = j(DATA / 'usage_2026.json'), j(DATA / 'prior_miles.json')
    hist = {}
    for uid, store, tmpl, mask, vals, _ in U['units']:
        h = hist.setdefault(uid, {'template': tmpl, 'store': store, 'months': {}})
        for i, mon in enumerate(U['months']):
            ym = f'2026-{i + 1:02d}'
            active = mask[i] == '1'
            use = vals[i] if vals else None
            h['months'][ym] = dict(active=active, use=use)
    for uid, v in PM.items():
        h = hist.setdefault(uid, {'template': None, 'store': None, 'months': {}})
        for k, ym in (('nov', '2025-11'), ('dec', '2025-12')):
            if v.get(k):
                h['months'][ym] = dict(active=True, use=v[k], src='geotab')
    (DATA / 'usage_history.json').write_text(json.dumps(dict(meta=dict(seeded=dt.date.today().isoformat(),
        note='Jan-Oct 2026 from usage_2026.json (CPM report; hours Jan-Aug are lifetime-average estimates); '
             'Nov-Dec 2025 miles from Geotab (prior_miles.json). Each monthly run adds its month.'), units=hist),
        separators=(',', ':')))
    O = j(DATA / 'old_billing_2026.json')
    for i, mon in enumerate(O['months']):
        ym = f'2026-{i + 1:02d}'
        d = HIST / ym
        d.mkdir(parents=True, exist_ok=True)
        if (d / 'meta.json').exists():
            continue
        with open(d / 'billing_locations.csv', 'w', newline='') as fh:
            w = csv.writer(fh, lineterminator='\n'); w.writerow(['location', 'base', 'variable', 'camera', 'damages', 'total'])
            for s, v in sorted(O['stores'].items(), key=lambda x: (len(x[0]), x[0])):
                if s == '450':
                    continue                                   # straight P&L, never part of the flat rate
                b, va, c, dm = (v[k][i] for k in ('base', 'variable', 'camera', 'damages'))
                w.writerow([s, b, va, c, dm, round(b + va + c + dm, 2)])
        (d / 'meta.json').write_text(json.dumps(dict(month=ym, status='billed (2026 program)', source='old_billing_2026.json',
            note='2026 flat-rate files: base by asset class, $0.42/store mile, $36 Lytx camera, damages; 450 left out'), indent=1))
    print(f'usage_history.json: {len(hist)} units; history seeded for 2026-01..2026-{len(O["months"]):02d}')


# ---------------------------------------------------------------- rates
def unit_usage(hist, uid, ym, meas):
    m = hist.get(uid, {}).get('months', {}).get(ym)
    if m and m.get('use') is not None and m['use'] > 0:
        return m['use']
    if meas == 'hour' and ym < '2026-01':                     # no hour readings before 2026: unit's own average month
        vals = [x['use'] for k, x in hist.get(uid, {}).get('months', {}).items()
                if k.startswith('2026') and x.get('use')]
        return sum(vals) / len(vals) if vals else 0
    return 0


def unit_active(hist, roster, uid, ym, spend):
    m = hist.get(uid, {}).get('months', {}).get(ym)
    if m is not None:
        return bool(m.get('active')) or spend > 0
    jan = hist.get(uid, {}).get('months', {}).get('2026-01', {}).get('active')
    if ym < '2026-01':
        return bool(spend) or bool(jan)
    r = roster.get(uid)
    return bool(spend) or bool(r and r['status'] in ('Active', 'Loaner'))


def compute_rates(ym, locked, roster, spend, hist, prev, skip_latest=False):
    W = window(spend['window'][1])
    if spend['window'] != [W[0], W[-1]]:
        sys.exit(f"spend window {spend['window']} is not 12 months")
    if skip_latest:                       # the billed month's invoices are still coming in on the 1st: leave it out of
        W = W[:-1]                        # the rate (spend and usage both), so the rate rests on 11 complete months
    S = spend['units']
    # template and store for every unit seen anywhere
    info = {}
    for uid, h in hist.items():
        info[uid] = dict(t=h.get('template'), s=h.get('store'))
    for uid, v in S.items():
        info.setdefault(uid, dict(t=v.get('tmpl'), s=None))
        info[uid]['t'] = info[uid]['t'] or v.get('tmpl')
    for uid, r in roster.items():
        info[uid] = dict(t=r['template'], s=r['billed_to'])              # current roster wins
    acc = collections.defaultdict(lambda: dict(spend=0.0, use=0.0, unit_months=0, units=set(), dropped_months=0))
    for uid, x in info.items():
        t = rtype(x['t'] or '')
        if t not in locked or x['s'] in EX or x['s'] is None or uid in MAINT_EXCLUDE:
            continue
        L = locked[t]
        sp = S.get(uid, {}).get('months', {})
        a = acc[t]
        for m in W:
            s = sp.get(m, 0.0)
            if L['per']:
                u = unit_usage(hist, uid, m, L['per'])
                if u > 0:
                    a['spend'] += s; a['use'] += u; a['unit_months'] += 1; a['units'].add(uid)
                elif s > 0:
                    a['dropped_months'] += 1
            else:
                if unit_active(hist, roster, uid, m, s):
                    a['spend'] += s; a['unit_months'] += 1; a['units'].add(uid)
    rates = {}
    for t, L in locked.items():
        a = acc.get(t)
        p = (prev or {}).get(t, {})
        last_var = p.get('variable_rate', L['variable_rate'])
        last_flat = p.get('flat_maint', L['flat_maint'])
        r = dict(rate_class=L['rate_class'], fixed=L['fixed'], components=L.get('components'), per=L['per'], build_variable=L['variable_rate'],
                 build_flat=L['flat_maint'], units=len(a['units']) if a else 0,
                 spend_12=round(a['spend'], 2) if a else 0, use_12=round(a['use'], 1) if a else 0,
                 unit_months=a['unit_months'] if a else 0, dropped_months=a['dropped_months'] if a else 0, note=None)
        if L['per']:
            if t in HOLD_BUILD:
                r['variable_rate'], r['note'] = L['variable_rate'], 'small group: held at 2027 build rate'
            elif t in LOCKED_VAR:
                r['variable_rate'], r['note'] = LOCKED_VAR[t], 'locked' if t != "24' Conveyor" else 'held at Jan-Oct rate'
            elif a and a['use'] > 0:
                r['variable_rate'] = round(a['spend'] / a['use'], 4)
            else:
                r['variable_rate'], r['note'] = last_var, 'no usable data: last rate kept'
            r['flat_maint'] = 0.0
        else:
            r['variable_rate'] = None
            if t in HOLD_BUILD:
                r['flat_maint'], r['note'] = L['flat_maint'], 'small group: held at 2027 build rate'
            elif a and a['unit_months']:
                r['flat_maint'] = round(a['spend'] / a['unit_months'], 2)
            else:
                r['flat_maint'], r['note'] = last_flat, 'no usable data: last rate kept'
        rates[t] = r
    for t, src in BORROW.items():
        if t in HOLD_BUILD:
            continue
        rates[t]['variable_rate'] = rates[src]['variable_rate']
        rates[t]['note'] = f'borrows {src}'
    return rates


# ---------------------------------------------------------------- billing
def bill(ym, rates, roster, miles, hours):
    rows = []
    for uid, r in roster.items():
        if not r['charge'] or r['status'] not in ('Active', 'Loaner'):
            continue
        t = rtype(r['template'])
        R = rates[t]
        use, basis = None, None
        if R['per'] == 'mile':
            m = miles['units'].get(uid)
            use, basis = (m['miles'], 'geotab') if m else (0.0, 'no geotab row')
            if use == 0 and m:
                basis = 'geotab: 0 miles'
            var = round(R['variable_rate'] * use, 2)
        elif R['per'] == 'hour':
            h = hours['units'].get(uid)
            if h is None or h.get('hours') is None:
                use, basis = 0.0, 'no hours'
            else:
                use, basis = h['hours'], h['status'] + (f" ({h['basis']})" if h.get('basis') and h['status'] != 'actual' else '')
            var = round(R['variable_rate'] * use, 2)
        else:
            var, basis = R['flat_maint'], 'flat monthly'
        C = R.get('components') or dict(base_incl_buffer=R['fixed'], registration=0, gps=0, lytx=0)
        rows.append(dict(unit=uid, template=r['template'], rate_type=t, store=r['store'], billed_to=r['billed_to'],
                         rule=r['rule'], status=r['status'], base=C['base_incl_buffer'], registration=C['registration'],
                         gps=C['gps'], lytx=C['lytx'], fixed=R['fixed'], per=R['per'],
                         rate=R['variable_rate'] if R['per'] else R['flat_maint'], usage=use, usage_basis=basis,
                         variable=var, total=round(R['fixed'] + var, 2)))
    return rows


def write_history(ym, rates, rows, meta, replace_sample, damages=()):
    d = HIST / ym
    if (d / 'meta.json').exists():
        old = j(d / 'meta.json')
        if not (old.get('status') == 'sample' and replace_sample):
            sys.exit(f'{ym} already in history ({old.get("status")}); history is never overwritten'
                     + (' (use --replace-sample to re-run a sample month)' if old.get('status') == 'sample' else ''))
    d.mkdir(parents=True, exist_ok=True)
    (d / 'rates.json').write_text(json.dumps(rates, indent=1))
    with open(d / 'billing_units.csv', 'w', newline='') as fh:
        w = csv.DictWriter(fh, fieldnames=list(rows[0]), lineterminator='\n'); w.writeheader(); w.writerows(rows)
    loc = collections.defaultdict(lambda: [0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0])
    # units, fixed, variable, flat-rate total, damages, base (incl. buffer), registration, GPS, Lytx
    for r in rows:
        x = loc[r['billed_to']]; x[0] += 1; x[1] += r['fixed']; x[2] += r['variable']; x[3] += r['total']
        x[5] += r['base']; x[6] += r['registration']; x[7] += r['gps']; x[8] += r['lytx']
    for e in damages:
        if e['billed']:
            loc[e['location']][4] += e['amount']
    with open(d / 'billing_locations.csv', 'w', newline='') as fh:
        w = csv.writer(fh, lineterminator='\n')
        w.writerow(['location', 'units', 'base', 'registration', 'gps', 'lytx', 'fixed', 'maintenance', 'flat_rate_total',
                    'damages', 'total'])
        for k in sorted(loc, key=lambda s: (len(s), s)):
            v = loc[k]
            w.writerow([k, v[0], round(v[5], 2), round(v[6], 2), round(v[7], 2), round(v[8], 2), round(v[1], 2), round(v[2], 2),
                        round(v[3], 2), round(v[4], 2), round(v[3] + v[4], 2)])
    with open(d / 'damages.csv', 'w', newline='') as fh:
        w = csv.writer(fh, lineterminator='\n'); w.writerow(['location', 'store', 'unit', 'description', 'amount', 'billed', 'note'])
        for e in damages:
            w.writerow([e['location'], e['store'], e['unit'], e['description'], e['amount'], e['billed'], e['note'] or ''])
    (d / 'meta.json').write_text(json.dumps(meta, indent=1))
    return loc


def add_usage(ym, hist_doc, roster, miles, hours):
    H = hist_doc['units']
    for uid, m in miles['units'].items():
        h = H.setdefault(uid, {'template': m['template'], 'store': m['billed_to'], 'months': {}})
        h['months'][ym] = dict(active=True, use=m['miles'], src='geotab')
    for uid, x in hours['units'].items():
        if x.get('hours') is None:
            continue
        r = roster.get(uid, {})
        h = H.setdefault(uid, {'template': r.get('template') or x.get('template'), 'store': r.get('billed_to'), 'months': {}})
        h['months'][ym] = dict(active=True, use=x['hours'], src=x['status'])
    (DATA / 'usage_history.json').write_text(json.dumps(hist_doc, separators=(',', ':')))


def archive_spend(spend):
    """Merge a rolling12_spend.py result into data/spend_archive.json (month -> unit -> $). Fexa caps the report at
    365 days and invoices for the newest month are still being entered on the 1st, so the newest month is stored as
    partial; a later report's figures replace an earlier one's for every month it covers."""
    f = DATA / 'spend_archive.json'
    A = j(f) if f.exists() else {'months': {}, 'partial': [], 'sources': {}}
    win = window(spend['window'][1])
    run = str(spend.get('run') or '')
    use = win if run.endswith('-01') or win[0] not in A['months'] else win[1:]
    # Fexa's 365-day filter starts on the send date: a report sent after the 1st has only part of its oldest month,
    # so that month keeps the archive's (complete) figures
    for m in use:
        A['months'][m] = {u: v['months'][m] for u, v in spend['units'].items() if v['months'].get(m)}
        A['sources'][m] = spend.get('run')
    A['partial'] = [m for m in A['partial'] if m not in win] + [win[-1]]
    A.setdefault('templates', {}).update({u: v.get('tmpl') for u, v in spend['units'].items() if v.get('tmpl')})
    f.write_text(json.dumps(A, separators=(',', ':')))
    return A


def lagged_spend(ym, A):
    """Spend for the 12 complete months ending the month before ym, in spend_r12.json's shape."""
    y, m = map(int, ym.split('-'))
    prev = f'{y - (m == 1)}-{(m - 2) % 12 + 1:02d}'
    W = window(prev)
    miss = [k for k in W if k not in A['months']]
    part = [k for k in W if k in A['partial']]
    if miss or part:
        sys.exit(f'spend archive cannot give 12 complete months {W[0]}..{W[-1]}: missing {miss}, partial {part}')
    units = {}
    for k in W:
        for u, v in A['months'][k].items():
            units.setdefault(u, {'tmpl': A.get('templates', {}).get(u), 'months': {}})['months'][k] = v
    return {'window': [W[0], W[-1]], 'run': f"archive ({', '.join(sorted(set(A['sources'][k] for k in W)))})",
            'units': units, 'log': {}}


DAMAGE_MIN = 2500.0      # damage events of $2,500 or more bill to the store; those below are in the rate (11/18/2026;
                         # 1/1/2027: the 2027 source is a Fexa damage report, filtered here, nothing below $2,500)


def damages_from_old(path, ym):
    """Pull the DAMAGES lines (Store, Asset Number, description, Charge) from a monthly flat-rate file's Data Detail
    sheet into data/damages/YYYY-MM.json."""
    import openpyxl
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True)['Data Detail']
    it = ws.iter_rows(values_only=True)
    h = [str(x).strip() if x else x for x in next(it)]
    iS, iA, iC, iCh = (h.index(x) for x in ('Store', 'Asset Number', 'Asset Class', 'Charge'))
    ev = []
    for r in it:
        if r[iC] and 'DAMAGE' in str(r[iC]).upper() and isinstance(r[iCh], (int, float)):
            ev.append(dict(store=str(r[iS]).lstrip('0') or str(r[iS]), unit=str(r[iA]).split('.')[0],
                           description=str(r[iC]).replace('DAMAGES - ', '').strip(), amount=round(r[iCh], 2)))
    (DATA / 'damages').mkdir(exist_ok=True)
    (DATA / 'damages' / f'{ym}.json').write_text(json.dumps(dict(source=Path(path).name, events=ev), indent=1))
    print(f'{len(ev)} damage events, ${sum(e["amount"] for e in ev):,.2f} -> data/damages/{ym}.json')


def load_damages(ym, roster):
    f = DATA / 'damages' / f'{ym}.json'
    if not f.exists():
        return []
    out = []
    for e in j(f)['events']:
        r = roster.get(e['unit'])
        loc = r['billed_to'] if r else e['store']
        out.append(dict(e, location=loc, billed=e['amount'] >= DAMAGE_MIN,
                        note=None if e['amount'] >= DAMAGE_MIN else f'below ${DAMAGE_MIN:,.0f}: covered by the rate'))
    return out


def previous_rates(ym):
    ms = sorted(p.name for p in HIST.glob('*') if (p / 'rates.json').exists() and p.name < ym)
    return j(HIST / ms[-1] / 'rates.json') if ms else None


def location_names():
    """Location number -> name, from the roster (store names; department names for code-billed locations)."""
    names = {}
    for r in j(DATA / 'roster.json')['units']:
        names.setdefault(r['store'], r['store_name'])
        if r['rule'] in ('code', 'region') and r['billed_to'] not in names:
            nm = re.sub(r'^\s*\d{3,4}\s*', '', str(r['asset_location'])).split(' - ')[0].strip()
            names[r['billed_to']] = nm or r['billed_to']
    return names


def short_basis(b):
    b = str(b or '')
    if b.startswith('geotab: 0'): return 'Geotab: 0 mi'
    if b.startswith('geotab'): return 'Geotab'
    if b.startswith('actual'): return 'DVIR actual'
    if b.startswith('estimate'): return 'Est. (lifetime avg)'
    if b.startswith('no usage'): return 'No usage expected'
    return b


def by_location_sheet(ws, rows, loc, damages, hdr, fill):
    """One bold row per location with its totals; its assets (and damage events) are grouped underneath, collapsed,
    so Excel's +/- toggle at the location row opens that location's charges for the month."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    names = location_names()
    head = ['Location / Unit', 'Name / Template', 'Rate Type', 'Units', 'Miles / Hours', 'Usage Basis', 'Base',
            'Registration', 'GPS', 'Lytx', 'Maintenance', 'Flat Rate Total', 'Damages', 'Total Billed']
    ws.append(head)
    for c in ws[1]:
        c.font = hdr; c.fill = fill; c.alignment = Alignment(wrap_text=True, vertical='top')
    ws.sheet_properties.outlinePr.summaryBelow = False          # the toggle sits on the location row
    loc_font, loc_fill = Font(bold=True), PatternFill('solid', fgColor='EEF1EA')
    kid_font = Font(color='444444', size=10)
    top = Border(top=Side(style='thin', color='C9CFC2'))
    by_loc = collections.defaultdict(list)
    for r in rows:
        by_loc[r['billed_to']].append(r)
    dm = collections.defaultdict(list)
    for e in damages:
        if e['billed']:
            dm[e['location']].append(e)
    for k in sorted(loc, key=lambda s: (len(s), s)):
        v = loc[k]
        ws.append([k, names.get(k, ''), None, v[0], None, None, round(v[5], 2), round(v[6], 2), round(v[7], 2), round(v[8], 2),
                   round(v[2], 2), round(v[3], 2), round(v[4], 2) or None, round(v[3] + v[4], 2)])
        for c in ws[ws.max_row]:
            c.font = loc_font; c.fill = loc_fill; c.border = top
        for r in sorted(by_loc.get(k, []), key=lambda r: (r['rate_type'], r['unit'])):
            unit_use = None if r['per'] is None else r['usage']
            ws.append([r['unit'], r['template'], r['rate_type'], None, unit_use,
                       ('flat monthly' if r['per'] is None else
                        f"{short_basis(r['usage_basis'])} · ${r['rate']:,.4f}/{'mi' if r['per'] == 'mile' else 'hr'}"),
                       r['base'], r['registration'], r['gps'], r['lytx'], r['variable'], r['total'], None, r['total']])
            rd = ws.row_dimensions[ws.max_row]; rd.outlineLevel = 1; rd.hidden = True
            for c in ws[ws.max_row]:
                c.font = kid_font
            ws.cell(ws.max_row, 1).alignment = Alignment(indent=2)
        for e in dm.get(k, []):
            ws.append([e['unit'], f"Damage: {e['description']}", None, None, None, None, None, None, None, None, None, None,
                       e['amount'], e['amount']])
            rd = ws.row_dimensions[ws.max_row]; rd.outlineLevel = 1; rd.hidden = True
            for c in ws[ws.max_row]:
                c.font = kid_font
            ws.cell(ws.max_row, 1).alignment = Alignment(indent=2)
    tot = [sum(v[i] for v in loc.values()) for i in range(9)]
    ws.append(['Total', None, None, tot[0], None, None, round(tot[5], 2), round(tot[6], 2), round(tot[7], 2), round(tot[8], 2),
               round(tot[2], 2), round(tot[3], 2), round(tot[4], 2), round(tot[3] + tot[4], 2)])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True); c.border = Border(top=Side(style='medium', color='415635'))
    for col in 'GHIJKLMN':
        for c in ws[col][1:]:
            c.number_format = '$#,##0.00'
    for c in ws['E'][1:]:
        c.number_format = '#,##0.0'
    widths = dict(A=16, B=30, C=26, D=7, E=12, F=27, G=13, H=13, I=10, J=10, K=13, L=15, M=12, N=15)
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'C2'


def xlsx_report(path, ym, rates, rows, loc, meta, damages=()):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook()
    hdr = Font(bold=True, color='FFFFFF'); fill = PatternFill('solid', fgColor='415635')
    def sheet(ws, head, data, money=(), widths=None):
        ws.append(head)
        for c in ws[1]: c.font = hdr; c.fill = fill; c.alignment = Alignment(wrap_text=True, vertical='top')
        for r in data: ws.append(r)
        for col in money:
            for c in ws[col][1:]: c.number_format = '$#,##0.00'
        for i, c in enumerate(ws[1], 1):
            ws.column_dimensions[c.column_letter].width = (widths or {}).get(i, max(10, min(38, len(str(c.value)) + 4)))
        ws.freeze_panes = 'B2'
    ws = wb.active; ws.title = 'Summary'
    ws.append([f'Fleet Flat Rate – {MON[int(ym[5:]) - 1]} {ym[:4]}']); ws['A1'].font = Font(bold=True, size=14)
    ws.append(['Status: ' + ('test run in the 2027 production format – not billed, not distributed' if meta['status'] == 'sample'
                             else 'billed')])
    ws.append([f"Maintenance rates: {meta['window'][0]} to {meta['window'][1]} ({meta['rate_basis']}); fixed charges locked at 2027 build values"])
    for w in meta.get('warnings', []): ws.append([f'Warning: {w}'])
    ws.append(['By Location: use the + beside each location row to list its assets and their charges for the month.'])
    ws.append([])
    ws.append(['Units billed', len(rows)])
    ws.append(['Base', sum(r['base'] for r in rows)]); ws.append(['Registration', sum(r['registration'] for r in rows)])
    ws.append(['GPS', sum(r['gps'] for r in rows)]); ws.append(['Lytx', sum(r['lytx'] for r in rows)])
    ws.append(['Maintenance', sum(r['variable'] for r in rows)]); ws.append(['Flat rate total', sum(r['total'] for r in rows)])
    ws.append([f'Damages (events ${DAMAGE_MIN:,.0f} and over)', sum(e['amount'] for e in damages if e['billed'])])
    ws.append(['Total billed', sum(r['total'] for r in rows) + sum(e['amount'] for e in damages if e['billed'])])
    ws.cell(ws.max_row, 1).font = Font(bold=True)
    for r in ws.iter_rows(min_row=ws.max_row - 7, max_row=ws.max_row):
        r[1].number_format = '$#,##0.00'
    ws.column_dimensions['A'].width = 28; ws.column_dimensions['B'].width = 16
    by_location_sheet(wb.create_sheet('By Location'), rows, loc, damages, hdr, fill)
    if damages:
        sheet(wb.create_sheet('Damages'), ['Location', 'Unit', 'Description', 'Amount', 'Billed to Store', 'Note'],
              [[e['location'], e['unit'], e['description'], e['amount'], 'Yes' if e['billed'] else 'No', e['note']]
               for e in damages], money=('D',))
        wb['Damages'].column_dimensions['C'].width = 55
    sheet(wb.create_sheet('Rates'), ['Rate Type', 'Class', 'Base / Mo', 'Registration / Mo', 'GPS / Mo', 'Lytx / Mo',
          'Fixed / Mo (locked)', 'Per', 'Variable Rate (this month)',
          'Variable Rate (2027 build)', 'Flat Maint / Mo (this month)', 'Flat Maint / Mo (2027 build)', 'Units in Rate',
          '12-mo Spend', '12-mo Miles / Hours', 'Unit-Months', 'Note'],
          [[t, r['rate_class'], *((r.get('components') or {}).get(k) for k in ('base_incl_buffer', 'registration', 'gps', 'lytx')),
            r['fixed'], r['per'], r['variable_rate'], r['build_variable'], r['flat_maint'] if not r['per'] else None,
            r['build_flat'] if not r['per'] else None, r['units'], r['spend_12'], r['use_12'] or None, r['unit_months'], r['note']]
           for t, r in sorted(rates.items())], money=('C', 'D', 'E', 'F', 'G', 'K', 'L', 'N'))
    for col in ('I', 'J'):
        for c in wb['Rates'][col][1:]: c.number_format = '$0.0000'
    sheet(wb.create_sheet('By Unit'), ['Unit', 'Template', 'Rate Type', 'Store', 'Billed To', 'Billing Rule', 'Status',
          'Base', 'Registration', 'GPS', 'Lytx', 'Per', 'Rate', 'Miles / Hours', 'Usage Basis', 'Maintenance', 'Total'],
          [[r['unit'], r['template'], r['rate_type'], r['store'], r['billed_to'], r['rule'], r['status'], r['base'],
            r['registration'], r['gps'], r['lytx'], r['per'], r['rate'], r['usage'], r['usage_basis'], r['variable'], r['total']]
           for r in sorted(rows, key=lambda r: ((len(r['billed_to']), r['billed_to']), r['rate_type'], r['unit']))],
          money=('H', 'I', 'J', 'K', 'P', 'Q'))
    wb.save(path)


def run(ym, sample, allow_partial, replace_sample, xlsx, same_month=False):
    locked = j(DATA / 'rates_2027_locked.json')['types']
    roster = {r['unit']: r for r in j(DATA / 'roster.json')['units']}
    spend = j(DATA / 'spend_r12.json')
    A = archive_spend(spend)
    if not same_month:                                     # rates on the 12 complete months ending the month before
        spend = lagged_spend(ym, A)
    miles, hours = j(DATA / 'miles' / f'{ym}.json'), j(DATA / 'hours' / f'{ym}.json')
    hist_doc = j(DATA / 'usage_history.json')
    warnings = []
    if not miles['meta'].get('complete'):
        msg = miles['meta'].get('note') or 'miles report does not cover the full month'
        if not allow_partial:
            sys.exit(f'Stopped: {msg}. Re-pull the Geotab report for the full month, or pass --allow-partial.')
        warnings.append(msg)
    if spend.get('log', {}).get('warning_empty_months'):
        warnings.append(f"Fexa spend has empty months: {spend['log']['warning_empty_months']}")
    add_usage(ym, hist_doc, roster, miles, hours)                 # the billed month joins the rolling 12
    rates = compute_rates(ym, locked, roster, spend, hist_doc['units'], (previous_rates(ym) or {}))
    rows = bill(ym, rates, roster, miles, hours)
    est = sum(1 for r in rows if r['per'] == 'hour' and not str(r['usage_basis']).startswith('actual'))
    if est:
        warnings.append(f'{est} hour-rated units billed on estimated hours')
    meta = dict(month=ym, status='sample' if sample else 'billed', run=dt.datetime.now().isoformat(timespec='seconds'),
                window=spend['window'], rate_basis='same month (newest month partial)' if same_month else
                '12 complete months ending the month before (spend archive)', spend_file=spend.get('run'), miles_file=miles['meta']['file'],
                hours_file=hours['meta'].get('file'), roster_file=j(DATA / 'roster.json')['meta']['file'],
                units=len(rows), total=round(sum(r['total'] for r in rows), 2), warnings=warnings)
    dmg = load_damages(ym, roster)
    meta['damages'] = round(sum(e['amount'] for e in dmg if e['billed']), 2)
    meta['total_with_damages'] = round(meta['total'] + meta['damages'], 2)
    loc = write_history(ym, rates, rows, meta, replace_sample, dmg)
    if xlsx:
        xlsx_report(xlsx, ym, rates, rows, loc, meta, dmg)
    print(json.dumps(meta, indent=1))
    return meta


if __name__ == '__main__':
    if len(sys.argv) > 1 and sys.argv[1] == 'seed':
        seed(); sys.exit()
    if len(sys.argv) > 1 and sys.argv[1] == 'damages-from-old':
        damages_from_old(sys.argv[2], sys.argv[3]); sys.exit()
    ap = argparse.ArgumentParser()
    ap.add_argument('ym'); ap.add_argument('--sample', action='store_true'); ap.add_argument('--allow-partial', action='store_true')
    ap.add_argument('--replace-sample', action='store_true'); ap.add_argument('--xlsx')
    ap.add_argument('--same-month', action='store_true', help='old basis: rolling 12 ending with the billed month')
    a = ap.parse_args()
    run(a.ym, a.sample, a.allow_partial, a.replace_sample, a.xlsx, a.same_month)

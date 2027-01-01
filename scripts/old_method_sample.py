"""Model what the 2026 (old) flat-rate program would bill for a month, and compare it with the new-method run.

Old program (2026 monthly flat-rate files, data/old_billing_2026.json): a fixed base per unit by asset class (it already
folds in average maintenance; no hourly charge), $0.42 x all road miles (trucks, tractors, pickups) rolled up by
location, and $36 per Lytx camera; damages were separate line items and are left out here (like-for-like).

Model for month M (user, 12/1/2026):
  base      each billed unit's October 2026 base; a unit not in the October file takes the October average base of its
            template (flagged)
  mileage   $0.42 x the month's Geotab miles of road units, by billed-to location; locations with no mileage charge in
            October (730, 735, 762) stay exempt
  cameras   each location's October camera count x $36
Billing location: the Asset Location rule (data/roster.json billed_to), the same reassignment a manual old-program run
would make. Units: Active/Loaner units at flat-rate locations, as in the new run.

Usage: python3 scripts/old_method_sample.py 2026-11 --xlsx Old_vs_New_2026-11.xlsx
"""
import sys, csv, json, argparse, collections, statistics as st
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / 'data'
OLD_MILE = 0.42
CAM = 36


def j(p):
    return json.loads(Path(p).read_text())


def model(ym):
    O = j(DATA / 'old_billing_2026.json')
    oct_i = O['months'].index('Oct')
    roster = [r for r in j(DATA / 'roster.json')['units'] if r['charge'] and r['status'] in ('Active', 'Loaner')]
    miles = j(DATA / 'miles' / f'{ym}.json')['units']
    avg = collections.defaultdict(list)
    for uid, (s, t, cls, base) in O['assets'].items():
        if base[oct_i]:
            avg[t].append(base[oct_i])
    exempt = {s for s, v in O['stores'].items() if v['variable'][oct_i] == 0}
    cams = {s: v['camera'][oct_i] for s, v in O['stores'].items() if s != '450'}
    units, loc = [], collections.defaultdict(lambda: dict(units=0, base=0.0, miles=0.0, mileage=0.0, cameras=0.0))
    for r in roster:
        a = O['assets'].get(r['unit'])
        if a and a[3][oct_i]:
            base, note = a[3][oct_i], None
        else:
            base, note = round(st.mean(avg[r['template']]), 2), 'not in Oct file: Oct average for its template'
        m = miles.get(r['unit'], {}).get('miles', 0.0) or 0.0
        b = r['billed_to']
        mil = 0.0 if b in exempt else round(m * OLD_MILE, 2)
        units.append(dict(unit=r['unit'], template=r['template'], billed_to=b, old_base=base, miles=m, old_mileage=mil, note=note))
        L = loc[b]; L['units'] += 1; L['base'] += base; L['miles'] += m; L['mileage'] += mil
    for s, c in cams.items():
        if c:
            loc[s]['cameras'] = c
    return units, loc, exempt


def run(ym, xlsx):
    units, loc, exempt = model(ym)
    new_u = {r['unit']: r for r in csv.DictReader(open(DATA / 'history' / ym / 'billing_units.csv'))}
    new_l = {r['location']: r for r in csv.DictReader(open(DATA / 'history' / ym / 'billing_locations.csv'))}
    meta = j(DATA / 'history' / ym / 'meta.json')
    rows = []
    for k in sorted(set(loc) | set(new_l), key=lambda s: (len(s), s)):
        L = loc.get(k, dict(units=0, base=0, miles=0, mileage=0, cameras=0))
        n = new_l.get(k, {})
        old_t = L['base'] + L['mileage'] + L['cameras']
        new_f = float(n.get('fixed', 0) or 0); new_v = float(n.get('maintenance', n.get('variable', 0)) or 0)
        new_t = float(n.get('flat_rate_total', n.get('total', 0)) or 0)
        rows.append([k, L['units'], round(L['base'], 2), round(L['miles']), round(L['mileage'], 2), round(L['cameras'], 2),
                     round(old_t, 2), round(new_f, 2), round(new_v, 2), round(new_t, 2), round(new_t - old_t, 2),
                     (new_t / old_t - 1) if old_t else None])
    tot = [sum(r[i] for r in rows) for i in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10)]
    print(f"{ym} old method: base {tot[1]:,.0f} + mileage {tot[3]:,.0f} ({tot[2]:,.0f} mi) + cameras {tot[4]:,.0f} = {tot[5]:,.0f}")
    print(f"{ym} new method: fixed {tot[6]:,.0f} + variable {tot[7]:,.0f} = {tot[8]:,.0f}; difference {tot[9]:+,.0f} ({tot[8] / tot[5] - 1:+.1%})")
    st_rows = [r for r in rows if r[0].isdigit() and int(r[0]) <= 121]
    print(f"stores 1-121: old {sum(r[6] for r in st_rows):,.0f} new {sum(r[9] for r in st_rows):,.0f}")
    if xlsx:
        write_xlsx(xlsx, ym, rows, units, new_u, meta, exempt, tot)
    return rows, tot


def write_xlsx(path, ym, rows, units, new_u, meta, exempt, tot):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook()
    hdr = Font(bold=True, color='FFFFFF'); fill = PatternFill('solid', fgColor='415635')
    mon = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][int(ym[5:]) - 1]

    def sheet(ws, head, data, money=(), pct=(), num=()):
        ws.append(head)
        for c in ws[1]:
            c.font = hdr; c.fill = fill; c.alignment = Alignment(wrap_text=True, vertical='top')
        for r in data:
            ws.append(r)
        for col in money:
            for c in ws[col][1:]: c.number_format = '$#,##0.00'
        for col in pct:
            for c in ws[col][1:]: c.number_format = '0.0%'
        for col in num:
            for c in ws[col][1:]: c.number_format = '#,##0'
        for c in ws[1]:
            ws.column_dimensions[c.column_letter].width = max(11, min(30, len(str(c.value)) + 2))
        ws.freeze_panes = 'B2'

    ws = wb.active; ws.title = 'Summary'
    ws.append([f'Old vs New Flat Rate – {mon} {ym[:4]} (SAMPLE, not billed)']); ws['A1'].font = Font(bold=True, size=14)
    ws.append([])
    lines = [('Old method (2026 program, modeled)', None), ('Base (Oct 2026 rate per unit)', tot[1]),
             (f'Mileage ($0.42 x {tot[2]:,.0f} mi)', tot[3]), ('Lytx cameras ($36, Oct counts)', tot[4]),
             ('Old total', tot[5]), ('', None), ('New method (2027 rates)', None), ('Fixed (locked 2027)', tot[6]),
             ('Variable (maintenance)', tot[7]), ('New total', tot[8]), ('', None), ('Difference (new − old)', tot[9]),
             ('Difference %', tot[8] / tot[5] - 1)]
    for a, b in lines:
        ws.append([a, b])
        if isinstance(b, float) and 'Difference %' not in a:
            ws.cell(ws.max_row, 2).number_format = '$#,##0'
        if a.startswith(('Old method', 'New method', 'Old total', 'New total', 'Difference')):
            ws.cell(ws.max_row, 1).font = Font(bold=True)
    ws.cell(ws.max_row, 2).number_format = '0.0%'
    ws.append([])
    notes = ['Both methods bill each unit to its Asset Location (the same reassignment a manual old-program run makes).',
             f'Old method: October 2026 base per unit (it already includes average maintenance; no hourly charge); '
             f'$0.42 on all road miles; locations with no October mileage charge stay exempt ({", ".join(sorted(exempt))}); '
             'October camera counts. Damages left out of both sides.',
             f"New method: locked 2027 fixed charge + maintenance at {meta['window'][0]} to {meta['window'][1]} rates "
             f"({meta.get('rate_basis', '')}).", *[f'New-method note: {w}' for w in meta.get('warnings', [])],
             'Modeled stand-in: replace with the old program\'s actual November file when it comes in.']
    for n in notes:
        ws.append([n])
    ws.column_dimensions['A'].width = 44; ws.column_dimensions['B'].width = 16
    sheet(wb.create_sheet('By Location'), ['Location', 'Units', 'Old Base', 'Miles', 'Old Mileage $0.42', 'Old Cameras',
          'Old Total', 'New Fixed', 'New Variable', 'New Total', 'New − Old', 'Change %'], rows,
          money=('C', 'E', 'F', 'G', 'H', 'I', 'J', 'K'), pct=('L',), num=('D',))
    ur = []
    for u in sorted(units, key=lambda x: ((len(x['billed_to']), x['billed_to']), x['template'], x['unit'])):
        n = new_u.get(u['unit'], {})
        nt = float(n.get('total', 0) or 0)
        old_unit = u['old_base'] + u['old_mileage']
        ur.append([u['unit'], u['template'], u['billed_to'], u['old_base'], u['miles'] or None, u['old_mileage'] or None,
                   round(old_unit, 2), float(n.get('fixed', 0) or 0), float(n.get('variable', 0) or 0), nt,
                   round(nt - old_unit, 2), n.get('usage_basis'), u['note']])
    sheet(wb.create_sheet('By Unit'), ['Unit', 'Template', 'Billed To', 'Old Base', 'Miles', 'Old Mileage $0.42',
          'Old Total (excl. cameras)', 'New Fixed', 'New Variable', 'New Total', 'New − Old', 'New Usage Basis', 'Note'],
          ur, money=('D', 'F', 'G', 'H', 'I', 'J', 'K'), num=('E',))
    t = collections.defaultdict(lambda: [0, 0.0, 0.0, 0.0])
    for r in ur:
        x = t[r[1]]; x[0] += 1; x[1] += r[6]; x[2] += r[9]
    sheet(wb.create_sheet('By Template'), ['Template', 'Units', 'Old Total (excl. cameras)', 'New Total', 'New − Old',
          'Old Avg / Unit', 'New Avg / Unit'],
          [[k, v[0], round(v[1], 2), round(v[2], 2), round(v[2] - v[1], 2), round(v[1] / v[0], 2), round(v[2] / v[0], 2)]
           for k, v in sorted(t.items(), key=lambda kv: -kv[1][2])], money=('C', 'D', 'E', 'F', 'G'))
    wb.save(path)


def run_actual(ym, xlsx, a_file=None):
    """Compare the new-method run with the old program's ACTUAL file for the month (merged into old_billing_2026.json
    by build_old_billing.py --merge). Damages are shown but left out of the like-for-like difference."""
    O = j(DATA / 'old_billing_2026.json')
    mon = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][int(ym[5:]) - 1]
    i = O['months'].index(mon)
    new_u = {r['unit']: r for r in csv.DictReader(open(DATA / 'history' / ym / 'billing_units.csv'))}
    new_l = {r['location']: r for r in csv.DictReader(open(DATA / 'history' / ym / 'billing_locations.csv'))}
    meta = j(DATA / 'history' / ym / 'meta.json')
    _, mloc, _ = model(ym)
    roster = {r['unit']: r for r in j(DATA / 'roster.json')['units']}
    rows = []
    for k in sorted((set(O['stores']) - {'450'}) | set(new_l), key=lambda s: (len(s), s)):
        v = O['stores'].get(k)
        b, va, c, dm, mi = ((v[x][i] if v else 0) for x in ('base', 'variable', 'camera', 'damages', 'miles'))
        n = new_l.get(k, {})
        nf = float(n.get('fixed', 0) or 0); nv = float(n.get('maintenance', n.get('variable', 0)) or 0)
        nt = float(n.get('flat_rate_total', n.get('total', 0)) or 0)
        nd = float(n.get('damages', 0) or 0)
        old_t = b + va + c
        if not (old_t or nt or dm):
            continue
        rows.append([k, int(v['units'][i]) if v else 0, b, round(mi), va, c, round(old_t, 2), dm, nf, nv, nt,
                     round(nt - old_t, 2), (nt / old_t - 1) if old_t else None, round(mloc.get(k, {}).get('miles', 0)), nd,
                     round(old_t + dm, 2), round(nt + nd, 2)])
    tot = {x: sum(r[k] for r in rows) for x, k in (('base', 2), ('miles', 3), ('var', 4), ('cam', 5), ('old', 6),
                                                    ('dmg', 7), ('nf', 8), ('nv', 9), ('new', 10), ('geo', 13), ('ndmg', 14))}
    print(f"{ym} old ACTUAL: base {tot['base']:,.0f} + mileage {tot['var']:,.0f} ({tot['miles']:,.0f} mi) + cameras "
          f"{tot['cam']:,.0f} = {tot['old']:,.0f} (+ damages {tot['dmg']:,.0f})")
    print(f"{ym} new: {tot['new']:,.0f}; difference {tot['new'] - tot['old']:+,.0f} ({tot['new'] / tot['old'] - 1:+.1%})")
    # keep the old program's actual month with the run's history (the calculator and later comparisons read it);
    # a --replace-sample rerun of monthly_run.py rewrites meta.json, so run this after it
    hd = DATA / 'history' / ym
    with open(hd / 'old_program_billing_locations.csv', 'w', newline='') as fh:
        w = csv.writer(fh, lineterminator='\n'); w.writerow(['location', 'base', 'variable', 'camera', 'damages', 'miles', 'total'])
        for k, v in sorted(O['stores'].items(), key=lambda x: (len(x[0]), x[0])):
            if k == '450':
                continue
            b, va, c, dm, mi = (v[x][i] for x in ('base', 'variable', 'camera', 'damages', 'miles'))
            if b or va or c or dm:
                w.writerow([k, b, va, c, dm, mi, round(b + va + c + dm, 2)])
    meta['old_program_actual'] = dict(file=a_file,
                                      total=round(tot['old'] + tot['dmg'], 2), total_excl_damages=round(tot['old']),
                                      damages=round(tot['dmg']), miles=round(tot['miles']))
    (hd / 'meta.json').write_text(json.dumps(meta, indent=1))
    ur = []
    old_assets = {a: v for a, v in O['assets'].items() if v[3][i]}
    for a in sorted(set(old_assets) | set(new_u), key=lambda x: (x not in new_u, x)):
        ov = old_assets.get(a); n = new_u.get(a, {})
        r = roster.get(a, {})
        ur.append([a, (n.get('template') or (ov[1] if ov else None)), ov[0] if ov else None, n.get('billed_to'),
                   ov[3][i] if ov else None, float(n['fixed']) if n else None, float(n['variable']) if n else None,
                   float(n['total']) if n else None, n.get('usage') or None, n.get('usage_basis'),
                   'location differs' if ov and n and ov[0] != n.get('billed_to') else
                   ('old only (not on roster)' if ov and not n else ('new only' if n and not ov else ''))])
    if xlsx:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment
        wb = openpyxl.Workbook(); hdr = Font(bold=True, color='FFFFFF'); fill = PatternFill('solid', fgColor='415635')
        def sheet(ws, head, data, money=(), pct=(), num=()):
            ws.append(head)
            for c in ws[1]: c.font = hdr; c.fill = fill; c.alignment = Alignment(wrap_text=True, vertical='top')
            for r in data: ws.append(r)
            for col in money:
                for c in ws[col][1:]: c.number_format = '$#,##0.00'
            for col in pct:
                for c in ws[col][1:]: c.number_format = '0.0%'
            for col in num:
                for c in ws[col][1:]: c.number_format = '#,##0'
            for c in ws[1]: ws.column_dimensions[c.column_letter].width = max(11, min(30, len(str(c.value)) + 2))
            ws.freeze_panes = 'B2'
        ws = wb.active; ws.title = 'Summary'
        ws.append([f'Old (actual) vs New Flat Rate – {mon} {ym[:4]}']); ws['A1'].font = Font(bold=True, size=14); ws.append([])
        for a, b, fmt in [('Old program – actual file', None, None), ('Base', tot['base'], '$'),
                          (f"Mileage ($0.42 x {tot['miles']:,.0f} mi)", tot['var'], '$'), ('Lytx cameras', tot['cam'], '$'),
                          ('Old total (excl. damages)', tot['old'], '$'), ('Damages (billed separately)', tot['dmg'], '$'),
                          ('', None, None), ('New method – November sample', None, None), ('Fixed (locked 2027)', tot['nf'], '$'),
                          ('Variable (maintenance)', tot['nv'], '$'), ('New total (excl. damages)', tot['new'], '$'),
                          ('Damages (events over $2,500)', tot['ndmg'], '$'), ('', None, None),
                          ('Old total billed incl. damages', tot['old'] + tot['dmg'], '$'),
                          ('New total billed incl. damages', tot['new'] + tot['ndmg'], '$'), ('', None, None),
                          ('Difference (new − old, excl. damages)', tot['new'] - tot['old'], '$'),
                          ('Difference %', tot['new'] / tot['old'] - 1, '%'), ('', None, None),
                          ('Geotab miles, same units', tot['geo'], 'n'), ('Old file miles', tot['miles'], 'n')]:
            ws.append([a, b])
            if fmt == '$': ws.cell(ws.max_row, 2).number_format = '$#,##0'
            if fmt == '%': ws.cell(ws.max_row, 2).number_format = '0.0%'
            if fmt == 'n': ws.cell(ws.max_row, 2).number_format = '#,##0'
            if a.startswith(('Old program', 'New method', 'Old total', 'New total', 'Difference')) and b is not None or a.endswith('sample') or a.endswith('file'):
                ws.cell(ws.max_row, 1).font = Font(bold=True)
        ws.append([])
        for n_ in [f"New method: locked 2027 fixed + maintenance at {meta['window'][0]} to {meta['window'][1]} rates; "
                   f"{'; '.join(meta.get('warnings', []))}.",
                   'Old file splits 900 Corporate units into cost centers 510/530/590/610/620/740; the new run bills them to 900.',
                   'Units in the old file but not on the roster (not billed by the new run) are listed on By Unit.']:
            ws.append([n_])
        ws.column_dimensions['A'].width = 44; ws.column_dimensions['B'].width = 16
        sheet(wb.create_sheet('By Location'), ['Location', 'Old Units', 'Old Base', 'Old Miles', 'Old Mileage', 'Old Cameras',
              'Old Total (excl. dmg)', 'Old Damages', 'New Fixed', 'New Variable', 'New Total (excl. dmg)', 'New − Old',
              'Change %', 'Geotab Miles (new)', 'New Damages', 'Old Billed incl. Damages', 'New Billed incl. Damages'], rows,
              money=('C', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'O', 'P', 'Q'), pct=('M',), num=('D', 'N'))
        sheet(wb.create_sheet('By Unit'), ['Unit', 'Template', 'Old Location', 'New Billed To', 'Old Base',
              'New Fixed', 'New Variable', 'New Total', 'New Miles / Hours', 'New Usage Basis', 'Note'], ur,
              money=('E', 'F', 'G', 'H'), num=('I',))
        wb.save(xlsx)
    return rows, tot


if __name__ == '__main__':
    ap = argparse.ArgumentParser(); ap.add_argument('ym'); ap.add_argument('--xlsx')
    ap.add_argument('--actual', action='store_true', help="compare with the old program's actual file for the month")
    ap.add_argument('--file', help='name of the old program file, recorded in meta.json')
    a = ap.parse_args()
    run_actual(a.ym, a.xlsx, a.file) if a.actual else run(a.ym, a.xlsx)

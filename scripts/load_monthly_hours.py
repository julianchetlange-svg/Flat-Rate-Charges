"""Load the user's monthly hours workbook (mccoys_monthly_hours_2026_*.xlsx) as the hours of record for a month.

Workbook layout (same as the CPM hours file): sheets "Store Forklifts", "Distribution Forklifts", "TMFLs"; header on
row 4 with Asset #, Type, Location, Jan..Dec, Months Actual, Check. Cell formatting carries the source of each month:
bold = actual hours from DVIR readings; gray italic = estimate from the unit's lifetime average; orange italic = TMFL
fleet average (no readings). TMFLs in the workbook are already re-validated (4 h/day cap, invoice readings).

Writes data/hours/YYYY-MM.json in the same shape scripts/dvir_hours.py uses (unit -> hours, status), with status
'actual' or 'estimate' and the estimate basis. If data/hours/YYYY-MM.json already holds a dvir_hours.py result, it is
kept as data/hours/YYYY-MM.dvir.json for comparison.

Usage: python3 scripts/load_monthly_hours.py mccoys_monthly_hours_2026_1.xlsx 2026-11
"""
import sys, json, datetime as dt
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / 'data'
MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
SHEETS = {'Store Forklifts': 'Store Forklift', 'Distribution Forklifts': 'Distribution Forklift', 'TMFLs': 'TMFL'}


def kind(cell):
    f = cell.font
    if f.b:
        return 'actual', None
    rgb = str(f.color.rgb).upper() if f.color is not None and f.color.rgb else ''
    if rgb.endswith('8A8A8A'):
        return 'estimate', 'unit lifetime average'
    if f.i:
        return 'estimate', 'TMFL fleet average'
    return 'estimate', 'unformatted (treated as estimate)'


def load(path, ym):
    y, m = map(int, ym.split('-'))
    col = MON[m - 1]
    wb = openpyxl.load_workbook(path)          # formatting needed, so not read-only
    out = {}
    for sheet, fleet in SHEETS.items():
        ws = wb[sheet]
        hdr = [c.value for c in ws[4]]
        ia, ih, it, il = hdr.index('Asset #'), hdr.index(col), hdr.index('Type'), hdr.index('Location')
        ichk = hdr.index('Check') if 'Check' in hdr else None
        for r in ws.iter_rows(min_row=5):
            a = r[ia].value
            if not isinstance(a, (int, float)):
                continue
            c = r[ih]
            if not isinstance(c.value, (int, float)):
                continue                           # "—" = not in service
            st, basis = kind(c)
            out[str(int(a))] = dict(hours=round(float(c.value), 1), status=st, basis=basis, fleet=fleet,
                                    template=r[it].value, location=str(r[il].value),
                                    check=(r[ichk].value if ichk is not None else None))
    return out


if __name__ == '__main__':
    path, ym = sys.argv[1], sys.argv[2]
    units = load(path, ym)
    dest = DATA / 'hours' / f'{ym}.json'
    dest.parent.mkdir(exist_ok=True)
    if dest.exists():
        prev = json.loads(dest.read_text())
        if prev.get('meta', {}).get('source') != 'workbook':
            (DATA / 'hours' / f'{ym}.dvir.json').write_text(dest.read_text())
    meta = dict(month=ym, source='workbook', file=Path(path).name, loaded=dt.date.today().isoformat())
    dest.write_text(json.dumps(dict(meta=meta, units=units), indent=1))
    import collections
    c = collections.Counter((u['fleet'], u['status']) for u in units.values())
    for k in sorted(c):
        print(f'{k[0]:22s} {k[1]:9s} {c[k]:4d}')
    print(f'{len(units)} units -> {dest.relative_to(ROOT)}')

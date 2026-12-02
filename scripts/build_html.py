"""Inject the data files into src/template.html and write index.html."""
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
D = ROOT / 'data'
html = (ROOT / 'src' / 'template.html').read_text()


def billing_json():
    """Monthly billing history (data/history/YYYY-MM from scripts/monthly_run.py) for the Store Summary month view."""
    import csv, json, re
    MON = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
    months = []
    for d in sorted((D / 'history').glob('20*-*')):
        if not (d / 'billing_units.csv').exists():
            continue                                   # 2026 old-program months: location totals only
        meta = json.loads((d / 'meta.json').read_text())
        f = lambda x: round(float(x), 2) if x not in (None, '') else 0.0
        units = [[r['unit'], r['template'], r['rate_type'], r['billed_to'], r['per'] or None, round(float(r['rate'] or 0), 4),
                  (f(r['usage']) if r['per'] else None), r['usage_basis'], f(r.get('base', r['fixed'])), f(r.get('registration', 0)),
                  f(r.get('gps', 0)), f(r.get('lytx', 0)), f(r['variable']), f(r['total'])]
                 for r in csv.DictReader(open(d / 'billing_units.csv'))]
        dmg = [[r['location'], r['unit'], r['description'], f(r['amount'])]
               for r in csv.DictReader(open(d / 'damages.csv')) if r['billed'] == 'True'] if (d / 'damages.csv').exists() else []
        y, m = d.name.split('-')
        months.append(dict(ym=d.name, label=f'{MON[int(m) - 1]} {y}', status=meta.get('status'), window=meta.get('window'),
                           run=meta.get('run'), units=units, damages=dmg))
    names = {}
    R = json.loads((D / 'roster.json').read_text())['units'] if (D / 'roster.json').exists() else []
    for r in R:
        names.setdefault(r['store'], r['store_name'])
        if r['rule'] in ('code', 'region') and r['billed_to'] not in names:
            names[r['billed_to']] = re.sub(r'^\s*\d{3,4}\s*', '', str(r['asset_location'])).split(' - ')[0].strip() or r['billed_to']
    return json.dumps(dict(months=months, names=names), separators=(',', ':'))
for token, name in [('__ASSETS__', 'assets.json'), ('__MAINT__', 'maint_rates.json'),
                    ('__UNITMO__', 'unitmonth.json'), ('__TUNITS__', 'tractor_units.json'), ('__COSTEST__', 'cost_estimates.json'),
                    ('__USAGE__', 'usage_2026.json'), ('__ACCT__', 'acct_2026.json'), ('__OLD__', 'old_billing_2026.json')]:
    html = html.replace(token, (D / name).read_text().replace('</', '<\\/'))
html = html.replace('__BILLING__', billing_json().replace('</', '<\\/'))
logo = (D / 'logo.b64').read_text().strip()
html = html.replace('__LOGO__', 'data:image/png;base64,' + logo)
(ROOT / 'index.html').write_text(html)
print(f'index.html: {len(html):,} bytes')

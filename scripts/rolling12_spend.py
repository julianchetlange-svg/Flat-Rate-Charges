"""Parse Fexa's monthly "Rolling 12 Asset Spend Data" email report into per-unit monthly spend.

Usage:
  python scripts/rolling12_spend.py "Rolling 12 Asset Spend Data.xls" RUN_DATE [OUT_JSON]
    RUN_DATE  the date the report was emailed (YYYY-MM-DD). The window is the 12 full calendar
              months before that month: a report sent 2026-12-01 covers Dec 2025 - Nov 2026.
    OUT_JSON  default data/spend_r12.json

Writes {"window": [first YYYY-MM, last YYYY-MM], "run": RUN_DATE,
        "units": {unit: {"tmpl": template, "store": store, "months": {YYYY-MM: $}}},
        "log": {...counts of what was dropped...}}

Rules (same as the 2027 rate build):
  - invoices with status Canceled/Cancelled, Internal Charge or Rejected are dropped (column B)
  - an invoice billed to several assets is split evenly across them
  - registration/tax sub-categories and non-fleet categories (Insulation Blower, Holtec Saw,
    Ancillary Materials) and rows without a unit number are dropped
  - month = invoice transaction date; rows outside the 12-month window are dropped and counted
"""
import sys, json
from pathlib import Path
import pandas as pd

NEED = ['Subcontractor Invoice Reference Number', 'Subcontractor Invoice Status',
        'Subcontractor Invoice Transaction Date', 'Subcontractor Invoice Total', 'Asset Name',
        'Asset Template Name', 'Work Order ID', 'Work Order Category Full Path']


def months_window(run):
    end = (pd.Timestamp(run).to_period('M') - 1)
    return [str(p) for p in pd.period_range(end - 11, end, freq='M')]


def parse(path, run):
    SP = pd.read_excel(path)
    miss = [c for c in NEED if c not in SP.columns]
    if miss:
        raise SystemExit(f'Report layout changed, missing columns: {miss}')
    amt = 'Subcontractor Invoice Total'
    log = {'rows_in': int(len(SP)), 'total_in': round(float(SP[amt].sum()), 2)}

    st = SP['Subcontractor Invoice Status'].astype(str).str.lower()
    drop = st.str.contains(r'cancel|internal charge|reject', regex=True)
    log['status_dropped'] = {k: [int(v), round(float(SP.loc[drop & (SP['Subcontractor Invoice Status'] == k), amt].sum()), 2)]
                             for k, v in SP.loc[drop, 'Subcontractor Invoice Status'].value_counts().items()}
    SP = SP[~drop].copy()

    key = ['Subcontractor Invoice Reference Number', amt, 'Work Order ID']
    SP['amt'] = SP[amt] / SP.groupby(key)['Asset Name'].transform('size')
    path_ = SP['Work Order Category Full Path'].astype(str)
    SP['sub'] = path_.str.split(r' \| ').str[-1].str.split(' - ').str[-1]
    SP['cat'] = path_.str.split(r' \| ').str[1]
    SP['Unit'] = pd.to_numeric(SP['Asset Name'], errors='coerce')
    keep = ~SP['sub'].isin({'Registration-Inspection', 'Personal Property Tax', 'Monthly Registration Invoice'}) \
        & ~SP['cat'].isin({'Insulation Blower', 'Holtec Saw', 'Ancillary Materials'}) & SP.Unit.notna()
    log['category_or_no_unit_dropped'] = [int((~keep).sum()), round(float(SP.loc[~keep, 'amt'].sum()), 2)]
    SP = SP[keep].copy()

    SP['ym'] = pd.to_datetime(SP['Subcontractor Invoice Transaction Date'], format='mixed', errors='coerce').dt.to_period('M').astype(str)
    win = months_window(run)
    out = SP['ym'].isin(win)
    log['outside_window_dropped'] = {k: [int(v), round(float(SP.loc[SP.ym == k, 'amt'].sum()), 2)]
                                     for k, v in SP.loc[~out, 'ym'].value_counts().sort_index().items()}
    SP = SP[out]

    units = {}
    for unit, tmpl, ym, a in zip(SP.Unit, SP['Asset Template Name'], SP.ym, SP.amt):
        u = str(int(unit))
        o = units.setdefault(u, {'tmpl': '', 'store': '', 'months': {}})
        o['tmpl'] = o['tmpl'] or (tmpl if isinstance(tmpl, str) else '')
        o['months'][ym] = round(o['months'].get(ym, 0.0) + a, 2)
    if 'Work Order Store Identifier' in SP.columns:
        last = SP.sort_values('ym').groupby(SP.Unit.astype(int).astype(str))['Work Order Store Identifier'].last()
        for u, s in last.items():
            if u in units and isinstance(s, str): units[u]['store'] = s
    by_month = SP.groupby('ym')['amt'].sum().reindex(win, fill_value=0).round(2)
    log['kept_by_month'] = by_month.to_dict()
    log['kept_total'] = round(float(by_month.sum()), 2)
    log['units'] = len(units)
    empty = [m for m, v in by_month.items() if v == 0]
    if empty: log['warning_empty_months'] = empty
    return {'window': [win[0], win[-1]], 'run': str(run), 'units': units, 'log': log}


if __name__ == '__main__':
    src, run = sys.argv[1], sys.argv[2]
    dst = Path(sys.argv[3] if len(sys.argv) > 3 else 'data/spend_r12.json')
    res = parse(src, run)
    dst.write_text(json.dumps(res, separators=(',', ':')))
    print(json.dumps(res['log'], indent=1))
    print(f'Wrote {dst}: {res["log"]["units"]} units, window {res["window"][0]} to {res["window"][1]}')

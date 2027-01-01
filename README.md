# Fleet Flat Rate Charges

Interactive calculator for McCoy's annual flat monthly fleet rate. Stores pay a flat monthly rate per asset instead of taking fleet costs directly on their P&L, so repair decisions aren't made to protect a store's P&L and fleet expense is smoothed over each asset's life. **Fuel is not in the rate**; it is billed separately at actual.

Open `index.html` in a browser (or enable GitHub Pages: Settings → Pages → Deploy from branch `main`, `/root`). Settings you change are kept in that browser. **Download Excel** exports the store summary, rate by asset type, maintenance per mile/hour, asset detail, excluded locations, flags and assumptions.

## Phases
1. **Rate build** – done.
2. **Monthly processing** – the **2026 Back-test** tab bills each unit Jan–Oct 2026 at the new rates (fixed charge + type $/mile or $/hour × that month's miles/hours; flat maintenance for trailers etc.; months with no reading use the unit's average month) and compares it by store and month with accounting's old flat-rate allocation and actual expense. The same logic will run each month on new miles/hours for the accounting charge report.

## How the rate is built
Each asset type (template) gets one monthly rate: the simple average of the individual rates of its units at flat-rate locations. Combined types: *24' TA Flatbed & Slide*, *Truck Mounted Forklift & 4-Way*, *Tractor (TA & SA)*.

Individual rate per unit:
| Component | Calculation |
|---|---|
| Delivered cost | equipment cost with tax + aftermarket (wrap / rolling tarp, TMFL kit / lift gate) |
| Base rate | `PMT(funding rate/12, life months, −delivered cost, residual, 1)` – paid in advance down to residual |
| Ad valorem | 0.8% × delivered cost ÷ 12 |
| Registration | 0.6% ÷ 12 trucks/tractors; 0.2% ÷ 12 light-duty and trailers; none for forklifts/TMFL |
| GPS / Lytx | $26 / $36 per month, road units only |
| Maintenance | Fexa work-order history only (see below) |

**Maintenance** (from the YTD Cost per Mile / Hour analysis, Jan–Oct 2026):
- Trucks, tractors, light-duty: type's total Fexa spend ÷ total miles × average monthly miles per unit.
- Forklifts and TMFLs: total Fexa spend ÷ total hours × average monthly hours per unit (Nov–Dec 2025 hours = each unit's average month).
- Trailers, carts, sweeper, reach truck, scissor lifts: Fexa spend per active unit-month.
- Locked: pickups $0.14/mile, cars $0.09/mile (incomplete Fexa data).
- Units with missing telematics/hour months are left out of the per-mile/hour rates.

**2027 rate-year assumptions (built from 2026 data):** funding rate 6.00%; life/residual – 6K forklift 96 mo/15%, 3K/4K/8K/10K forklift 120/10%, TMFL & 4-Way 108/10%, pickup 96/15%, car 96/15%, 24' TA truck 96/15%, 20' Slide 120/10%, 12' Slide 144/5%, conveyor 144/10%, van body 120/10%, tractor 144/10%, flatbed and specialty trailers 180/0%. Maintenance on a rolling 12 months (Nov 2025–Oct 2026).

**Aftermarket:** wraps ($3,825 trucks/tractors, $4,625 van bodies) and TMFL kits ($3,825 on 24' TA trucks) are added to delivered cost only for units **36 months or older**; newer units (and planned 2027 units) already carry an all-in delivered cost.

**Missing costs:** assets with no Asset Original Value use a placeholder cost – the average of the 3 same-template units closest in origination date – applied as the cost (marked "est", info note "Estimated cost") until the next asset upload carries the real value.

**Locations:** 353, 355, 355CD, 356, 359, 450, 489 and 950 are not on flat rate. Their assets are kept and priced for reference but left out of totals. All other locations, including offices (730, 735, 761–767, 900), are charged.

**Planned 2027 change:** 10 new Tractor TAs (Jan 2027) replace the 10 oldest store tractors. Replaced units drop out of the averages; cost per new unit and the replaced unit numbers are editable on the Assumptions tab.

## Repo layout
```
index.html               built calculator (open this)
src/template.html        calculator source; data tokens are injected at build
data/assets.json         asset list (Current_Assets_11_13_2026.xlsx)
data/maint_rates.json    Fexa maintenance per mile / hour by template
data/unitmonth.json      Fexa maintenance per unit-month by template
data/tractor_units.json  per-unit tractor data for planned replacements
data/usage_2026.json     Jan–Oct 2026 miles/hours and in-service months by unit (from the CPM report)
data/acct_2026.json      accounting's old flat-rate allocation by store/month and actual expense (through Sep)
data/logo.b64           McCoy's logo (base64 PNG) for the header
data/cost_estimates.json placeholder cost for assets missing Asset Original Value (avg of 3 same-type units nearest in age)
scripts/build_data.py    rebuild data/ from an asset list export + the CPM report's index.html
scripts/build_html.py    inject data/ into src/template.html -> index.html
```

## Rebuilding
```
pip install pandas openpyxl
python scripts/build_data.py Current_Assets.xlsx path/to/Fleet-CMP-HOUR-Analysis/index.html
python scripts/build_usage.py path/to/Fleet-CMP-HOUR-Analysis/index.html Sep26_Finals_YTD_Total_Vehicle_Expenses_Ops.xlsx
python scripts/build_html.py
```

## 2026 old billing (back-test)

`data/old_billing_2026.json` holds what the 2026 monthly flat-rate files billed (base by asset class, $0.42 per store mile, $36 Lytx cameras, damages) by store and month, plus base charge by asset. Rebuild it from the monthly files:

```
python scripts/build_old_billing.py Flat_Rate_January_2026.xlsx ... Flat_Rate_October_2026.xlsx
python scripts/build_html.py
```

The back-test compares new rates with old billing excluding damages and excluded locations (450 Millworks was billed Jan–Aug). Per-asset mileage and camera fees are estimated from Geotab miles because the old method billed them by store.

## Refreshing Fexa maintenance

When a newer Fexa Asset Spend export arrives before the CPM report is rebuilt, `scripts/refresh_fexa.py` swaps the new maintenance into a copy of the CPM report's data (same filtering rules), then `build_data.py` rebuilds the rates from that copy. Last refresh: Asset_Spend_Data_2026_11_18_2026.xlsx (Jan–Oct 2026, $11.98M source).

## Rolling 12-month maintenance

Maintenance is set on a rolling 12 months (decided 11/18/2026); the annual rate is adjusted up or down on it instead of a quarterly review. `scripts/prior_spend.py` loads the prior Nov–Dec Fexa spend into `data/prior_spend.json`, and `build_data.py` adds it to the unit-month rates (forklifts, TMFLs, trailers, other equipment). Per-mile truck rates use `data/prior_miles.json` (`scripts/prior_miles.py`, Geotab Nov–Dec 2025); a prior month counts for a unit only when Geotab has its miles that month.

## Monthly hours from HedronMX DVIR (forklifts, TMFLs)

`scripts/dvir_hours.py` turns the daily HedronMX "DVIR Report - YYYY-MM-DD" emails (attachment `DVIR-REPORT-MASTER-YYYY-MM-DD.csv`, sent ~6:30 AM CT the next day to mccoysfleet@gmail.com) into monthly hours for hour-rated units.

- `engineHours` is the hour-meter reading keyed at that day's inspection (0 = no inspection), so hours are a difference of readings.
- **ingest** keeps every non-zero reading for hour-rated units in `data/dvir_readings.json` (unit → date → readings); nothing is dropped, so history is never lost.
- **clean**: per unit, the longest chain of readings that never falls by more than 0.5 h and rises no faster than 20 h a day. This removes keying errors (extra digit, odometer or another unit's meter).
- **month**: hours = last clean reading in the month − last clean reading before it. With no baseline (November 2026, the feed's first month) the in-month change is scaled to the full month (status `prorated`, needs ≥ 7 days between readings). Otherwise `no reading`.
- Flags: meter did not move; hours above 3× the type's median (TMFLs with a meter above 8,000 h are probably the truck's engine hours).
- Units match on unit number in `vehicleName`, then serial number. Rentals and units not on the roster are kept under `unmatched`.

```
python3 scripts/dvir_hours.py ingest DVIR-REPORT-MASTER-2026-11-*.csv
python3 scripts/dvir_hours.py month 2026-11 --csv hours_2026-11.csv   # writes data/hours/2026-11.json
```

### Hours of record: the monthly hours workbook
When the user supplies `mccoys_monthly_hours_2026_*.xlsx` (Store Forklifts / Distribution Forklifts / TMFLs; bold = DVIR actual, gray italic = lifetime-average estimate; TMFLs re-validated with a 4 h/day cap and invoice readings), it is the hours of record for the month:
```
python3 scripts/load_monthly_hours.py mccoys_monthly_hours_2026_1.xlsx 2026-11   # -> data/hours/2026-11.json (dvir_hours.py result kept as 2026-11.dvir.json)
```
November 2026: the workbook's forklift hours run ~12% below the parser's prorated figures (median ratio 0.88), because the workbook has a real October baseline and covers Thanksgiving week. The parser had to scale 11/2–11/21 to a full month.

### Validated starting readings (anchors)
`mccoys_avg_monthly_hours_by_asset_*.xlsx` (same three sheets) gives each unit's last validated meter reading ("Hours (last validated)", "Reading Date") and lifetime "Avg Hrs / Month":
```
python3 scripts/dvir_hours.py anchor mccoys_avg_monthly_hours_by_asset_nov2026.xlsx
```
Validated readings are stored under `anchors` in `data/dvir_readings.json`. The cleaning chain is forced through them, and on their date they replace that day's raw readings, so each month starts from the user's validated reading (December = last clean December reading − validated November reading). Lifetime averages are stored under `unit_avg` and given as the `estimate` for units with no reading in a month (TMFLs with no average: fleet average 18.3 h). `month` never overwrites a workbook-sourced `data/hours/YYYY-MM.json`; it writes `YYYY-MM.dvir.json` instead.

## Billing roster from the Daily Fleet Asset Report
`scripts/roster.py` reads Fexa's "Daily Fleet Asset Report" and decides who each unit bills to. Rule (user, 11/30/2026): when Asset Location differs from Store Name, the unit bills to the Asset Location, which is resolved as a code ("764 Region 4" → 764), "Region N" (→ 76N), another store's name, or a known spelling variant. Units out at a vendor or job site (EA Construction, Superior Trailers, JRS Road Service, etc.) stay on their Store Number. Confirmed exceptions are in `KEEP`. Unknown locations are flagged `unresolved`.
```
python3 scripts/roster.py Daily_Fleet_Asset_Report.xlsx --csv roster_changes.csv   # -> data/roster.json
```

## Monthly miles from Geotab
`scripts/geotab_miles.py` reads the Geotab "Asset Utilization Report" (sheet Report, header row 12; Distance driven = miles, Odometer). Rows with no VIN are dropped. Units match on VIN = Asset Serial Number on `data/roster.json`, then on the unit number in Asset. Rows not on the roster (rentals, For Sale, OOS Risk units off the asset list) are ignored and listed. Road units on the roster with no row or 0 miles are recorded at 0 (fixed charge only). A report that doesn't cover the whole month is flagged `partial` (miles are not scaled): From must be the 1st and To the last day (Geotab writes 00:00 or 23:59:59; only the date counts) or the 1st of the next month, and a pull stamp in the file name (`_YYYYMMDD_HHMMSS`) on or before the last day also means partial.
```
python3 scripts/geotab_miles.py Default_Asset_Utilization_Report_*.xlsx 2026-11   # -> data/miles/2026-11.json
```

## Monthly run (Phase 3)
`scripts/monthly_run.py` bills the month just ended (run on the 1st). Fixed charges are locked for 2027 (`data/rates_2027_locked.json`, from the Rates by Type sheet). Maintenance rates are recomputed on the rolling 12 that ends with the billed month, using the build's rules: spend ÷ usage for units at flat-rate locations, months without usage left out, flat monthly maintenance for trailers etc., pickups/cars locked, the 24' Conveyor held, and the 16' Van Body borrowing the 24' Van Body rate. History in `data/history/YYYY-MM/` is never overwritten (sample months can be re-run with `--replace-sample`). 2026 Jan–Oct old-program billing is seeded by `seed`.
```
python3 scripts/monthly_run.py seed                                   # once
python3 scripts/rolling12_spend.py "Rolling 12 Asset Spend Data.xls" 2026-12-01
python3 scripts/geotab_miles.py Default_Asset_Utilization_Report_*.xlsx 2026-11
python3 scripts/monthly_run.py 2026-11 --sample --xlsx Fleet_Flat_Rate_2026-11_Sample.xlsx
```
The run stops if the Geotab report doesn't cover the whole month (`--allow-partial` overrides) and lists hour units billed on estimates.

## Monthly procedure (run on the 1st; as used for the December 2026 test run, 1/1/2027)
All feeds arrive at mccoysfleet@gmail.com. Steps, in order:
```
python3 scripts/roster.py "Daily Fleet Asset Report.xls" --csv roster_changes.csv            # Fexa, ~2 AM on the 1st
python3 scripts/rolling12_spend.py "Rolling 12 Asset Spend Data.xls" 2027-01-01               # Fexa, 4 AM on the 1st; merged into data/spend_archive.json
python3 scripts/hour_meter.py ingest DVIR-REPORT-MASTER-2026-12-*.csv                          # HedronMX, daily (ingest each day as it arrives)
python3 scripts/hour_meter.py month 2026-12 --roster data/roster.json --xlsx Forklift_TMFL_Hours_Dec_2026.xlsx
python3 scripts/geotab_miles.py Default_Asset_Utilization_Report_*.xlsx 2026-12
python3 scripts/monthly_run.py damages-from-old "Flat Rate December 2026.xlsx" 2026-12         # until the Fexa damage report exists
python3 scripts/monthly_run.py 2026-12 --sample --xlsx "Fleet Flat Rate - December 2026 (Sample).xlsx"
python3 scripts/old_method_sample.py 2026-12 --actual --file "Flat Rate December 2026.xlsx" --xlsx "Old vs New Flat Rate - December 2026.xlsx"   # 2026 months only; after any --replace-sample rerun
python3 scripts/add_usage_month.py 2026-12                                                     # back-test, once the old month's file is in
python3 scripts/build_html.py                                                                  # then republish the calculator
```
- **Hours:** `scripts/hour_meter.py` applies `docs/hour_meter_reading_rules.md` (replaces `dvir_hours.py` for 2027). DVIR files start with a `sep=;` line; a day with no forklift inspections (e.g. 12/27/2026) ingests 0 readings.
- **Rates:** the 12 complete months ending the month before the billed month, from the spend archive (Fexa caps reports at 365 days).
- **Damages:** events of **$2,500 or more** bill to the unit's billed-to location as their own line; below $2,500 is covered by the rate. From 2027 the source is a Fexa damage report (user, 1/1/2027), filtered by the run.
- **Only locations already on the flat-rate report are billed**; a unit at a new location is held for review.

## Run log
| Month | Status | Run | Flat rate | Damages | Total | Old program (excl. damages) | New − old |
|---|---|---|---|---|---|---|---|
| November 2026 | sample (not billed) | 12/1–12/2/2026 | $1,681,912 | $21,878 | $1,703,790 | $1,683,434 | −$1,522 (−0.1%) |
| December 2026 | sample (not billed) | 1/1/2027 | $1,700,370 | $12,740 | $1,713,110 | $1,693,146 | +$7,224 (+0.4%) |

**December 2026 test run (1/1/2027):** 1,175 units; fixed $932,479 + maintenance $767,891; rates on Dec 2025–Nov 2026 spend (12 of 23 maintenance rates moved slightly vs November); Geotab 693,791 road miles (old file billed 657,349); hours from 28 DVIR days (12/1, 12/20, 12/25 missing), 170 hour units on estimates (129 TMFLs). The 900 units now bill to cost centers 510/530/590/610/620/740. Damages from the old December file: 112 380073 $5,113.35, 39 755008 $4,776.72, 86 753071 $2,849.44. Old-vs-new: 44 stores up, 58 down; 4 units moved by Asset Location (694008/697001 33→765, 241003/753038 38→763); 8 units only in the old file ($7,360), 6 only in the new run ($9,786). Open: 602002 (billed; user said terminated), 602001 (new pickup at 387, no origination date). Back-test now Jan–Dec. Live billing starts with January 2027 (Feb 1 run).

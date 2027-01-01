# Forklift Hour Meter Reading Rules — McCoy's Building Supply

These are the rules used to turn daily DVIR hour meter readings into validated hours for store forklifts, distribution/millwork forklifts and truck-mounted forklifts (TMFLs). Apply them in the order given.

---

## 1. Reading the DVIR export

1. **Columns used:** `vehicleName`, `globalGroup`, `preTrip`, `postTrip`, `engineHours`.
2. **Forklifts only:** keep a row only if `globalGroup` contains "forklift" (any case). Ignore Vehicle (truck) and Trailer rows entirely.
3. **No yard dogs:** drop any row whose `vehicleName` contains "yard dog", even when it's in the Forklift group. Yard dogs aren't forklifts.
4. **Blank or zero hours:** skip rows where `engineHours` is blank or 0.
5. **Asset number:** the 6-digit number in `vehicleName`. If a name holds more than one 6-digit number, record the reading against each.
6. **Reading date:** the date in the `postTrip` timestamp, or the `preTrip` timestamp if `postTrip` is empty. Timestamps look like `… / MM/DD/YYYY hh:mm:ss AM`; use the part after the last " / ". Skip the row if neither has a date.
7. **Several rows for one asset in one file:** keep the highest hour reading, dated the latest date seen.
8. Load files as-is. No manual editing of the export is needed.

## 2. Sorting each reading to a fleet

| Asset found on | Treated as | Rate cap |
|---|---|---|
| Store forklift roster (utilization dashboard) | Store forklift | 15 hrs/day |
| Distribution/millwork locations 353, 356, 359, 479, 489 (450 is millwork; 355 Pharr Reload is excluded) | Distribution forklift | 15 hrs/day |
| TMFL roster (Caleb's asset report) | TMFL | 4 hrs/day |
| Disposed list (e.g., TMFL #241009) | Ignore | — |
| On the asset report but not in any fleet above | Log as "not in fleet"; don't use | — |
| Not on any roster | Log as "unknown asset"; don't use | — |

**Permanent exclusions:**
- #383021 (Reach Truck, store 17 Alice) is never part of forklift right-sizing.
- Store 068 is closed.

## 3. Fixed adjustments, applied before validation

1. **Meter replacement offset.** #378007's meter was replaced around 11/26/2025. For readings dated on or after 11/26/2025, add **9,318 hours** (the estimated final reading on the old meter). Log both the raw reading and the offset.
2. **Confirmed maintenance-invoice readings** are treated as true, anchor the unit's series (section 5), and override conflicting DVIR readings.

   | Unit | Date | Reading |
   |---|---|---|
   | 383099 | 10/30/2026 | 2,307 |
   | 382014 | 10/27/2026 | 3,637 |
   | 380050 | 8/12/2026 | 6,519 |
   | 383111 | 10/28/2026 | 3,181 |
   | 380057 | 7/21/2026 | 5,247 |
   | 382083 | 5/26/2026 | 2,126 |
   | 381021 | 10/5/2026 | 4,416 |

   These are the store forklift readings. For TMFLs, 75 units have invoice-confirmed readings, kept in the TMFL check sheet, and 17 of them anchor the current series.

## 4. Validating each new reading against the last accepted reading

**Definitions:**
- **Age in years** = (reading date − date in service) ÷ 365.25, never less than 0.1.
- **Last accepted** = the unit's most recent accepted reading (hours and date).
- **Days** = days between the last accepted reading and the new one, minimum 1.
- **Rate** = (new − last accepted) ÷ days.

Run these checks in order. The first rule that applies decides the reading.

| # | Rule | Test | Result |
|---|---|---|---|
| 1 | **Backward meter** | new < last accepted − 5 | Reject. A drop of 5 hours or less is tolerated and accepted. |
| 2 | **Implausible rate** | rate > cap (15 hrs/day forklifts, 4 hrs/day TMFLs) | Reject. For distribution units only, first try the decimal correction (rule 6), and accept the corrected value if it passes rules 1–2. |
| 3 | **Implausible absolute** | new > 2,500 × age in years | Try the decimal correction. Accept if the corrected value works out to 30–2,500 hrs/year (30–1,200 for TMFLs). Otherwise reject. |
| 4 | **Implausible low** | unit older than 1 year and new < 10 × age in years | Reject. Fewer than 10 hours per year of age means the meter is broken or reset. |
| 5 | **TMFL high** (TMFLs only) | new ÷ age in years > 1,000 | Try the decimal correction. Accept if the corrected value is 30–1,200 hrs/year. |
| 6 | **Decimal correction** | used by rules 3 and 5, and by rule 2 for distribution units | Divide the reported reading by 10 (a misplaced decimal) and round to 0.1. Log it as "decimal corrected" and keep the original reported value. |
| 7 | **Otherwise** | — | Accept. The reading becomes the new last accepted. |

**First reading with no baseline:** apply rules 3 and 4 only. For distribution units, a first reading over 2,500 × age is **held for review**, not corrected.

**Keep a log of every reading:** asset, date, raw reported value, accepted value, any correction or offset, and a rejection reason code (`backward_meter`, `implausible_rate`, `implausible_absolute`, `implausible_low`, `not_on_consistent_series`).

## 5. Re-validating a unit's whole history (longest consistent series)

The day-by-day check in section 4 can lock onto one bad reading and then reject the good ones after it. Periodically, and whenever a unit looks wrong, re-validate its full history:

1. Take every raw reading for the unit. Apply the decimal corrections, and drop the implausible-low readings.
2. Find the **longest chain of readings in date order** where each step:
   - drops no more than 5 hours, and
   - climbs no faster than the cap (15 hrs/day forklifts, 4 hrs/day TMFLs).
3. **Invoice readings are forced into the chain.** Give them overwhelming weight so the chain must pass through them.
4. Readings on the chain are accepted. Readings off it are rejected as `not_on_consistent_series`. The last reading on the chain is the unit's current reading.
5. **Two plausible series (TMFLs):** if the longest chain and the chain through the prior known reading end more than 15% apart, keep the one whose hours per year is 150–400. If both or neither fall in that range, keep the prior series and mark the unit **UNRESOLVED — needs an invoice reading**.

## 6. Updating the current reading

- A new validated reading replaces the unit's current reading **only if it's dated later** than the current one.
- A unit with no accepted reading in more than 7 days is **stale**. Keep using its last accepted reading and follow it up.

## 7. Turning readings into hours and HPD

- **Months in service** = days ÷ 30.44, minimum 0.5.
- **Projected hours at the as-of date** = reading + (reading ÷ months in service at the reading date) × months from the reading date to the as-of date. In other words, extend at the unit's lifetime pace. If the reading is on the as-of date, use it as-is.
- **Average hours per month** = projected hours ÷ age in months at the as-of date.
- **HPD (hours per operating day)** = average hours per month ÷ (307 ÷ 12), based on **307 operating days a year**.
- **Underutilized flag** = HPD at or below **60% of the fleet average HPD**. Store, distribution and millwork are each benchmarked separately.

## 8. Month-end readings for monthly hours

To get a reading on a month-end date (for example, 11/30):

1. **Exact:** a reading on that date is used as-is.
2. **Interpolate:** with one reading before and one after, no more than 12 days apart and each within 6 days of the month-end, interpolate on a straight line.
3. **Extend:** with a reading within 4 days of the month-end, project from it at the unit's recent pace. The pace is the slope of its readings within ±35 days, capped at 15 hrs/day (4 for TMFLs).
4. If none of these work, there's no month-end value.

**Month's hours** = month-end value − prior month-end value. It counts as **Actual** if it falls between −1 and cap × 31; a small negative becomes 0. Otherwise the month is an **Estimate**: the unit's lifetime average hours per month, prorated for partial months in service. TMFLs with no readings at all use the TMFL fleet average hours per month.

## 9. What to flag for follow-up

- A unit with 0 hours for a month while it has a normal lifetime average.
- A unit with more than 3× its monthly average (and over 60 hours).
- Stale units (no accepted reading in more than 7 days).
- UNRESOLVED TMFLs.
- Units whose readings keep getting rejected; get a maintenance-invoice reading to anchor them.
- Treat apparent anomalies, such as a unit showing sold or disposed, as possible real fleet changes and confirm them before excluding anything.

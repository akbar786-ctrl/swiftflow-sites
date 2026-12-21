# Rates.xlsx layout (SharePoint: Reference folder)

Figures live in SharePoint only, never in this repo.

**Dates: type as YYYY-MM-DD (e.g. 2025-09-01).** Excel for the web may be set to US format; 01/09/2025 was stored as 9 Jan (found 21 Dec). Verify with Number format > Long Date. Each sheet: headers in row 1, data from row 2, no blank rows, no totals, no merged cells, numbers without £.

## HostRates
force | rank | overtime_hourly | annual_employment_cost | rate_valid_from | status
- force must match dim_force exactly; rank one of: Constable, Sergeant, Inspector, Chief Inspector, Superintendent, Chief Superintendent
- Detective ranks (DC/DS/DI) use the matching uniform rank automatically
- 6 forces x 6 ranks = 36 rows; leave a rate blank if unknown (status Awaiting)

## MutualAidRates
rank | overtime_hourly | rate_valid_from | status  (national, 6 rows)
- Source: NPCC Mutual Aid Cost Recovery guidelines, Appendix 3B graded hourly rate (planned event = Grade 2; bank holiday = Grade 0).
- Grade 2 for all ranks (confirmed 18 Dec). Inspector and above are the same in Grades 0-2.

## MutualAidDays
day_type | hours | status  (3 rows: Travel in, Working, Travel out)
- NPCC charges hours x graded rate for every hour, travel included. There is no separate day rate,
  so the travel-in / working / travel-out split comes from the hours on each day type.
- Working day: Appendix 6 example uses a 10-hour tour (including travel). Travel in = 8, Working = 10, Travel out = 8 (confirmed 18 Dec).

## UnitMakeup
unit | rank | officers  (replaces MutualAidUnit)
- PSU = 1 Inspector, 3 Sergeant, 21 Constable. BDU = 1 Inspector, 3 Sergeant, 18 Constable.
- Unit cost is derived from the per-rank charge, so units and individual mutual aid use one method.

## PayAward
pay_year | effective_from | award_pct | status
- Model applies every award with rate_valid_from < effective_from <= costing_date (compounded)

## Settings
setting | value
- costing_date = 01/06/2028
- standard_annual_hours = 2086 (Police Regulations: annual / 365 x 7 / 40)
- ma_admin_pct = 5% (NPCC guidelines 6.9.2)

## Mutual aid charge per officer
hours(day_type) x MutualAidRates.overtime_hourly(rank) x (1 + ma_admin_pct) x pay factor to costing_date

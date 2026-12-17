# Rates.xlsx layout (SharePoint: Reference folder)

Figures live in SharePoint only, never in this repo. Each sheet: headers in row 1, data from row 2, no blank rows, no totals, no merged cells, numbers without £.

## HostRates
force | rank | overtime_hourly | annual_employment_cost | rate_valid_from | status
- force must match dim_force exactly; rank one of: Constable, Sergeant, Inspector, Chief Inspector, Superintendent, Chief Superintendent
- Detective ranks (DC/DS/DI) use the matching uniform rank automatically
- 6 forces x 6 ranks = 36 rows; leave a rate blank if unknown (status Awaiting)

## MutualAidRates
rank | overtime_hourly | rate_valid_from | status  (national, 6 rows)

## MutualAidUnit
unit | travel_in | per_day | travel_out | rate_valid_from | status  (PSU, BDU)
- Until the split is confirmed: whole charge in per_day, travel_in/out = 0 (reproduces old method)

## PayAward
pay_year | effective_from | award_pct | status
- Model applies every award with rate_valid_from < effective_from <= costing_date (compounded)

## Settings
setting | value
- costing_date = 01/06/2028
- standard_annual_hours = 2086 (Police Regulations: annual / 365 x 7 / 40)

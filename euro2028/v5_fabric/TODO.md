# EURO 2028 Fabric build: remaining work (Dec 2026)

Demo: Thursday 24 December 2026. Times are hands-on estimates.

## Progress (22 Dec)
- B12-B15 dataflow done: wt_lines, daily_lines, dim_scenario, ma_travel, fnRateRank (detective/abbreviated ranks -> rate-card rank).
- Check 1 pass; Check 2: only Northumbria Force supplied Chief Superintendent (16 officer-days) uncosted. Rate left blank on purpose pending manager answer.
- Data note: some returns have Low > Medium (MD) and Medium > High (PL); offered a data-quality flag.

## Progress (24 Dec)
- C done: 11 tables, 17 relationships, sort orders, dd/mm/yyyy, 20 measures. Report Report_EURO28 created; Total Cost £169.6m, Uncosted Rows 16 (match SQL).
- Parked: legacy reconciliation (Layer 1 officers, Layer 2 hours, Layer 3 cost bridge; dashboard excludes Command Team & Planning, Other Resources, Fleet).

## Manager questions (open)
- Inspector and above overtime: costed or not? (Northumbria CSupt host rate left blank meanwhile)
- Command team / other resources scope; budget figure; confirm overlap rule; confirm 10h working day; opportunity cost display; colleague lakehouse access.

## Progress (21 Dec)
- [x] Rates.xlsx: HostRates, MutualAidRates (Grade 2), UnitMakeup, MutualAidDays, PayAward, Settings. Dates fixed (were US).
- [x] Fixtures.xlsx: Fixtures (38), StageDefaults (5). UK locale set in Excel, dataflow and Power BI.
- [x] Dataflow: Reference, fnSheet, ref_* (8), fnPayFactor, fixtures + dim_date to lakehouse, md_plan, md_daily
- [ ] NEXT (22 Dec): B12 WTRiskDays tab + ref_wt_risk_days + wt_lines
- [ ] B13 cost columns + daily_lines (~1 hr), B14 mutual aid travel (~45 min), B15 destinations/publish/SQL (~30 min)
- [ ] C model: new tables, relationships, scenario slicer, measures (~1.5 hrs)
- [ ] D report: Resources (~2.5 hrs), Costs (~1.5 hrs), Returns + Data quality (~1 hr), theme/banner (~45 min)
- [ ] E publish app, scheduled refresh, South Wales demo upload, end-to-end test (~1 hr)
- Demo priority if short of time: Resources page + Returns page first; Costs page can follow the demo.

## Stage 1: finish basics (~30 min)
- [ ] Report page 1 "Returns": 4 cards + data_quality table (15 min)
- [ ] Upload South Wales, refresh (demo rehearsal) (10 min)
- [ ] Scheduled refresh on DF_EURO2028_Returns (5 min)

## Costing rules agreed (16 Dec)
- Rate cards vary per force (host-force officers costed at own force rates, by rank).
- Pay award is national: one % per year, applied to every rate.
- Mutual aid costed per deployment, not per match: travel-in + working days x daily rate + travel-out.
  From daily mutual aid counts per venue (and rank): travel-ins = sum of rises day to day, travel-outs = sum of falls,
  working days = sum of daily counts. Consecutive match windows therefore share one travel in/out.
- Any day with zero requirement = officers go home (travel out, then travel in again). No gap rule needed.
- Mutual aid uses national figures (travel-in, daily, travel-out), not force rate cards. No distance variation.
- Match-day deployment rule applies to MD pages only. WT resources are needed all tournament and are costed separately (method TBC).
- Old WMP workbook reviewed (not stored in repo). Method it used:
  - Host force: officers x EXTRA hours (= our chargeable_hours) x host overtime hourly rate by rank. Normal tour hours not costed.
  - Mutual aid PSU: flat national rate per PSU per day (IDR subsistence + 5% admin, uplifted by pay award). Other mutual aid: MA hourly rate x hours.
  - WT: daily cost at each risk level x number of tournament days at that risk.
  - Pay award applied each September (rates for June 2028 = base 2025-26 x 2026 award x 2027 award).
  - Quirks found: MA hourly uplift adds GDP deflator index and award (x1.06) instead of compounding; some force PSU Inspector rows uncosted;
    in-stadium Inspectors priced at MA rate instead of host rate.
- Planned Rates.xlsx (SharePoint, Reference folder): HostRates (force, rank, hourly OT), MutualAidRates (rank, hourly),
  MutualAidUnit (unit, travel_in, daily, travel_out), PayAward (pay_year, effective_from, award_pct). Rate date 1 Jun 2028.
- 18 Dec decisions: PC/Sgt mutual aid rates kept as entered; BDU = 18 PCs (PSU = 21).
  Travel-in / working / travel-out split applies to ALL mutual aid, not just PSU/BDU.
  Per NPCC guidelines + 2026 NPoCC claim form: charge = officers x hours x graded hourly rate x 1.05 admin;
  travel days are claimed as extra days. No separate day rates exist, so split = hours per day type (MutualAidDays).
  Confirmed 18 Dec: Grade 2 for all ranks; travel-in and travel-out days = 8 hours each; working day = 10 hours (NPCC Appendix 6).
- Needs the calendar (Stage 3) first, so Stage 3 is built before Stage 2 cost measures.

## Stage 2: costs and pay award (~3 hrs)
- [x] Mutual aid method from NPCC docs (18 Dec)
- [x] Travel-in / travel-out hours (8 each)
- [ ] Rate card + answers: hours costed, multipliers, host vs mutual aid, non-pay, PSU/BDU, rule set, base year, award month
- [ ] Rates workbook on SharePoint: rates, pay award by year, slider values
- [ ] Dataflow: rate/award queries + cost columns on returns_lines (60 min)
- [ ] Refresh and reconcile (15 min)
- [ ] Cost measures + pay award what-if slider (30 min)

## Stage 3: calendar (~2 hrs)
- [ ] Fixture list (date, venue, matches) + planned risk per date per venue, on SharePoint
- [ ] daily_plan query: date x venue x every risk level, with MD-2/MD-1/MD/MD+1/WT mapped and is_planned flag
- [ ] Join to returns_lines -> daily_lines (officers and cost per date)
- [ ] dim_date built in the dataflow (lakehouse table), not a DAX calculated table (Direct Lake). Range = first match -2 to last match +1.
      Columns: date, day_name, weekday_no, tournament_day, is_match_day, matches, stage. Relationship dim_date -> daily_lines.
- Model review 21 Dec (colleague): keep star schema. Do NOT relate data_quality to returns_lines (fact to fact, no unique key,
  many-to-many). Instead link both facts to shared dims: add data_quality.day -> dim_day and data_quality.risk -> dim_risk.
- [ ] Risk toggle: slicer on risk ("As planned" / Low / Medium / High / Super High) drives all figures
- Defaults in build (21 Dec): overlap = larger requirement per line per day; MD lines joined to fixtures by force (Met by venue).
  WT (decided 21 Dec): old-template method. Daily WT requirement at each risk x days at that risk, from Fixtures.xlsx
  WTRiskDays (7 Low / 11 Medium / 11 High / 3 Super High = 32 days). Not tied to dates: WT is in totals and costs,
  not in the daily chart. Fixed risk scenario = all 32 days at that risk. WT is on top of MD.
  South Wales: no return yet, so Cardiff has no MD rows until the demo return is uploaded.
- Decisions needed: WT on top of MD or instead of; overlap rule when match windows collide; budget figure for cost page

## Stage 4: colleague lakehouse (~1.5 hrs + their lead time)
- [ ] Access request (Viewer on workspace or ReadAll on lakehouse)
- [ ] OneLake shortcuts
- [ ] Force-name mapping, relationships
- [ ] Demand vs resource measures

## Stage 5: dashboard (~4-5 hrs)
- [ ] Theme: #1E22AA, #00A3E0, #E40046, #00B140, text #0D0F4F
- [ ] Resources page mirroring management mock: header, calendar matrix (click to filter, Whole period / Specific dates buttons),
      4 KPI cards (officer-days, busiest day, daily average, % of full call-out), daily stacked column (core / medium / high uplift),
      officers by resource bars, days-at-each-risk bar, deployment sheet matrix (resource > rank by date) with function filter, search, risk buttons, reset
- [ ] Costs page: same layout, cost measures, budget vs forecast
- [ ] Returns + Data quality pages (admin)
- [ ] Reconcile against expected results
- [ ] Publish app

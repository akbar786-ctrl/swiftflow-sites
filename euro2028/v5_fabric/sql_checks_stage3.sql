-- 1. Totals by scenario and page
SELECT scenario, page, COUNT(*) AS line_rows, SUM(officer_days) AS officer_days, ROUND(SUM(cost), 0) AS cost
FROM daily_lines
GROUP BY scenario, page
ORDER BY scenario, page;

-- 2. What is not costed yet (As planned)
SELECT force, supplied_by, rank, cost_status, COUNT(*) AS line_rows, SUM(officer_days) AS officer_days
FROM daily_lines
WHERE scenario = 'As planned' AND cost_status <> 'Costed'
GROUP BY force, supplied_by, rank, cost_status
ORDER BY force, rank;

-- 3. Cross-check: Merseyside on its first match day (11/06, no overlap). The two numbers must match.
SELECT
  (SELECT SUM(officers) FROM daily_lines
   WHERE scenario = 'As planned' AND force = 'Merseyside Police' AND date = '2028-06-11') AS daily_lines_officers,
  (SELECT SUM(officers) FROM returns_lines
   WHERE force = 'Merseyside Police' AND page = 'MD' AND day = 'MD' AND risk = 'Medium' AND officers > 0) AS returns_officers;

-- 4. Mutual aid travel by scenario
SELECT scenario, page, SUM(travel_in) AS travel_in, SUM(travel_out) AS travel_out, ROUND(SUM(travel_cost), 0) AS travel_cost
FROM ma_travel
GROUP BY scenario, page
ORDER BY scenario, page;

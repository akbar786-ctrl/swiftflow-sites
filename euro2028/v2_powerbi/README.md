# EURO 2028 dashboard kit – original template layout (v2.1)

PSU / Serial configurations and Public Order on the same tab. OFFICIAL. **All returns in `output/samples/` are synthetic (Sample Force A–D).**

Rebuild: `python3 make_all.py <Resource_Collection_Template_V2.xlsx>` (the national team's blank V2 file).

| Output | |
|---|---|
| `output/EURO_2028_Resource_Collection_Template_v2.1_*.xlsx` | Templates for forces, with A1-anchored named ranges `MD_Data`, `WT_Data`, `PL_Data`, hidden Resource IDs and a Your details block |
| `output/EURO_2028_PBI_Reference.xlsx` | Row map, column map, rates, mutual aid package, WT days, dummy fixtures |
| `output/samples/` | Four dummy returns |
| `output/EXPECTED_results.xlsx` | Figures Power BI must show for the dummy returns (from `make_all.py`'s Python mirror of the queries) |
| `output/EURO_2028_PBI_Build_Guide.txt` | Step-by-step build, every query and measure |
| `output/EURO_2028_PBI_Dummy_Data_Pack.zip` | All of the above in one file |
| `powerbi/` | Queries (`*.pq`, checked with Microsoft's Power Query parser) and `measures.dax` |

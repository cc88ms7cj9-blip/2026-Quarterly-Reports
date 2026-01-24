# Architecture overview + YCharts troubleshooting

## High-level flow (based on current VBA module)

1. **Holdings and reference tables loaded**
   - The builder expects table data in `tHoldings`, `YC_Perf`, and `tblYC_Order`, with `tPlanKey` optional. It exits early if any required table is missing or has no rows. This means that **every upstream import step must populate these tables** before the build step runs. If any of these tables are empty, the build will short-circuit without writing to `t02_Plans`.【F:vba/modBuild_02_Plans_V28.bas†L64-L102】

2. **Build map lookups**
   - Header maps are created for each source/output table so the routine can find columns by name. If a header is missing (for example, if `YC_Perf` is missing a `Ticker` or `Name` column), the routine throws a descriptive error and stops. This is the most common reason why YCharts values do not appear: the column headers do not match what the code normalizes and looks up.【F:vba/modBuild_02_Plans_V28.bas†L113-L239】

3. **Data copy and YCharts enrichment**
   - Each holding row in `tHoldings` is used to populate one row of `t02_Plans`. The ticker is used to look up a matching row in `YC_Perf`. If no match is found, the output row will have the raw holding data but **no YCharts metrics** (returns, expense ratio, category, etc.).【F:vba/modBuild_02_Plans_V28.bas†L285-L404】

4. **Ordering and formatting**
   - Category and order fields are populated either from `YC_Perf` or from the Target Date override logic. The final order is taken from `tblYC_Order` if a key match is found. Percent fields are formatted as percent after output is written.【F:vba/modBuild_02_Plans_V28.bas†L406-L454】


## What “modPlansBuild” (Build_02_Plans_V28) needs in order to populate YCharts data

> The core rule: **ticker values must match between `tHoldings` and `YC_Perf`.**

### Checklist

1. **Confirm the `YC_Perf` table name matches**
   - The VBA looks up `YC_Perf` exactly. If your table is named `YC_PERF` (uppercase) or something else, it *should* still work if `V28_FindTable` normalizes case; but if not, the lookup will fail and `YC_Perf` will be “missing.”【F:vba/modBuild_02_Plans_V28.bas†L71-L91】

2. **Verify `YC_Perf` headers**
   - The code requires `Name` and `Ticker`. It also searches for standard YCharts metrics like `Return1Yr`, `StdDev5Years`, `ExpenseRatio`, etc. If your headers have extra spaces or different spellings (e.g., `Return 1 Yr`), the lookup will fail and columns will be blank.【F:vba/modBuild_02_Plans_V28.bas†L190-L239】

3. **Verify `tHoldings` headers**
   - At minimum: `PlanID`, `MarketValue`, and `FundName_Clean` (case-insensitive; normalized by the helper). Missing these halts the macro and prevents any YCharts data from being written downstream.【F:vba/modBuild_02_Plans_V28.bas†L127-L143】

4. **Check ticker normalization**
   - The macro uppercases `tHoldings[Ticker]` and `YC_Perf[Ticker]` and uses a dictionary lookup. A single stray space or non-printing character can prevent matches.
   - If a holding row has a blank ticker, the YCharts row won’t be found, and YCharts fields for that row will remain blank.【F:vba/modBuild_02_Plans_V28.bas†L271-L314】

5. **Validate `YC_Perf` has data rows**
   - The macro explicitly exits if `YC_Perf` has no data rows. This usually happens if an import failed or a filter removed rows.
   - Remove filters and verify the data range has rows before running the build.【F:vba/modBuild_02_Plans_V28.bas†L86-L102】

6. **Run order matters**
   - The builder assumes `tHoldings` and `YC_Perf` are already populated. Run your import macros first, then run `Build_02_Plans_V28`, then build summaries and reports.


## Suggested debug workflow (fastest path to isolate the issue)

1. **Verify table names + row counts**
   - Confirm `tHoldings`, `YC_Perf`, `tblYC_Order`, and `t02_Plans` are present and have data rows.
   - If any are empty, resolve the import or staging issue *before* debugging the build macro.

2. **Spot-check a failing ticker**
   - Find a holding in `tHoldings` with a ticker that *should* match, and manually search for the same ticker in `YC_Perf`.
   - If there’s no match, confirm the import source is using the same symbol set (e.g., no trailing spaces, no CUSIP-only tickers).

3. **Add a temporary diagnostic** (optional)
   - If you are open to a small temporary debug line, add a log line to count matched vs unmatched tickers. This can quickly confirm whether the YCharts issue is from **no ticker matches** vs **missing columns**.


## Proposed next step (if you want me to go deeper)

Please share:

- The names of the **import macros** that load `tHoldings` and `YC_Perf`.
- Any module that wraps “Run All” or creates the final PDFs.

Once I can see those names, I can map the full architecture and identify the most likely break point for YCharts population.

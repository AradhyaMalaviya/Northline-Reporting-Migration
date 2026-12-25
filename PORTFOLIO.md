# Northline | Reporting analyst demonstration

[Dashboard gallery](README.md) | [Desktop evidence](checks/DesktopTest.md) | [SQLite schema and queries](sql/migrate.sql)

A simulated retail reporting migration with synthetic data. There are no external participants or recorded business approvals. Use the workbook controls to demonstrate the analysis and review process.

## Five-minute walkthrough

| Job skill | Show this evidence | Demonstration |
| --- | --- | --- |
| Advanced Excel and complex formulas | Northline.xlsx → Overview C4, A7, G7, J7 and A27:F32 | Change the month. Inspect the nested XLOOKUP with IFERROR and INDEX/MATCH fallback, plus the rolling six-month window. The build machine used the fallback. |
| Conditional aggregation and cohorts | Monthly B25, F25 and I25, Activity B2:Y161 | Trace SUMIFS revenue. COUNTIFS creates buyer flags. SUMPRODUCT counts customers active in both adjacent periods, avoiding double counting repeat orders. |
| PivotTables and PivotCharts | Pivot → Mix0 and Mix1 | Set both PeriodID filters to 24. The two attached PivotCharts show the new regional revenue and category profit breakdowns. Grand totals are INR 511,450 and INR 143,910. Clear both filters. |
| Power Query | PowerPivot.xlsx → Data → Queries & Connections → Sales | Inspect type conversion, trimming, normalization, duplicate checks, paid filtering and calculated amounts. The four queries load the embedded model. |
| Power Pivot and data modeling | PowerPivot.xlsx → Performance, Power Pivot → Manage | Inspect the model relationships, two report filters and ten stored DAX measures. Filter Region to North and compare total revenue against INR 2,927,193. Clear the filter. |
| DAX | PowerPivot.xlsx → Retained, Retention and Growth | Explain how INTERSECT matches buyers while ALL removes the period filter and preserves region and product context. Compare January 2024 with December 2025. |
| Power BI and dashboard development | bi/Northline.pbip | Desktop passed 192 comparisons and two filtered DAX checks. Use the North slicer on both pages and click Seating in the profit chart to demonstrate cross-highlighting. |
| Reporting migration | MIGRATION.md and checks/Reconciliation.csv | Trace the independent SQLite-to-Excel baseline and M-to-DAX target. Explain the exact whole-rupee check and rate tolerance. |
| VBA and reporting automation | Close.xlsm and src/Reporting.bas | Run the close check described below. Show the first exception, decision and timestamp log. |
| Data governance | checks/Governance.csv, checks/Lineage.csv, Review.xlsx → Controls | Trace order exclusions, referential integrity, sensitive-field minimization and snapshot changes. |
| Stakeholder engagement and collaboration | Review.xlsx → Acceptance and the workshop below | Facilitate a requirements discussion, collect comments and evidence, assign rework and review the release decision. This is a prepared simulation. |

## Running the VBA control

Extract the project. Open Northline.xlsx and Close.xlsm in the same desktop Excel instance from the same directory. Review src/Reporting.bas before running code. Follow local macro policy. The macro is unsigned, has no automatic startup routine and requires no VBA project access. In Excel use Alt+F8, select RunClose and choose Run.

The macro recalculates the monthly worksheet, refreshes both ordinary pivots, compares 24 months × 8 metrics to the embedded SQL snapshot and appends the result below row 33. Save a dated copy of the log if needed. A mismatch returns HOLD. An unavailable workbook returns ERROR. This tests the baseline workbook against SQL. The separate Python reconciliation adds the independent DAX path.

For a controlled failure, use a disposable copy of Close.xlsm and add INR 1 to its B31. Rerun with the original Northline.xlsx. Expect one mismatch for December 2025 Revenue. Close the copy without saving. The automated test makes this change in memory only.

## Simulated requirements workshop

**Purpose** — Decide whether finance can retire the monthly spreadsheet. Invite the finance controller, CRM lead, operations lead, BI owner, data steward and sponsor. Circulate the KPI definitions, exception counts and technical test evidence before review.

| Time | Facilitator question | Evidence and decision to capture |
| --- | --- | --- |
| 0–5 min | Which orders should appear in the close? | Follow one excluded ID from Raw to Exceptions. Ask operations to validate the status rule. |
| 5–10 min | What should retention measure? | Compare the two denominators below. Ask CRM to confirm the cohort definition. |
| 10–15 min | Which totals must match before cutover? | Run the VBA check, inspect the 192 comparisons and agree how to handle rounding and blanks. |
| 15–20 min | What would stop release? | Assign any rework, review Desktop evidence, name the fallback owner and schedule the parallel close. |

### Design decisions for review

| Change | Business issue | Implemented response | Review owner |
| --- | --- | --- | --- |
| CR-01 | December's 69 returning buyers could be reported as 69% of this month's 100 buyers or 63.30% of November's 109. | Use prior-month buyers for retention. Label the denominator on Overview. Show no rate in the first month. | CRM lead |
| CR-02 | Finance needs a clear exception when one amount changes. | The close macro records the first affected month and metric and blocks the close on a one-rupee difference. | Controller |
| CR-03 | Sales leads need period-level comparisons without editing formulas. | Pair each PivotTable with its own PivotChart and PeriodID filter. | Sales lead |
| CR-04 | The release committee needs a reproducible result and controls over personal data. | Restrict the customer file to ID and region, record fingerprints and require evidence in the review log. | Data steward |

Use the blue columns in Review.xlsx for the decision, reviewer and feedback or evidence reference. Mark an unresolved item Rework, record the responsible person and target date in feedback, then retest. Keep signed approvals outside this editable checklist. Every item starts Pending. The dashboard remains on HOLD until all seven reviews have names and evidence and the ten snapshot controls pass. This is a workflow aid, not an authentication or access-control system.

### Management update for the simulated review

December revenue fell 24.28% from November to INR 511,450. Of the 109 customers active in November, 69 returned in December. The sample deliberately increases holiday volume, so use a year-over-year comparison before attributing the decline to a retention issue. Finance can review the Excel and DAX totals now. Keep the existing workbook in parallel until the BI owner accepts the technical results and the sponsor records acceptance.

## Control ownership and distribution

The data steward owns input changes and exception review. The BI analyst owns refreshes and comparisons. Finance owns the close decision. Share aggregated output with management. Keep the raw source, customer identifiers, local paths, workbooks and detailed exception logs in the analyst workspace. For real data, enforce permissions in the storage and BI platforms and use the organization's retention rules. The sample has no deployed access policies.

Lineage.csv fingerprints the source extracts, transformations, model, VBA and control outputs. Run python src/governance.py to check changes. A changed path in a regenerated query also changes its fingerprint. Investigate drift before creating a new baseline. Archive the old manifest with its review record, obtain approval for changes, then run python src/governance.py --baseline with no manifest in place. Each review workbook contains a time-specific copy of the control results. Recreate it after a new baseline.

## Resume wording

**Retail Reporting Migration | Excel, VBA, SQLite, Power Query, Power Pivot, Power BI, DAX**

- Built a retail reporting migration prototype with 3,132 synthetic source rows, two interactive PivotCharts and a four-table Power Pivot model with ten DAX measures.
- Automated 192 monthly KPI comparisons across SQLite, Excel, Power Pivot and Power BI Desktop. Tested a VBA exception log with an injected INR 1 discrepancy.
- Designed a two-page Power BI report project, implemented ten data governance checks and prepared a seven-item stakeholder acceptance workflow for a simulated cutover.

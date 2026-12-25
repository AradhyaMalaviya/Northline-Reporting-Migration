# Northline | Excel to Power BI reporting migration

**Start with [the skills walkthrough](PORTFOLIO.md).** Open Northline.xlsx for Excel formulas and native PivotCharts, PowerPivot.xlsx for the refreshable Data Model, Close.xlsm for the VBA comparison log and Review.xlsx for stakeholder acceptance. Keep these files together. The VBA source is in src/Reporting.bas.

A fictional Indian retailer wants finance and customer teams to use the same monthly numbers. This project runs two calculation paths from one reproducible, synthetic extract covering January 2024 through December 2025. Monetary amounts are whole Indian rupees.

## Start here

1. Open **Northline.xlsx**. Select a month in the blue cell C4 on Overview. Both charts follow the selection and show up to six months. For early months, ignore unused leading slots. The two PivotTables on Pivot have independent PeriodID filters. Use Period to map 1 to January 2024 and 24 to December 2025. Monthly contains the full control series. Activity shows each distinct buyer once per month.
2. Open **bi/Northline.pbip** in Power BI Desktop with project support. The source project has no imported data cache. Refresh before reading visuals. If you move this folder, run `python src/model.py` from the new project root first to regenerate absolute CSV paths, then reopen the project. Review the model changes before regenerating if you edited the BIM manually.
3. Use Region and Category on each page to narrow the analysis. The first page shows revenue, profit, margin, orders, category contribution and monthly growth. The second page tracks repeat purchasing with a monthly detail table. Clear slicers before comparing unfiltered totals.
4. Review **checks/Reconciliation.csv** and **MIGRATION.md** for evidence and Desktop sign-off. All inputs, queries and scripts are included. No database server, credentials or cloud publication are needed.

## What the sample shows

| Measure | Result |
| --- | ---: |
| Paid orders | 2,934 |
| Revenue | INR 10,971,369 |
| Gross profit | INR 3,143,149 |
| Gross margin | 28.65% |
| December 2025 vs November revenue | -24.28% |
| December 2025 retention | 69 of 109 prior buyers, or 63.30% |

North had the highest revenue at INR 2,927,193. Seating generated the most gross profit at INR 1,063,040. The generator increases October and November order volume. Treat the December decline as a demonstration of seasonal reporting, with no inference about real customers.

## Evidence and limits

- SQL and the saved Excel formula results matched all 192 monthly KPI cells, including the two undefined first-month rates. The independent Power Query and DAX path matched the same cells in Excel's Microsoft Tabular engine. A deliberate INR 1 discrepancy failed exactly one check.
- The checker validated two PivotTables, two PivotCharts and two dashboard charts, no cached worksheet errors and the model bindings in 14 Power BI visuals. All 22 report and project JSON documents passed their declared Microsoft schemas. Schema checks do not render the report.
- [Live Desktop test](checks/DesktopTest.md) passed all 192 model comparisons and both filtered DAX checks. Visual rendering and click-through behavior still require inspection. No production approval is claimed.
- The installed Excel engine used the INDEX/MATCH fallback. Each lookup has an XLOOKUP branch for compatible Excel versions. The Power Query definitions saved in Excel are reference queries. The Excel baseline uses the SQL extract and worksheet formulas so it remains independent of the DAX path.

## Project files

| Location | Purpose |
| --- | --- |
| data/ | Four source extracts. Raw contains intentionally messy data. |
| sql/migrate.sql | Typed staging, exception classification, fact load, monthly and mix views |
| checks/warehouse.sqlite | Queryable snapshot with the source and reporting objects |
| checks/ | Sales, exceptions, mix, monthly baselines and comparison evidence |
| bi/ | Report, semantic model, M queries and DAX validation query |
| src/ | Repeatable generators and checks. The included template is sufficient for rebuilding Excel. |

See [the migration runbook](MIGRATION.md) for source contracts, formulas, refresh steps, failure handling and rollback.

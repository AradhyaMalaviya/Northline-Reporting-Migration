# Migration runbook

## Set the data location

Extract the release and keep the four CSVs together. The default DataFolder parameter is `C:\Northline\data`. To use your own folder, select **Transform data > Edit parameters** in Power BI Desktop, set **DataFolder** to the full extracted data directory, apply changes and refresh. In Excel, edit the DataFolder query through **Data > Queries & Connections** in PowerPivot.xlsx before refreshing. The saved workbook has cached results. The four M queries use the same parameter within each application. Changing one workbook does not update the others.

For a local development copy, `python src/model.py --local` writes the current checkout's data path to bi/DataFolder.pq and the embedded model parameter. Run `python src/model.py` to restore the distribution default before publishing. Changing the parameter changes the recorded file fingerprints. For an unchanged release, run governance checks before saving any local overrides.

## Source contract and model

The grain is one single-product order, with a quantity of one or more. A feed with multiple lines per order needs a line key and distinct order counting before migration. The sample has 160 customers, four products, four regions and 24 consecutive periods. No actual transaction days, taxes, returns, marketing costs or customer acquisition dates are available.

```
Period   (PeriodID)   1 ─── * Sales (OrderID, PeriodID, CustomerID, ProductID,
Customer (CustomerID) 1 ─── *        Units, RevenueAmount, ProfitAmount)
Product  (ProductID)  1 ─── *
```

All relationships filter from dimension to fact. Use dimension fields for slicers. Region is the customer's assigned region throughout the sample. Product category is static. Month is ISO YYYY-MM for chronological sorting. PeriodID starts at 1, increments by one and has no gaps. There is no daily drill-down.

| Input | Transformation | Reporting field |
| --- | --- | --- |
| Raw.OrderID | Trim. Collapse 32 exact duplicate copies before filtering status. Block conflicting records for the same ID. | Sales.OrderID |
| Raw.Status | Trim and uppercase. Keep PAID. Exclude 166 CANCELLED rows. Reject unknown states in the SQL preflight. | checks/Exceptions.csv records rejected IDs and reasons |
| Raw.PeriodID | Convert to whole number and validate dimension membership | Period.PeriodID → Period.Month |
| Raw.CustomerID | Trim and uppercase | Customer.CustomerID → Customer.Region |
| Raw.ProductID | Trim and uppercase | Product.ProductID → Product.Category |
| Raw.Units | Positive whole units | Sales.Units |
| Raw.Price | Realized unit price after discounts, in INR | Units × Price → SQL Revenue and BI RevenueAmount |
| Raw.Cost | Direct unit cost in INR | Units × (Price − Cost) → SQL Profit and BI ProfitAmount |

The SQLite loader checks for contradictory source duplicates before insertion. Power Query checks order uniqueness after normalization. Run SQL preflight before BI refresh. Reconcile 3,132 input rows to 2,934 paid orders plus 198 excluded copies or cancellations. Use the supplied clean dimension files. Reject changes to grain, dimension counts, period continuity, key uniqueness or monetary precision until the scripts and test cases are adjusted. The sample assumes nonzero sales every month.

## Measures

| KPI | Definition and special cases |
| --- | --- |
| Revenue, Profit | Sum amounts on accepted rows. Profit is gross profit before overhead. |
| Orders | Count paid fact rows. |
| Buyers | Count distinct paying customers in the period. Do not sum monthly counts to get annual customers. |
| Retained | Count the intersection of this month's buyers and the immediately preceding month's buyers. January 2024 has a count of zero because there is no prior sample. |
| Margin | Total profit divided by total revenue. Never average row margins. |
| Growth | Current revenue minus prior revenue, divided by prior revenue. |
| Retention | Retained divided by prior buyers. December 2025 uses 109 prior buyers, not the 100 current buyers. |

Undefined ratios stay blank. Growth, retention and retained counts in the model require a single month. Region and category remain in scope when DAX replaces the month filter. Category retention therefore requires activity in that category in both months. Comparisons refer to the preceding calendar month even if hidden. The Excel overview and monthly extract cover all regions and categories.

## Refresh and reproducibility

Use Windows with desktop Excel, Power Query, Data Model support, Python 3.11+ and Power BI Desktop with PBIP and enhanced report format support. Run commands in PowerShell at project root. Close the workbook and project first. Archive any edited outputs. Generators replace their corresponding files. Keep the supplied template for the Excel generator.

```powershell
python -m pip install pywin32 jsonschema referencing ms-ovba==0.0.1 oletools
python src/data.py
python src/model.py
python src/report.py
python src/excel.py
python src/dax_test.py
python src/verify.py
python src/schema.py
python src/console.py
python src/accept.py
python src/governance.py
python src/review.py
```

Archive Review.xlsx before opening a new review cycle. The review generator refuses to overwrite prior feedback. The acceptance script runs the locally built macro and tests a one-rupee difference in a read-only copy. See PORTFOLIO.md for macro controls and snapshot change handling. Stop on any error. The schema check needs access to Microsoft's JSON schema host. Only use `python src/data.py --sample` to intentionally replace all input CSVs with the seeded fixture. The normal data command leaves source files unchanged. The optional template.mjs is the design source for template.xlsx and requires @oai/artifact-tool only if rebuilding that template.

1. The SQLite step loads the four CSVs into SQLite with foreign keys enabled. Review Exceptions.csv, paid counts and Mix.csv. Query the snapshot with `SELECT * FROM Monthly ORDER BY Month;`.
2. model.py produces the M files, model.bim including the measures, and Reconcile.dax. report.py produces two pages of visuals. Changing the M files alone does not edit the embedded model. Make durable changes in the generators.
3. excel.py rebuilds the workbook from the SQL fact extract, adds dimension lookups, monthly SUMIFS and a binary customer activity matrix, creates native pivots and charts, and exports recalculated cells. Rebuild after changing sources. Refresh All alone does not replace this baseline.
4. dax_test.py reads the M expressions and relationships from model.bim, imports the original CSV files through Power Query into a persistent Power Pivot model and registers ten measures. It runs the reconciliation query, writes Tabular.csv and saves PowerPivot.xlsx with a filterable model-backed PivotTable. This tests the calculation path independently of the worksheet formulas.
5. verify.py requires one row per month and compares eight metrics across all three outputs. Counts and rupees must match exactly. Ratios use absolute tolerance 0.000000001. Blank and zero differ. Never compare rounded display labels.

## Desktop acceptance and cutover

1. Open bi/Northline.pbip and refresh all tables. Confirm 2,934 Sales rows, 24 periods, 160 customers, four products and three active one-to-many relationships. Check the source folder if refresh fails.
2. Verify the first page totals against README.md. Select North and confirm revenue INR 2,927,193. Clear it and select Seating to check profit INR 1,063,040. Clear the slicers. On the second page confirm December 2025 shows 100 buyers, 69 retained, INR 511,450 revenue and INR 143,910 profit. Verify first-month growth and retention are blank.
3. In Desktop DAX Query View run bi/Reconcile.dax against the refreshed model. Export or copy the raw result including headers to checks/Desktop.csv as UTF-8 CSV or tab-separated text. Keep the nine columns in query order, decimal points, unformatted numbers, blank nulls and no total row. Do not use formatted percentages.
4. Run `python src/verify.py checks/Desktop.csv`. Require 192 passes in checks/DesktopComparison.csv. This extra file is created only when an external export is supplied. Compare in the same filter context and snapshot. On mismatch inspect rejected IDs, keys, period offsets and distinct customer counts before changing any business rule.
5. Record the snapshot date, report version, test output and finance owner approval. Run both systems in parallel for a monthly close. Publish only after the owner accepts the results. If totals drift, keep the last approved workbook in use, restore the prior project and CSV snapshot, rerun comparisons and document the incident.

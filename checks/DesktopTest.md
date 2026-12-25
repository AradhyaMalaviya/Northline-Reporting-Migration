# Northline | Live Desktop acceptance record

**25 December 2026 · Power BI Desktop 2.161.851.0 · Windows**

Opened `bi/Northline.pbip` locally and refreshed the four CSV queries with the shared DataFolder parameter set to `C:\Northline\data`. The revised report shows whole rupees on the cards, removes duplicate slicer headings and gives the customer chart enough room for full month labels. Both report pages were inspected after refresh.

[Watch the 32-second recording](../docs/Northline-demo.mp4) · [Revenue page](../docs/images/revenue.png) · [Customers page](../docs/images/customers.png) · [Model view](../docs/images/relationships.png)

## Interactive tests

The test clicked controls in Desktop’s embedded report browser. The recording uses report-only frames captured during the interactions, with captions and condensed timing. The separate model comparison uses DAX queries.

| Test | Observed result | Outcome |
| --- | --- | --- |
| Open the revenue page | INR 10,971,369 revenue, INR 3,143,149 profit, 28.65% margin and 2,934 orders | Pass |
| Select [North](../docs/images/north.png) | INR 2,927,193 revenue, INR 840,873 profit and 764 orders | Pass |
| Clear North | The cards returned to all 2,934 orders | Pass |
| Select the [Seating profit bar](../docs/images/seating.png) | The other bars dimmed and the monthly growth chart showed the highlighted contribution. The cards changed to 726 orders and INR 1,063,040 profit. | Pass |
| Clear the selection and switch to Customers | The monthly detail total showed 160 distinct customers and 2,934 orders | Pass |
| Select [Seating](../docs/images/category-detail.png) on Customers | The table showed 158 customers, 726 orders and INR 5,432,000 revenue | Pass |
| Clear Seating and select [North](../docs/images/north-detail.png) | The table showed 40 customers and 764 orders | Pass |
| Clear North | The table returned to 160 customers and INR 10,971,369 revenue | Pass |

## Data acceptance

The [Desktop export](Desktop.csv) came directly from the refreshed model using the bundled ADOMD client. [Counts and filter checks](DesktopFilters.csv) returned 2,934 sales, 160 customers, four products and 24 periods. The [192 comparisons](DesktopComparison.csv) against SQLite, Excel formulas and Power Pivot passed with no discrepancies. Counts and rupees must match exactly. Ratios allow an absolute difference of 1e-9. Missing prior-period rates stay blank.

To repeat, refresh Northline in Desktop, then run `./src/desktop_test.ps1 -Port <port>` from the project root using the current local Analysis Services port. The port changes on restart. To check the saved extracts only, run `python src/verify.py checks/Desktop.csv`.

## Scope

This was a local technical test of the listed paths using synthetic data. Excel acceptance also checked both PivotChart filters and the VBA control’s response to a one-rupee mismatch. The [stakeholder workflow](../Review.xlsx) is a simulation. Business sign-off, an actual parallel financial close and deployment to the Power BI service were outside the test.

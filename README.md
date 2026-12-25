# Northline | Excel to Power BI reporting migration

**[Portfolio walkthrough](PORTFOLIO.md)** · [Watch the 32-second demo](https://github.com/AradhyaMalaviya/Northline-Reporting-Migration/releases/download/v1.1.0/Northline-demo.mp4) · [Download the project ZIP](https://github.com/AradhyaMalaviya/Northline-Reporting-Migration/releases/download/v1.1.0/Northline-Migration.zip) · [Test results](checks/DesktopTest.md)

Can a finance team replace its monthly Excel report without changing the numbers? This prototype compares **eight KPIs over 24 months** across SQLite, Excel, Power Pivot and Power BI Desktop. All [192 monthly comparisons](checks/DesktopComparison.csv) passed. The retailer, transactions and stakeholder review are simulated.

![Power BI Desktop revenue page with four KPI cards, monthly revenue and profit, category profit and growth](docs/images/revenue.png)

The sample contains 2,934 paid orders after removing 32 duplicate copies and 166 cancellations. North generated the most revenue at **INR 2,927,193**. Seating earned the most gross profit at **INR 1,063,040**. [See what happens when you select Seating](docs/images/seating.png).

## Customer retention

![Power BI Desktop customer page with buyer trends, monthly retention and drill-down table](docs/images/customers.png)

In December 2025, 69 of November’s 109 buyers came back. That gives **63.30% retention**. December’s 100 active buyers answer a different question. The first month has no previous cohort, so its retention rate stays blank.

## Excel and Power Pivot

| [Excel dashboard](docs/images/excel.png) | [Power Pivot results](docs/images/power-pivot.png) |
| --- | --- |
| ![Native Excel export showing the December 2025 dashboard](docs/images/excel.png) | ![Excel Data Model PivotTable with monthly measures](docs/images/power-pivot.png) |
| Change Overview C4 in [Northline.xlsx](Northline.xlsx) to update the charts. Pivot has two independent PivotCharts. | Filter [PowerPivot.xlsx](PowerPivot.xlsx) by region or category. Its embedded model contains four tables, three relationships and ten DAX measures. |

<details>
<summary>Inspect the shared star schema in Power BI Model view</summary>

![Power BI Desktop relationship view for the same four tables used in Power Pivot](docs/images/relationships.png)

The [model builder](src/model.py) defines the Power BI tables, relationships and measures. The [Power Pivot builder](src/dax_test.py) reads the same definitions into Excel. The workbook images are native Excel exports. The relationship image comes from Power BI Desktop.

</details>

## Run it locally

1. [Download and extract the release](https://github.com/AradhyaMalaviya/Northline-Reporting-Migration/releases/latest). Open **Northline.xlsx** for the cached Excel dashboard. No macros are needed to view it.
2. Open **bi/Northline.pbip** in Power BI Desktop on Windows. Under **Transform data → Edit parameters**, set **DataFolder** to the extracted `data` directory containing the four CSVs. Apply the change and choose **Refresh**. The project ships without a data cache.
3. To refresh **PowerPivot.xlsx**, set its **DataFolder** query in Excel under **Data → Queries & Connections**. The two applications store the parameter separately. Both default to `C:\Northline\data`. No source-code edits are required.
4. Select **North** on the revenue page. Expect 764 orders. Clear North, click the **Seating** bar and watch the growth chart highlight the selected category. Clear it before switching pages. [See the recorded test cases](checks/DesktopTest.md).

## Reproduce the checks

The database is **SQLite**. [Inspect the SQL](sql/migrate.sql) or open the [database snapshot](checks/warehouse.sqlite) in a SQLite client. With Python 3.11+ in a clean checkout, these checks use the standard library and the saved extracts.

```sh
python src/verify.py checks/Desktop.csv
python src/governance.py
```

For a fresh Desktop export, the Windows rebuild, optional VBA close procedure and rollback steps, see the [migration runbook](MIGRATION.md). The [VBA source](src/Reporting.bas) is provided for review. The Excel build used the INDEX/MATCH compatibility fallback for XLOOKUP.

**Acceptance scope.** The Desktop refresh, report interactions and workbook checks were executed locally. [Review.xlsx](Review.xlsx) is a simulated acceptance checklist with seven pending decisions. No production deployment or external stakeholder approval is claimed.

https://github.com/user-attachments/assets/79a85b38-340d-47f2-a297-a9303ee5ee33

# Northline | From Excel to Power BI

**December revenue fell 24.3%. Where would you look first?** Follow the one-minute walkthrough above, or investigate the drop yourself using the dashboard views below.

[Download the video](https://raw.githubusercontent.com/AradhyaMalaviya/Northline-Reporting-Migration/main/docs/Northline-Interactive-Walkthrough.mp4) · [Explore the report](#explore-the-report) · [Run it locally](#run-it-locally) · [Check the numbers](#check-the-numbers)

Northline is a simulated retailer moving its monthly finance report from Excel to Power BI. The team needs to explain changes in sales and keep the numbers consistent. Across two years of synthetic orders, **all [192 monthly comparisons](checks/DesktopComparison.csv) passed**.

## Explore the report

Start with the full two-year view. The bars on the right rank product categories by **gross profit**. Can the most profitable category also account for most of December’s **revenue decline**?

![Northline revenue dashboard with 2,934 paid orders, monthly revenue and profit, category profit and month-over-month growth](docs/images/revenue.png)

**Pick a question to reveal the corresponding report view.** These are saved Power BI screenshots. [Open the project locally](#run-it-locally) to try your own filters.

<details>
<summary><strong>01 &nbsp; Which category accounted for most of the drop?</strong></summary>

**Seating accounted for 56% of the net decline.** Selecting its profit bar narrows the two-year report to 726 orders and highlights the category’s contribution to monthly growth.

![Seating selected in Power BI with 726 orders and ₹1,063,040 in gross profit](docs/images/seating.png)

To isolate December, compare [monthly revenue by category](checks/Mix.csv) across all regions.

| Category | November 2025 | December 2025 | Change |
| --- | ---: | ---: | ---: |
| **Seating** | ₹335,680 | ₹243,200 | **−₹92,480** |
| Audio | ₹170,640 | ₹126,180 | −₹44,460 |
| Storage | ₹67,870 | ₹34,430 | −₹33,440 |
| Lighting | ₹101,292 | ₹107,640 | +₹6,348 |
| **Total** | **₹675,482** | **₹511,450** | **−₹164,032** |

Seating buyers fell from **37 to 28**, and orders fell from **44 to 31**. That gives the team a starting point. The sales data alone cannot tell us why those shoppers bought less.

[Run the category query](#check-the-numbers) · [See Seating buyers in Power BI](docs/images/category-detail.png)

</details>

<details>
<summary><strong>02 &nbsp; Which region brought in the most revenue?</strong></summary>

**North led with ₹2,927,193 across 764 paid orders.** Compare the cards and monthly trend with the unfiltered report above.

![North selected on the revenue page with 764 orders, ₹840,873 profit and a 28.73% margin](docs/images/north.png)

[Switch to the North customer view](docs/images/north-detail.png) to see how many distinct buyers placed those orders.

</details>

<details>
<summary><strong>03 &nbsp; December had 100 buyers. Why was retention 63.3%?</strong></summary>

**69 of November’s 109 buyers returned in December.** Divide 69 by 109 to get 63.3%. December’s 100 active buyers include everyone who bought that month, including 31 who did not buy in November.

![Customers page showing active and returning buyers, retention by month and the monthly detail table](docs/images/customers.png)

The first month stays blank because there is no previous month to compare. [Trace the monthly figures](checks/Monthly.csv) or [inspect the retention calculation](sql/migrate.sql).

</details>

## Run it locally

[Download the project ZIP](https://github.com/AradhyaMalaviya/Northline-Reporting-Migration/archive/refs/heads/main.zip) and extract the folder. Choose the tool you want to explore. **Excel is the quickest start** and the dashboard needs no macros.

| Open | Try this | What to watch |
| --- | --- | --- |
| [Northline.xlsx](Northline.xlsx) in Excel | On **Overview**, set **C4** to `2025-11`, then select `2025-12`. | Revenue falls from ₹675,482 to ₹511,450 and the six-month charts shift. |
| [PowerPivot.xlsx](PowerPivot.xlsx) in Excel | On **Performance**, set **Region** to **North**, then clear it. | Compare the filtered revenue with the North view above. |
| [bi/Northline.pbip](bi/Northline.pbip) in Power BI Desktop for Windows | Complete the refresh below. Select **North**, clear it, then click the **Seating** profit bar. | Orders change from 764 to 2,934 to 726. Clear the selection before exploring **Customers**. |

**First Power BI refresh**  ·  The project ships without a data cache. Go to **Transform data → Edit parameters**, set **DataFolder** to the extracted `data` folder containing the four CSV files, apply the change and select **Refresh**.

**Refreshing Power Pivot**  ·  Set **DataFolder** separately in Excel under **Data → Queries & Connections**. Both applications default to `C:\Northline\data`.

<details>
<summary><strong>Preview the Excel and Power Pivot workbooks</strong></summary>

![Excel Overview sheet with December revenue, gross profit, growth and retention](docs/images/excel.png)

![Power Pivot performance table with monthly measures and region and category filters](docs/images/power-pivot.png)

</details>

<details>
<summary><strong>How does one filter update the report?</strong></summary>

Each sale links to a customer, product and reporting period. Selecting a category filters the matching sales. Power Pivot and Power BI share the same four tables, three relationships and ten DAX measures.

![Power BI Model view with Customer, Period and Product connected to Sales](docs/images/relationships.png)

[Power BI model](src/model.py) · [Power Pivot builder](src/dax_test.py) · [Field lineage](checks/Lineage.csv)

</details>

## Check the numbers

The [SQL pipeline](sql/migrate.sql) starts with **3,132 rows**. It excludes [32 duplicate copies and 166 cancellations](checks/Exceptions.csv), leaving **2,934 paid orders**. The [comparison file](checks/DesktopComparison.csv) checks eight metrics for each of 24 months across SQLite, Excel, Power Pivot and Power BI Desktop.

<details>
<summary><strong>Run the category query behind the video</strong></summary>

Open [warehouse.sqlite](checks/warehouse.sqlite) in a SQLite client. This query compares November and December across all regions, starting with the largest revenue loss.

```sql
SELECT Category,
       SUM(CASE WHEN Month = '2025-11' THEN Revenue ELSE 0 END) AS November,
       SUM(CASE WHEN Month = '2025-12' THEN Revenue ELSE 0 END) AS December,
       SUM(CASE WHEN Month = '2025-12' THEN Revenue ELSE -Revenue END) AS Change_INR
FROM Mix
WHERE Month IN ('2025-11', '2025-12')
GROUP BY Category
ORDER BY Change_INR;
```

Try adding `AND Region = 'North'` before `GROUP BY`. Does the same category lead the decline there?

</details>

<details>
<summary><strong>Reproduce the 192 comparisons and 10 technical controls</strong></summary>

From the extracted project root, run these commands with Python 3.11 or newer. They use the standard library and saved extracts.

```sh
python src/verify.py checks/Desktop.csv
python src/governance.py
```

Counts and whole rupees must match exactly. Rates allow an absolute difference of 0.000000001. [Desktop test results](checks/DesktopTest.md) document the local refresh and filter tests. [Governance results](checks/Governance.csv) cover duplicate IDs, missing keys and other controls.

</details>

[Five-minute portfolio tour](PORTFOLIO.md) · [Migration and rollback guide](MIGRATION.md) · [Optional VBA close check](src/Reporting.bas) · [Review workbook](Review.xlsx)

The retailer and stakeholder review are simulated. The checks cover local technical testing. Business approval and production deployment remain outside the project scope.

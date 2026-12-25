-- SQLite 3.35+ | one paid order per row, monetary amounts in whole INR
CREATE TABLE Sales(
 OrderID TEXT PRIMARY KEY, PeriodID INTEGER REFERENCES Period,
 CustomerID TEXT REFERENCES Customer, ProductID TEXT REFERENCES Product,
 Units INTEGER CHECK(Units>0), Revenue INTEGER, Profit INTEGER
);
CREATE VIEW Staged AS
WITH typed AS (
 SELECT trim(OrderID) AS OrderID, CAST(PeriodID AS INTEGER) AS PeriodID,
 upper(trim(CustomerID)) AS CustomerID, upper(trim(ProductID)) AS ProductID,
 CAST(Units AS INTEGER) AS Units, CAST(Price AS INTEGER) AS Price,
 CAST(Cost AS INTEGER) AS Cost, upper(trim(Status)) AS Status,
 ROW_NUMBER() OVER(PARTITION BY trim(OrderID) ORDER BY rowid) AS seq
 FROM Raw
)
SELECT *, CASE WHEN seq>1 THEN 'Duplicate' WHEN Status!='PAID' THEN 'Cancelled'
 ELSE 'Accepted' END AS Decision FROM typed;

INSERT INTO Sales
SELECT OrderID, PeriodID, CustomerID, ProductID, Units, Units*Price, Units*(Price-Cost)
FROM Staged WHERE Decision='Accepted';

CREATE VIEW Monthly AS
WITH buyers AS (
 SELECT DISTINCT PeriodID,CustomerID FROM Sales
), cohort AS (
 SELECT b.PeriodID,COUNT(*) AS Buyers,COUNT(p.CustomerID) AS Retained
 FROM buyers b LEFT JOIN buyers p ON p.CustomerID=b.CustomerID AND p.PeriodID=b.PeriodID-1
 GROUP BY b.PeriodID
), totals AS (
 SELECT d.PeriodID,d.Month,SUM(s.Revenue) AS Revenue,SUM(s.Profit) AS Profit,
 COUNT(*) AS Orders,c.Buyers,c.Retained
 FROM Sales s JOIN Period d USING(PeriodID) JOIN cohort c USING(PeriodID)
 GROUP BY d.PeriodID,d.Month,c.Buyers,c.Retained
), prior AS (
 SELECT *,LAG(Revenue) OVER(ORDER BY PeriodID) AS PrevSales,
 LAG(Buyers) OVER(ORDER BY PeriodID) AS PrevBuyers FROM totals
)
SELECT Month,Revenue,Profit,Orders,Buyers,Retained,
 1.0*Profit/NULLIF(Revenue,0) AS Margin,
 1.0*(Revenue-PrevSales)/NULLIF(PrevSales,0) AS Growth,
 1.0*Retained/NULLIF(PrevBuyers,0) AS Retention FROM prior ORDER BY PeriodID;

CREATE VIEW Mix AS
SELECT d.Month,c.Region,p.Category,SUM(s.Revenue) AS Revenue,SUM(s.Profit) AS Profit
FROM Sales s JOIN Period d USING(PeriodID) JOIN Product p USING(ProductID)
JOIN Customer c USING(CustomerID) GROUP BY d.Month,c.Region,p.Category;


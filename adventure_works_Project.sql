/* =====================================================================
   ADVENTURE WORKS SALES ANALYTICS - CORRECTED SQL (MySQL 8)
   Run top to bottom. Each section is one task from the questionnaire.
   Note: `ï»¿` in some column names is a hidden BOM from the CSV import.
   Names are kept exactly as in your tables so nothing breaks.
   ===================================================================== */

CREATE DATABASE IF NOT EXISTS adventure_works;
USE adventure_works;

/* ---------------------------------------------------------------------
   STEP 0: CHECK ALL TABLES LOADED (row counts)
   --------------------------------------------------------------------- */
SELECT 'DimCustomer' AS TableName, COUNT(*) AS TotalRows FROM DimCustomer
UNION ALL SELECT 'DimDate', COUNT(*) FROM DimDate
UNION ALL SELECT 'DimProduct', COUNT(*) FROM dimproduct_clean_5columns
UNION ALL SELECT 'DimProdCategory', COUNT(*) FROM DimProductCategory
UNION ALL SELECT 'DimProdSubCategory', COUNT(*) FROM DimProdSubCategory
UNION ALL SELECT 'DimSalesTerritory', COUNT(*) FROM DimSalesTerritory
UNION ALL SELECT 'Fact_Internet_Sales', COUNT(*) FROM Fact_Internet_Sales
UNION ALL SELECT 'Fact_Internet_Sales_New', COUNT(*) FROM Fact_Internet_Sales_New;

/* ---------------------------------------------------------------------
   TASK 0: UNION OF TWO FACT TABLES
   Expected rows: 5,627 + 54,771 = 60,398
   --------------------------------------------------------------------- */
DROP TABLE IF EXISTS Sales;
CREATE TABLE Sales AS
SELECT * FROM Fact_Internet_Sales
UNION ALL
SELECT * FROM Fact_Internet_Sales_New;

SELECT COUNT(*) AS TotalSalesRecords FROM Sales;   -- must be 60398

/* ---------------------------------------------------------------------
   PRODUCT DIMENSION (Product + SubCategory + Category in one table)
   Used for category-wise analysis in Task 12.
   --------------------------------------------------------------------- */
DROP TABLE IF EXISTS ProductDimension;
CREATE TABLE ProductDimension AS
SELECT
    p.`ï»¿ProductKey`               AS ProductKey,
    p.EnglishProductName            AS ProductName,
    p.`Unit price`                  AS Unit_Price,
    p.StandardCost,
    p.ProductSubcategoryKey,
    s.EnglishProductSubcategoryName AS SubcategoryName,
    s.ProductCategoryKey,
    c.EnglishProductCategoryName    AS CategoryName
FROM dimproduct_clean_5columns p
LEFT JOIN dimprodsubcategory s
       ON p.ProductSubcategoryKey = s.`ï»¿ProductSubcategoryKey`
LEFT JOIN dimproductcategory c
       ON s.ProductCategoryKey = c.`ï»¿ProductCategoryKey`;

SELECT * FROM ProductDimension LIMIT 10;

/* ---------------------------------------------------------------------
   TASKS 1 to 6: ONE VIEW WITH ALL CALCULATED COLUMNS  (SalesFinal)
   Task 1  -> ProductName (lookup from product table)
   Task 2  -> CustomerFullName, Unit_Price (from PRODUCT table)
   Task 3  -> Date, Year, Month_No, Month_Full_Name, Quarter, YearMonth,
              WeekdayNo, WeekdayName, FinancialMonth, FinancialQuarter
   Task 4  -> SalesAmount
   Task 5  -> ProductionCost
   Task 6  -> Profit
   Financial year starts in JULY (July = month 1), same as your Excel.
   --------------------------------------------------------------------- */
CREATE OR REPLACE VIEW SalesFinal AS
SELECT
    s.SalesOrderNumber,
    s.`ï»¿ProductKey`                                  AS ProductKey,
    s.CustomerKey,
    s.SalesTerritoryKey,
    s.OrderDateKey,
    s.OrderQuantity,
    s.UnitPriceDiscountPct,

    /* Task 1 */
    p.ProductName,
    p.SubcategoryName,
    p.CategoryName,

    /* Task 2 */
    CONCAT_WS(' ', c.FirstName, c.LastName)           AS CustomerFullName,
    p.Unit_Price,
    p.StandardCost,

    /* Task 3 */
    s.OrderDate                                       AS `Date`,
    YEAR(s.OrderDate)                                 AS `Year`,
    MONTH(s.OrderDate)                                AS Month_No,
    MONTHNAME(s.OrderDate)                            AS Month_Full_Name,
    CONCAT('Q', QUARTER(s.OrderDate))                 AS `Quarter`,
    DATE_FORMAT(s.OrderDate, '%Y-%b')                 AS YearMonth,
    DAYOFWEEK(s.OrderDate)                            AS WeekdayNo,   -- Sunday = 1
    DAYNAME(s.OrderDate)                              AS WeekdayName,
    CASE WHEN MONTH(s.OrderDate) >= 7
         THEN MONTH(s.OrderDate) - 6
         ELSE MONTH(s.OrderDate) + 6 END              AS FinancialMonth,
    CASE WHEN MONTH(s.OrderDate) BETWEEN 7 AND 9  THEN 'FQ1'
         WHEN MONTH(s.OrderDate) BETWEEN 10 AND 12 THEN 'FQ2'
         WHEN MONTH(s.OrderDate) BETWEEN 1 AND 3  THEN 'FQ3'
         ELSE 'FQ4' END                               AS FinancialQuarter,

    /* Task 4: unit price x quantity x (1 - discount) */
    p.Unit_Price * s.OrderQuantity * (1 - s.UnitPriceDiscountPct)  AS SalesAmount,

    /* Task 5: standard cost x quantity */
    p.StandardCost * s.OrderQuantity                               AS ProductionCost,

    /* Task 6: sales amount - production cost */
    (p.Unit_Price * s.OrderQuantity * (1 - s.UnitPriceDiscountPct))
      - (p.StandardCost * s.OrderQuantity)                         AS Profit
FROM
    (SELECT *, STR_TO_DATE(CAST(OrderDateKey AS CHAR), '%Y%m%d') AS OrderDate
     FROM Sales) s
LEFT JOIN ProductDimension p ON s.`ï»¿ProductKey`  = p.ProductKey
LEFT JOIN DimCustomer      c ON s.CustomerKey     = c.`ï»¿CustomerKey`;

/* CHECKS: row count must still be 60398 (more rows = duplicate keys) */
SELECT COUNT(*) AS RowsInView FROM SalesFinal;
SELECT * FROM SalesFinal LIMIT 20;

/* ---------------------------------------------------------------------
   TASK 7: MONTH-WISE SALES (add a WHERE Year = 2013 to filter one year)
   --------------------------------------------------------------------- */
SELECT Month_No, Month_Full_Name, ROUND(SUM(SalesAmount), 2) AS Sales
FROM SalesFinal
-- WHERE `Year` = 2013
GROUP BY Month_No, Month_Full_Name
ORDER BY Month_No;

/* TASK 8: YEAR-WISE SALES (bar chart) */
SELECT `Year`, ROUND(SUM(SalesAmount), 2) AS Sales
FROM SalesFinal
GROUP BY `Year`
ORDER BY `Year`;

/* TASK 9: MONTH-WISE SALES (line chart), year and month together */
SELECT YearMonth, ROUND(SUM(SalesAmount), 2) AS Sales
FROM SalesFinal
GROUP BY YearMonth, `Year`, Month_No
ORDER BY `Year`, Month_No;

/* TASK 10: QUARTER-WISE SALES (pie chart) */
SELECT `Quarter`, ROUND(SUM(SalesAmount), 2) AS Sales
FROM SalesFinal
GROUP BY `Quarter`
ORDER BY `Quarter`;

/* TASK 11: SALES vs PRODUCTION COST vs PROFIT BY YEAR (combo chart) */
SELECT `Year`,
       ROUND(SUM(SalesAmount), 2)    AS Sales,
       ROUND(SUM(ProductionCost), 2) AS ProductionCost,
       ROUND(SUM(Profit), 2)         AS Profit
FROM SalesFinal
GROUP BY `Year`
ORDER BY `Year`;

/* ---------------------------------------------------------------------
   TASK 12: KPIs AND PERFORMANCE BY PRODUCT, CUSTOMER, REGION, CATEGORY
   --------------------------------------------------------------------- */
/* KPI summary */
SELECT ROUND(SUM(SalesAmount), 2)                         AS TotalSales,
       ROUND(SUM(ProductionCost), 2)                      AS TotalProductionCost,
       ROUND(SUM(Profit), 2)                              AS TotalProfit,
       ROUND(SUM(Profit) / SUM(SalesAmount) * 100, 2)     AS ProfitMarginPct,
       COUNT(DISTINCT SalesOrderNumber)                   AS TotalOrders
FROM SalesFinal;

/* Top 10 products by sales */
SELECT ProductName, ROUND(SUM(SalesAmount), 2) AS Sales, ROUND(SUM(Profit), 2) AS Profit
FROM SalesFinal
GROUP BY ProductKey, ProductName
ORDER BY Sales DESC
LIMIT 10;

/* Top 10 customers by sales */
SELECT CustomerFullName, ROUND(SUM(SalesAmount), 2) AS Sales, ROUND(SUM(Profit), 2) AS Profit
FROM SalesFinal
GROUP BY CustomerKey, CustomerFullName
ORDER BY Sales DESC
LIMIT 10;

/* Region-wise sales */
SELECT t.SalesTerritoryRegion AS Region,
       ROUND(SUM(f.SalesAmount), 2) AS Sales,
       ROUND(SUM(f.Profit), 2)      AS Profit
FROM SalesFinal f
LEFT JOIN DimSalesTerritory t ON f.SalesTerritoryKey = t.`ï»¿SalesTerritoryKey`
GROUP BY t.SalesTerritoryRegion
ORDER BY Sales DESC;

/* Category-wise sales */
SELECT CategoryName, ROUND(SUM(SalesAmount), 2) AS Sales, ROUND(SUM(Profit), 2) AS Profit
FROM SalesFinal
GROUP BY CategoryName
ORDER BY Sales DESC;

/* Weekday-wise sales */
SELECT WeekdayNo, WeekdayName, ROUND(SUM(SalesAmount), 2) AS Sales
FROM SalesFinal
GROUP BY WeekdayNo, WeekdayName
ORDER BY WeekdayNo;

/* Financial-quarter-wise sales */
SELECT FinancialQuarter, ROUND(SUM(SalesAmount), 2) AS Sales
FROM SalesFinal
GROUP BY FinancialQuarter
ORDER BY FinancialQuarter;

/* ---------------------------------------------------------------------
   FINAL CHECK: compare these 3 totals with Excel and Power BI.
   If they match in all tools, your project is verified.
   --------------------------------------------------------------------- */
SELECT ROUND(SUM(SalesAmount), 2)    AS TotalSales,
       ROUND(SUM(ProductionCost), 2) AS TotalProductionCost,
       ROUND(SUM(Profit), 2)         AS TotalProfit
FROM SalesFinal;

-- ================================================================
-- DAP MAJOR CAPSTONE - SQLITE QUERIES
-- Run AFTER the Python/Colab script has created dap_capstone.db.
-- Open the database file in DB Browser for SQLite / SQLiteStudio.
-- Main table: orders_clean
-- ================================================================

-- 1. Inspect table structure and record count
PRAGMA table_info(orders_clean);
SELECT COUNT(*) AS total_records FROM orders_clean;

-- 2. SELECT, DISTINCT and basic filtering
SELECT * FROM orders_clean LIMIT 10;
SELECT DISTINCT Region FROM orders_clean ORDER BY Region;
SELECT DISTINCT End_Market FROM orders_clean ORDER BY End_Market;
SELECT Order_ID, Order_Date, Region, End_Market, Order_Value_USD_K
FROM orders_clean
WHERE Order_Value_USD_K >= 1000
ORDER BY Order_Value_USD_K DESC;

-- 3. AND, OR, IN and BETWEEN
SELECT Order_ID, Region, End_Market, Gross_Margin_Pct
FROM orders_clean
WHERE Region IN ('Americas', 'EMEA')
  AND Gross_Margin_Pct BETWEEN 40 AND 70;

-- ================================================================
-- BUSINESS PROBLEM 1: REVENUE AND MARGIN HOT SPOTS
-- ================================================================

-- Revenue and average margin by region
SELECT Region, COUNT(*) AS Order_Lines,
       ROUND(SUM(Order_Value_USD_K), 2) AS Revenue_USD_K,
       ROUND(AVG(Gross_Margin_Pct), 2) AS Average_Gross_Margin_Pct
FROM orders_clean
GROUP BY Region
ORDER BY Revenue_USD_K DESC;

-- Revenue and margin by end market and product family
SELECT End_Market, Product_Family,
       ROUND(SUM(Order_Value_USD_K), 2) AS Revenue_USD_K,
       ROUND(AVG(Gross_Margin_Pct), 2) AS Average_Gross_Margin_Pct
FROM orders_clean
GROUP BY End_Market, Product_Family
ORDER BY Revenue_USD_K DESC;

-- HAVING: identify region-market segments above a revenue threshold
SELECT Region, End_Market,
       ROUND(SUM(Order_Value_USD_K), 2) AS Revenue_USD_K
FROM orders_clean
GROUP BY Region, End_Market
HAVING SUM(Order_Value_USD_K) > 10000
ORDER BY Revenue_USD_K DESC;

-- ================================================================
-- BUSINESS PROBLEM 2: DEMAND TREND AND SEASONALITY
-- ================================================================

-- Monthly demand and revenue
SELECT strftime('%Y-%m', Order_Date) AS Order_Month,
       ROUND(SUM(Order_Quantity_K), 2) AS Quantity_K,
       ROUND(SUM(Order_Value_USD_K), 2) AS Revenue_USD_K,
       COUNT(*) AS Order_Lines
FROM orders_clean
WHERE Order_Date IS NOT NULL
GROUP BY strftime('%Y-%m', Order_Date)
ORDER BY Order_Month;

-- Monthly demand by end market
SELECT strftime('%Y-%m', Order_Date) AS Order_Month, End_Market,
       ROUND(SUM(Order_Quantity_K), 2) AS Quantity_K
FROM orders_clean
WHERE Order_Date IS NOT NULL
GROUP BY strftime('%Y-%m', Order_Date), End_Market
ORDER BY Order_Month, End_Market;

-- Compare long-term agreements and spot orders
SELECT Contract_Type,
       ROUND(SUM(Order_Quantity_K), 2) AS Quantity_K,
       COUNT(*) AS Order_Lines
FROM orders_clean
GROUP BY Contract_Type
ORDER BY Quantity_K DESC;

-- ================================================================
-- BUSINESS PROBLEM 3: WHAT DRIVES GROSS MARGIN?
-- ================================================================

-- Average discount and margin by customer type
SELECT Customer_Type, COUNT(*) AS Order_Lines,
       ROUND(AVG(Discount_Pct), 2) AS Average_Discount_Pct,
       ROUND(AVG(Gross_Margin_Pct), 2) AS Average_Gross_Margin_Pct,
       ROUND(SUM(Order_Value_USD_K), 2) AS Revenue_USD_K
FROM orders_clean
GROUP BY Customer_Type
HAVING COUNT(*) >= 20
ORDER BY Average_Gross_Margin_Pct DESC;

-- Margin by discount band
SELECT CASE
         WHEN Discount_Pct < 5 THEN 'Below 5%'
         WHEN Discount_Pct < 10 THEN '5% to below 10%'
         WHEN Discount_Pct < 15 THEN '10% to below 15%'
         ELSE '15% and above'
       END AS Discount_Band,
       COUNT(*) AS Order_Lines,
       ROUND(AVG(Gross_Margin_Pct), 2) AS Average_Gross_Margin_Pct
FROM orders_clean
WHERE Discount_Pct IS NOT NULL AND Gross_Margin_Pct IS NOT NULL
GROUP BY Discount_Band
ORDER BY Average_Gross_Margin_Pct DESC;

-- Contract type and customer type margin comparison
SELECT Customer_Type, Contract_Type,
       ROUND(AVG(Gross_Margin_Pct), 2) AS Average_Gross_Margin_Pct,
       ROUND(AVG(Discount_Pct), 2) AS Average_Discount_Pct,
       COUNT(*) AS Order_Lines
FROM orders_clean
GROUP BY Customer_Type, Contract_Type
ORDER BY Customer_Type, Average_Gross_Margin_Pct DESC;

-- ================================================================
-- BUSINESS PROBLEM 4: DELIVERY RELIABILITY AND SATISFACTION
-- ================================================================

-- On-time delivery rate by manufacturing site using CASE WHEN
SELECT Manufacturing_Site, COUNT(*) AS Order_Lines,
       ROUND(100.0 * SUM(CASE WHEN On_Time_Delivery = 'Yes' THEN 1 ELSE 0 END) / COUNT(*), 2) AS On_Time_Rate_Pct,
       ROUND(AVG(Delay_Days), 2) AS Average_Delay_Days,
       ROUND(AVG(Defect_PPM), 2) AS Average_Defect_PPM,
       ROUND(AVG(Customer_Satisfaction_Score), 2) AS Average_Satisfaction
FROM orders_clean
GROUP BY Manufacturing_Site
ORDER BY On_Time_Rate_Pct ASC;

-- Automotive-specific quality and delivery performance
SELECT Manufacturing_Site, COUNT(*) AS Automotive_Order_Lines,
       ROUND(AVG(Delay_Days), 2) AS Average_Delay_Days,
       ROUND(AVG(Defect_PPM), 2) AS Average_Defect_PPM,
       ROUND(AVG(Customer_Satisfaction_Score), 2) AS Average_Satisfaction
FROM orders_clean
WHERE End_Market = 'Automotive'
GROUP BY Manufacturing_Site
ORDER BY Average_Defect_PPM DESC;

-- Site x end market comparison
SELECT Manufacturing_Site, End_Market,
       COUNT(*) AS Order_Lines,
       ROUND(100.0 * SUM(CASE WHEN On_Time_Delivery = 'Yes' THEN 1 ELSE 0 END) / COUNT(*), 2) AS On_Time_Rate_Pct,
       ROUND(AVG(Defect_PPM), 2) AS Average_Defect_PPM,
       ROUND(AVG(Customer_Satisfaction_Score), 2) AS Average_Satisfaction
FROM orders_clean
GROUP BY Manufacturing_Site, End_Market
ORDER BY End_Market, On_Time_Rate_Pct;

-- ================================================================
-- JOIN DEMONSTRATION
-- ================================================================

-- Create a region lookup table and demonstrate an INNER JOIN.
DROP TABLE IF EXISTS dim_region;
CREATE TABLE dim_region AS
SELECT DISTINCT Region AS name
FROM orders_clean
WHERE Region IS NOT NULL;

SELECT o.Order_ID, r.name AS Region, o.End_Market, o.Order_Value_USD_K
FROM orders_clean AS o
INNER JOIN dim_region AS r
    ON o.Region = r.name
ORDER BY o.Order_Date
LIMIT 25;

-- ================================================================
-- DATA QUALITY CHECKS AFTER IMPORT
-- ================================================================
SELECT COUNT(*) AS duplicate_order_ids
FROM (SELECT Order_ID FROM orders_clean GROUP BY Order_ID HAVING COUNT(*) > 1);

SELECT COUNT(*) AS missing_gross_margin
FROM orders_clean WHERE Gross_Margin_Pct IS NULL;

SELECT COUNT(*) AS invalid_satisfaction_scores
FROM orders_clean
WHERE Customer_Satisfaction_Score IS NOT NULL
  AND Customer_Satisfaction_Score NOT BETWEEN 1 AND 10;

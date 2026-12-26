-- Monthly success rate and balance
SELECT Month,
       COUNT(*) AS shipments,
       SUM(On_Time) AS on_time,
       ROUND(SUM(On_Time) * 100.0 / COUNT(*), 1) AS success_pct,
       SUM(Balance_USD) AS balance_usd
FROM shipments
GROUP BY Month
ORDER BY Month;

-- Average delay and balance by route
SELECT Origin_Country, Destination_Country,
       COUNT(*) AS shipments,
       ROUND(AVG(Delay_Days), 2) AS avg_delay_days,
       SUM(Balance_USD) AS balance_usd
FROM shipments
GROUP BY Origin_Country, Destination_Country
ORDER BY balance_usd DESC;

-- Product performance
SELECT Product,
       COUNT(*) AS shipments,
       ROUND(SUM(On_Time) * 100.0 / COUNT(*), 1) AS success_pct,
       SUM(Balance_USD) AS balance_usd
FROM shipments
GROUP BY Product
ORDER BY balance_usd DESC;

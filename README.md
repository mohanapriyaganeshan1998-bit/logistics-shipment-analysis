# logistics-shipment-analysis
Analysis of 50 India export shipments (Jan–Jun 2026). Built with Python, Excel, SQL and HTML/JavaScript to track on-time rates, delays and unpaid balances by month, route and product. Key findings: 48% on time, 96,400 USD outstanding, Pharma the largest balance.

## Project Description

This project analyses 50 export shipments from India to five international destinations between January and June 2026. The data covers planned and actual delivery dates, delay days, invoice and received amounts, and product types.

The analysis calculates on-time success rates, average delays, and balances outstanding by month, route, and product. It uses Python for cleaning and calculations, Excel for the data and review sheets, SQL for queries, and HTML/JavaScript for the interactive dashboard.

**Key findings:** 48% of shipments arrived on time, 96,400 USD remains unpaid, and Pharma has the largest outstanding balance. March had the lowest success rate at 30%.

**Files:**
- `shipment_full_analysis.xlsx`: the shipment data and summaries
- `queries.sql`: SQL queries for monthly, route, and product analysis
- `download.png` and `download (1).png`: monthly and product charts

## Charts

![Monthly charts](download.png)

![Product charts](download%20(1).png)

## Analysis Sections

### 1. Product Breakdown
This section shows, for each product, the number of shipments, the invoiced value, the amount received, and the balance still outstanding. It shows which goods bring in the most revenue and which carry the most unpaid value, so payment follow-up can be focused where it matters most.

### 2. Gross Value by Route
This section shows the total invoiced, received, and outstanding value for each export route, from origin country to destination country. It shows which destinations generate the most business and where payments are lagging.

### 3. Monthly Gross Trend
This section shows the invoiced and received value for each month. It shows whether shipping volume is growing or falling, and whether collections keep pace with billing from month to month.

### 4. Delay Analysis by Product
This section shows the average delay in days and the on-time rate for each product. It shows whether certain goods consistently arrive late, which helps identify where delivery planning needs attention.

## KPI Report

| KPI | Value | What it means |
|---|---|---|
| Total shipments | 50 | Export shipments analysed, January to June 2026 |
| On-time rate | 48% | Share of shipments that arrived within 2 days of plan |
| Missed shipments | 26 | Shipments that arrived more than 2 days late |
| Average delay | 2.78 days | Average days between planned and actual delivery |
| Total invoiced | 714,000 USD | Total value billed to customers before payments |
| Total received | 617,600 USD | Amount collected from customers so far |
| Balance outstanding | 96,400 USD | Amount still owed by customers |
| Success rate by month (lowest) | 30% in March | The weakest month for on-time delivery |
| Largest unpaid product | Pharma | The product with the highest balance still owed |

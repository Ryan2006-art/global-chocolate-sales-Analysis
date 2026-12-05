## Global Chocolate Sales Analysis & Interactive Dashboard

# Project Overview

An end-to-end exploratory data analysis and business intelligence project evaluating 1,800 global sales transactions (₹750.18M in total revenue across 669,020 boxes shipped).
The goal of this project was to audit raw sales data, uncover product and regional profitability drivers, build an offline interactive dashboard, and define Power BI DAX measures for executive reporting.

# Tools & Technologies Used

• Python (pandas, openpyxl, plotly, matplotlib, reportlab): Data validation, cleaning, aggregation, interactive HTML dashboard generation, and automated PDF reporting.
• Excel: Multi-tab structured workbook (Raw_Data, Cleaned_Data, Summary_KPIs, Analysis_Tables, Cleaning_Log) with conditional formatting.
• Power BI (DAX): Custom measures for dynamic filtering (Total Revenue and Revenue per Box).

# Key Findings

1. The Volume vs. Revenue Trap: 85% Dark Bars (51,482 boxes) and 50% Dark Bites (50,201 boxes) accounted for 15.2% of total shipping volume, yet ranked 19th and 15th in total revenue due to heavy discounting (₹590.40 and ₹642.15 per box).
2. Market Scale vs. Efficiency: India led overall revenue at ₹132.24M (117,408 boxes), while the UK achieved the highest revenue efficiency per box at ₹1,135.50.
3. Top Sales Performance: Dinanath Simhambhatla led the 25-person sales team at ₹37.03M, outperforming 3rd place by ₹1.07M.
4. Data Completeness Validation: August 2023 was the peak month (₹103.92M), while April was the lowest full month (₹81.58M). September was flagged as partial (containing only September 1 data).

# Strategic Recommendations

• Pricing & Discount Optimization: Test narrower discount tiers on high-volume products (85% Dark Bars and 50% Dark Bites) to improve margin per box.
• Product Mix Expansion: Pilot the UK's higher-margin product assortment across key Indian accounts to lift per-box revenue.
• Targeted Sales Coaching: Pair top performers with bottom-tier reps to replicate cross-selling strategies.

## Repository Contents

• analysis.py — Complete Python script for data cleaning, KPI validation, chart generation, and automated Excel/PDF export.
• chocolate_sales_dashboard.html — Standalone, interactive browser dashboard with filters for Month, Country, Salesperson, Product, and Category.
• chocolate_sales_cleaned.xlsx — Audited and formatted Excel workbook.
• chocolate_sales_report.pdf — Executive summary report with charts and technical appendix.


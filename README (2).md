# Part 1: Business Data Cleaning, Validation & Excel Reporting

## Problem Summary
This project focuses on cleaning, validating, and reporting retail order data exported from multiple internal systems. The raw dataset contains inconsistent text formatting, mixed date formats, duplicates, missing values, invalid discounts, and sales/profit mismatches.

The objective is to create a clean, analysis-ready dataset and business reports using Excel.

---

## Dataset Description
- File: `raw_orders.xlsx`
- Total Records: 932
- Sheets:
  - `raw_orders`
  - `business_rules`

Main columns:
`order_id, order_date, ship_date, customer_id, customer_name, segment, region, state, city, category, sub_category, product_name, ship_mode, quantity, unit_price, discount, sales, cost, profit, payment_status, order_status`

---

## Tools Used
- Microsoft Excel
- Pivot Tables
- Excel Formulas
- TRIM
- SUBSTITUTE
- IF
- IFERROR
- YEAR
- MONTH
- Conditional Formatting

---

## Cleaning Steps Performed
1. Preserved raw dataset without modification.
2. Standardized text fields using TRIM and proper casing.
3. Removed extra spaces and unwanted characters.
4. Standardized order and ship date formats.
5. Identified invalid dates and shipping inconsistencies.
6. Created `shipping_delay_days`.
7. Identified exact duplicates.
8. Flagged duplicate order IDs with conflicting data.
9. Filled missing region and ship mode with `Unknown`.
10. Standardized discount values.
11. Added calculated columns for sales, profit and profit margin.
12. Created data quality flags.

---

## Business Rules Applied
- Missing region → Filled as `Unknown`
- Missing ship mode → Filled as `Unknown`
- Missing discount → Replaced with `0` only if other sales fields are valid
- Negative discount → Flagged invalid
- Discount above allowed range → Flagged invalid
- Ship date before order date → Flagged invalid
- Cancelled orders excluded from completed sales summary
- Failed payments excluded from completed sales summary
- Refunded orders summarized separately

---

## Data Quality Issues Found
- Missing values in region and ship mode
- Mixed date formats
- Invalid date values
- Duplicate rows
- Duplicate order IDs
- Invalid discounts
- Sales and profit calculation mismatches
- Order status inconsistencies

---

## Pivot Reports Created
1. Sales and Profit by Region
2. Sales and Profit by Category and Sub-category
3. Order Count by Ship Mode
4. Profit Margin by Customer Segment
5. Refunded / Cancelled / Failed Orders by Region
6. Monthly Sales Trend

---

## Key Business Insights
- Office Supplies and Furniture contribute major revenue.
- Some regions have higher profit margins despite lower sales.
- Cancelled and refunded orders impact overall profitability.
- Standard Class and Second Class shipping dominate order volume.
- Data quality issues can significantly affect business reporting.

---

## Assumptions and Limitations
- Discount values above business threshold are treated as invalid.
- Missing values are filled only where business rules allow.
- Conflicting duplicate records are flagged instead of removed.
- Validation rules are limited to the provided dataset.

---

## Screenshots Included
- raw_data_preview.png
- cleaned_data_preview.png
- pivot_summary_1.png
- pivot_summary_2.png

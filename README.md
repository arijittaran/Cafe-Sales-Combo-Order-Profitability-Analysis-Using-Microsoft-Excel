# Café Sales & Combo Order Profitability Analysis Using Microsoft Excel

## Project Overview

This project focuses on analysing café and canteen sales data using Microsoft Excel to understand sales performance, revenue contribution, product profitability and customer purchasing patterns.

The analysis was performed using data from three branches:

- Head Office Café
- Plant 1 Canteen
- Plant 2 Canteen

The primary objective was to analyse business performance, identify popular product categories, evaluate gross profit margins and understand whether combo orders generate higher revenue and profit compared to single-item orders.

The project also includes an interactive Excel dashboard to present key business metrics and support data-driven decision-making.

## Business Objectives

The main objectives of this project were:

- Analyse total revenue across different branches.
- Identify the highest revenue-generating product categories.
- Understand sales trends across different months and shifts.
- Compare combo orders with single-item orders.
- Evaluate average revenue, cost and gross profit for combo and single orders.
- Analyse inventory levels and product wastage.
- Understand customer feedback and satisfaction.
- Build an Excel dashboard to present important business KPIs.

## Dataset Overview

The workbook contains multiple interconnected datasets:

| Dataset | Description |
|---|---|
| Orders | Order ID, order date, branch, customer type, payment type, shift and discounts |
| OrderLines | Product-level sales, quantity, price, cost and revenue |
| Menu | Product SKU, item name, category, supplier, unit cost and selling price |
| Staff | Employee information, role, branch and hourly rate |
| Inventory | Available stock, reorder points and restocking information |
| Suppliers | Supplier details, supplier ID and location |
| WasteLog | Product wastage, quantity, reasons and associated costs |
| Feedback | Customer ratings, branch information and comments |

The Orders dataset contains 360 orders, while the OrderLines dataset contains 924 product-level transaction records.

## Tools and Excel Functions Used

**Microsoft Excel**

The project involved the following Excel features and functions:

- Pivot Tables
- Pivot Charts
- Excel Tables
- Interactive Dashboard
- Slicers and filtering
- Conditional Formatting

**Excel Formulas**

- XLOOKUP
- VLOOKUP
- INDEX and MATCH
- SUMIFS
- COUNTIFS
- IF and nested IF
- AND
- GETPIVOTDATA
- AVERAGEIFS
- IFERROR

## Project Workflow

### 1. Data Understanding

- Examined the structure of different datasets.
- Identified primary keys such as OrderID, SKU and StaffID.
- Understood relationships between orders, products, inventory and suppliers.
- Reviewed the different business metrics available for analysis.

### 2. Data Integration and Lookup Functions

Used lookup functions to connect information across different datasets.

Examples:

- Used XLOOKUP to retrieve product prices and costs using SKU.
- Used VLOOKUP with MATCH to retrieve product information dynamically.
- Connected order information with branch and transaction details.
- Retrieved product costs to calculate gross profit and food costs.

### 3. Revenue and Sales Analysis

Used Pivot Tables and SUMIFS to analyse:

- Total revenue by branch.
- Revenue contribution by product category.
- Monthly revenue performance.
- Sales performance across different shifts.
- Top revenue-generating products.

### 4. Combo Order Analysis

One of the major objectives was to compare combo orders against single-item orders.

A combo order was identified when an order contained both a Hot Meal and a Beverage.

Created a classification using COUNTIFS and IF functions:

- Combo: Orders containing both a Hot Meal and a Beverage.
- Single: Orders that did not meet the combo criteria.

Analysed the following metrics:

- Number of combo orders.
- Percentage of combo orders.
- Average combo ticket size.
- Average gross profit.
- Average cost.
- Gross margin comparison.

### 5. Inventory and Wastage Analysis

Used inventory and wastage information to understand operational performance.

Analysed:

- Current stock availability.
- Product reorder points.
- Restocking information.
- Wastage quantities.
- Reasons for wastage, including spoilage, damage and expiry.
- Financial cost associated with wasted products.

### 6. Customer Feedback Analysis

Examined customer feedback data to understand customer satisfaction across branches.

Used daily summary calculations to track:

- Average customer feedback rating.
- Daily revenue.
- Daily wastage cost.

### 7. Dashboard Development

Created an Excel dashboard titled **Combo Order Analysis Dashboard**.

The dashboard includes:

- Total number of combo orders.
- Percentage of combo orders.
- Average combo ticket size.
- Average combo gross profit.
- Comparison between combo and single-item orders.
- Average revenue, cost and profit comparison.
- Gross margin comparison.

Also created a combo pricing calculator to estimate net selling price, food cost, gross profit and gross margin for selected menu combinations.

## Key Business Findings

The following findings were obtained from the analysis:

| Business Metric | Result |
|---|---:|
| Total Revenue | ₹1,32,647.63 |
| Total Orders | 360 |
| Combo Orders | 86 |
| Combo Order Share | 23.89% |
| Single Order Share | 76.11% |
| Average Combo Order Value | ₹544.19 |
| Average Single Order Value | ₹313.31 |
| Average Combo Gross Profit | ₹278.80 |
| Average Single Gross Profit | ₹158.84 |
| Overall Gross Margin | 50.89% |

### Important Insights

**1. Combo Orders Generate Higher Average Revenue**

Average revenue per combo order was ₹544.19 compared to ₹313.31 for single orders.

**2. Combo Orders Generate Higher Average Gross Profit**

Average gross profit per combo order was ₹278.80, compared to ₹158.84 for single orders.

**3. Hot Meals Are the Largest Revenue Contributor**

Hot Meals generated approximately 59.66% of total revenue, making them the largest contributing product category.

**4. Branch-Level Performance**

Plant 2 Canteen generated the highest revenue among the three branches, with approximately ₹50,416.

**5. Overall Business Profitability**

The overall gross margin was approximately 50.89%.

## Business Recommendations

Based on the analysis:

- Promote suitable meal and beverage combinations to increase average order value.
- Monitor product-level profitability before introducing discounts.
- Focus on high-performing product categories.
- Monitor inventory reorder points to reduce stock shortages.
- Track wastage costs to identify opportunities for operational improvement.
- Use customer feedback to improve menu offerings and service quality.

## Conclusion

This project demonstrates how Microsoft Excel can be used to transform raw business data into meaningful business insights.

By integrating multiple datasets, applying advanced Excel formulas, creating Pivot Tables and developing an interactive dashboard, the project provides a structured approach to sales analysis, profitability measurement and operational performance monitoring.

The analysis also highlights the importance of combo orders in increasing average transaction value and gross profit.

---

**Project Category:** Business Analytics | Sales Analytics | Profitability Analysis

**Tool:** Microsoft Excel

**Key Skills:** Data Analysis, Pivot Tables, Advanced Excel Formulas, Data Integration, KPI Reporting and Dashboard Development

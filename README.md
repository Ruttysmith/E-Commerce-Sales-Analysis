# E-Commerce Sales Analysis | Excel Dashboard

\<p align="center">   \<img src="[https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white](https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge\&logo=microsoft-excel\&logoColor=white)"/>   \<img src="[https://img.shields.io/badge/Data%20Analytics-0078D4?style=for-the-badge](https://img.shields.io/badge/Data%20Analytics-0078D4?style=for-the-badge)"/>   \<img src="[https://img.shields.io/badge/PivotTables-4472C4?style=for-the-badge](https://img.shields.io/badge/PivotTables-4472C4?style=for-the-badge)"/>   \<img src="[https://img.shields.io/badge/Excel%20Formulas-217346?style=for-the-badge](https://img.shields.io/badge/Excel%20Formulas-217346?style=for-the-badge)"/>   \<img src="[https://img.shields.io/badge/Interactive%20Dashboard-6A5ACD?style=for-the-badge](https://img.shields.io/badge/Interactive%20Dashboard-6A5ACD?style=for-the-badge)"/> \</p>

**An end-to-end E-Commerce Sales Analysis project using Microsoft Excel to evaluate sales performance, profitability, customer purchasing behaviour, product performance, and regional sales distribution.**

---

## Project Overview

This project explores an e-commerce retail dataset containing 9,994 transaction records across different product categories, customers, geographical locations, shipping methods, and order dates.

The objective was to transform transactional data into meaningful business insights using Microsoft Excel.

Through Excel formulas, PivotTables, PivotCharts, calculated fields, and interactive slicers, I developed a dashboard that enables stakeholders to monitor business performance and identify opportunities to improve profitability and sales growth.

## Dashboard Preview

The dashboard brings the different analytical components together into one interactive reporting interface.

![E-commerce sales Dashboard](Images/e-commerce-dashboard)

*Dashboard features: Executive KPIs, year-over-year growth, product analysis, state-level sales map, category sales share, top customers, category profit, top sub-categories, and monthly sales and profit trends.*

---

### Key Performance Indicators

| KPI                   |        Result |
| --------------------- | ------------: |
| Total Sales           | $2,297,200.86 |
| Total Profit          |   $286,397.02 |
| Total Quantity Sold   |        37,873 |
| Transaction Records   |         9,994 |
| Unique Order IDs      |         5,009 |
| Overall Profit Margin |        12.47% |

**Dataset coverage:** 2011–2014
**Geographical coverage:** United States

---

## Business Problem

The business needed a clearer understanding of its sales performance and profitability across products, customers, regions, and time periods.

Although transaction records were available, the business needed answers to questions such as:

- Which product categories generate the highest revenue?
- Which categories contribute the most to overall profit?
- Are increasing sales translating into higher profitability?
- Which customers contribute the most to revenue?
- Which geographical locations generate the highest sales?
- Which products and sub-categories perform best?
- How does business performance change from year to year?
- Which shipping methods and regions influence sales performance?

The project addresses these questions by organizing the transaction data into an interactive Excel reporting dashboard.

---

## Key Business Questions

1. What is the overall sales and profit performance of the business?
2. How has sales revenue changed year over year?
3. How has profitability changed compared with revenue growth?
4. Which product category contributes the highest percentage of sales?
5. Which product category generates the highest profit?
6. Which five sub-categories generate the highest sales?
7. Which customers contribute the most to total revenue?
8. Which states generate the highest sales?
9. What are the monthly sales and profit trends?
10. Which products have the highest sales quantities?
11. How does profit margin change over time?
12. How can regional and shipping performance be explored interactively?

---

## Tools and Technologies

| Tool            | Application                                   |
| --------------- | --------------------------------------------- |
| Microsoft Excel | Data analysis and dashboard development       |
| Excel Formulas  | Year extraction and calculated fields         |
| Excel Tables    | Structured transaction data                   |
| PivotTables     | Data aggregation and business analysis        |
| PivotCharts     | Visual representation of analytical results   |
| Slicers         | Interactive filtering by Region and Ship Mode |
| Excel Dashboard | KPI monitoring and business reporting         |
| Map Chart       | Geographical sales analysis                   |
| Combo Chart     | Monthly sales and profit comparison           |

### Technical Skills Demonstrated

- Data organization and preparation
- Excel formula application
- PivotTable creation and configuration
- Calculated fields
- Year-over-year performance analysis
- Customer and product segmentation
- Geographical analysis
- KPI development
- Interactive dashboard design
- Business insight generation
- Data storytelling

---

## Data Cleaning and Preparation

The dataset was organized into a structured Excel table named `Table_1` to support analysis and PivotTable reporting.

The preparation and analysis workflow involved:

**1. Data inspection**

- Examined the transaction dataset and its column structure.
- Identified the different data fields, including order information, customer details, product categories, shipping information, sales, quantity, discounts, and profit.
- Reviewed the date and numerical fields for analytical suitability.

**2. Structured data organization**

- Organized the transaction records into an Excel Table.
- Used the structured dataset as the source for PivotTable analysis.

**3. Date preparation**

A Year field was included to support yearly performance comparisons.

The workbook contains the following Excel formula in the Year column:

```excel
=YEAR([1]Data!$D2)
```

This formula extracts the year from the Order Date field.

Note: The current formula references an external workbook named Data. For a self-contained workbook, the equivalent structured-reference formula is:

```excel
=YEAR([@[Order Date]])
```

**4. Profit Margin calculation**

A calculated field was included in the PivotTable source:

```excel
=Profit/Sales
```

This calculates the profit margin for each transaction.

The overall profit margin is approximately 12.47%.

**5. Data-quality observations**

During workbook inspection, two anomalies were identified:

- Row ID 5 contains an invalid Order Date value instead of a valid date.
- Row ID 9 contains an invalid Ship Mode entry (`i`).

These records should be corrected or investigated before using the workbook for production reporting.

**6. PivotTable preparation**

Created analytical summaries to aggregate the transaction records by:

- Year
- Month
- Product Category
- Sub-Category
- Customer
- State
- Product
- Sales
- Profit
- Quantity
- Profit Margin

---

## Excel Formulas and Calculations

The following are the formulas and calculations evidenced in the workbook.

### 1. Extract Year

```excel
=YEAR([1]Data!$D2)
```

Purpose: Extracts the year from the Order Date field.

### 2. Profit Margin

```excel
=Profit/Sales
```

Purpose: Calculates profitability relative to sales revenue. This is a calculated PivotTable field, not a DAX measure.

### 3. Sales Aggregation

```excel
=SUM(Sales)
```

Purpose: Aggregates sales revenue across the selected reporting dimensions.

### 4. Profit Aggregation

```excel
=SUM(Profit)
```

Purpose: Calculates total profit.

### 5. Quantity Aggregation

```excel
=SUM(Quantity)
```

Purpose: Calculates total units sold.

### 6. Transaction Record Count

```excel
=COUNT(Order Date)
```

Purpose: Counts transaction records with an Order Date.

### 7. Year-over-Year Growth

The year-over-year calculations use the following mathematical approach:

```excel
=(Current Year Value/Previous Year Value)-1
```

For example, Sales Growth:

```excel
=(2014 Sales/2013 Sales)-1
```

Profit Growth:

```excel
=(2014 Profit/2013 Profit)-1
```

Quantity Growth:

```excel
=(2014 Quantity/2013 Quantity)-1
```

These calculations are reflected in the workbook's YOY GROWTH PivotTable summary.

**Important:** The workbook contains the resulting year-over-year values in its PivotTable summary. The formulas above describe the calculation logic, rather than claiming that separate worksheet formulas were used for every KPI.

---

## Data Analysis and Dashboard Development

The analysis was organized into several business reporting areas.

### 1. Executive KPI Analysis

Developed KPI cards to monitor:

- Sales
- Profit
- Quantity
- Transaction Count
- Profit Margin

Each KPI includes a year-over-year performance indicator and a small trend line.

### 2. Product Performance Analysis

Analyzed product quantities to identify the most frequently purchased products.

Developed a Top 5 Sub-Category analysis based on sales revenue.

### 3. Geographical Sales Analysis

Used a geographical map to visualize sales distribution across US states.

This provides a geographical perspective on revenue concentration and market performance.

### 4. Category Analysis

Compared sales contributions across:

- Furniture
- Office Supplies
- Technology

Also analyzed the profit contribution of each category to identify differences between revenue generation and profitability.

### 5. Customer Analysis

Identified the five highest-revenue customers to understand customer contribution to business sales.

### 6. Monthly Sales and Profit Analysis

Used a combination chart to compare monthly sales and profit performance.

This helps identify high-performing months and changes in business performance throughout the year.

### 7. Interactive Dashboard Filtering

Implemented slicers for:

- Ship Mode
- Region

These allow users to explore performance across different shipping methods and geographical regions.

---

## Key Findings and Business Insights

The following findings are based on the workbook's PivotTable results and underlying transaction data.

### 1. Sales Growth Does Not Automatically Translate into Equal Profit Growth

Between 2013 and 2014:

| Metric              | Year-over-Year Growth |
| ------------------- | --------------------: |
| Sales               |               +20.62% |
| Profit              |               +14.41% |
| Quantity            |               +27.45% |
| Transaction Records |               +28.64% |
| Profit Margin       |                -5.15% |

**Business insight:**

Sales and quantity increased considerably, but profit grew at a slower rate. The decline in profit margin suggests that the business should investigate its pricing, discounting, and product cost structure.

### 2. Technology Leads in Sales and Profit Contribution

Category sales contribution:

| Category        | Sales Share |
| --------------- | ----------: |
| Technology      |      36.40% |
| Furniture       |      32.30% |
| Office Supplies |      31.30% |

Technology generated approximately $145,454.95 in profit, making it the highest-profit category.

Office Supplies generated approximately $122,490.80, while Furniture generated only $18,451.27.

**Business insight:**

Furniture contributes a substantial proportion of revenue but generates considerably less profit than the other categories.

Its profitability deserves further investigation.

### 3. Furniture Has a Significant Profitability Challenge

Calculated category-level profit margins:

| Category        | Approx. Profit Margin |
| --------------- | --------------------: |
| Technology      |                17.40% |
| Office Supplies |                17.04% |
| Furniture       |                 2.49% |

**Business insight:**

Furniture has a considerably lower profit margin despite contributing 32.30% of total sales.

Management should investigate discount levels, product costs, and pricing decisions within this category.

### 4. Sales Are Concentrated in Certain Geographical Markets

Top-performing states by sales:

| State        |       Sales |
| ------------ | ----------: |
| California   | $457,687.63 |
| New York     | $310,876.27 |
| Texas        | $170,188.05 |
| Washington   | $138,641.27 |
| Pennsylvania | $116,511.91 |

California and New York together account for approximately 33.46% of total sales.

**Business insight:**

These markets represent significant revenue contributors. The business should maintain customer relationships in these locations while investigating opportunities to expand in lower-performing markets.

### 5. A Small Group of Customers Contributes Significant Revenue

Top five customers:

| Customer      |      Sales |
| ------------- | ---------: |
| Sean Miller   | $25,043.05 |
| Tamara Chand  | $19,052.22 |
| Raymond Buch  | $15,117.34 |
| Tom Ashbrook  | $14,595.62 |
| Adrian Barton | $14,473.57 |

**Business insight:**

Understanding the purchasing patterns of high-value customers can help the business develop retention strategies and improve customer lifetime value.

### 6. Phones and Chairs Lead Sub-Category Sales

Top five sub-categories:

| Sub-Category |       Sales |
| ------------ | ----------: |
| Phones       | $330,007.05 |
| Chairs       | $328,449.10 |
| Storage      | $223,843.61 |
| Tables       | $206,965.53 |
| Binders      | $203,412.73 |

**Business insight:**

Phones and Chairs are major revenue contributors. However, high sales revenue should not automatically be interpreted as high profitability. Their margins should also be monitored.

### 7. November and December Are Strong Sales Months

The monthly sales analysis identifies:

- November: approximately $349,120.07
- December: approximately $332,177.16
- September: approximately $309,770.10

**Business insight:**

The business should investigate seasonal purchasing patterns and consider inventory and promotional planning ahead of these high-sales periods.

---

## Business Recommendations

Based on the findings, I recommend the following actions:

**1. Review Furniture Pricing and Discount Policies**

Furniture contributes significant sales but has a relatively low profit margin. Review pricing structures, discount levels, and product costs to identify opportunities to improve profitability.

**2. Prioritize Profitable Product Categories**

Technology and Office Supplies demonstrate stronger profitability. Management should investigate opportunities to grow these categories while maintaining healthy margins.

**3. Improve Sales-to-Profit Conversion**

Sales growth should be evaluated alongside profit growth and profit margin. Increasing revenue without protecting margins can weaken overall financial performance.

**4. Strengthen Customer Retention**

Develop loyalty initiatives and targeted offers for high-value customers to encourage repeat purchases and long-term relationships.

**5. Optimize Geographical Sales Strategies**

Maintain strong performance in California and New York while identifying opportunities in states with lower sales contributions.

**6. Improve Seasonal Planning**

Use the monthly sales trends to support inventory planning, marketing campaigns, and promotional activities ahead of high-demand periods.

**7. Monitor Product-Level Profitability**

Evaluate products using both sales and profit metrics rather than relying solely on sales volume or revenue.

---

## Business Value of the Project

This project demonstrates how Microsoft Excel can be used to transform raw transactional data into structured business reporting.

It provides management with a clearer view of:

- Overall business performance.
- Revenue and profitability trends.
- Product and category performance.
- Customer revenue contribution.
- Geographical sales distribution.
- Monthly sales patterns.
- Potential profitability risks.

The dashboard supports more informed decisions around pricing, product strategy, customer retention, and geographical expansion.

---

## Data and Analytical Limitations

- The dataset covers historical transactions from 2011 to 2014 and should not be interpreted as current business performance.
- The 9,994 transaction records represent line-level records, not 9,994 distinct orders.
- The dataset does not establish product-level operating costs beyond the recorded profit values.
- The two identified data-quality anomalies should be resolved before production reporting.
- The analysis identifies relationships and performance patterns; it does not establish the causes of changes in profitability.

---

## Project Author

**Ruth Yakubu | Data Analyst & Educator**

I enjoy transforming raw data into meaningful insights that support business decisions.

This project demonstrates my practical application of Microsoft Excel for data analysis, business reporting, KPI development, and interactive dashboard design.

**Let's connect and explore opportunities to turn data into business value.**

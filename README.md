
# Retail Sales, Product Performance & Period Comparison Analysis

### Dashboard Link: https://app.powerbi.com/view?r=eyJrIjoiZjc0YjE5YWItN2I1Ny00MWM2LTg5YTMtY2M4YjcyODM1MzViIiwidCI6IjBmNjEyZWJkLTJhZWItNGI1MS1iMmU2LThiMzUxODQyZjI0MiJ9

## Problem Statement

This project focuses on analyzing retail sales, product performance, promotional discounts, estimated profits and geographical sales distribution using Microsoft Power BI.

The dashboard helps businesses identify high-performing and low-performing products, understand sales trends, evaluate promotional strategies and compare performance across different periods.

The project also demonstrates advanced Power BI concepts such as dimensional modeling, date hierarchies, DAX measures, visual interactions and measure-based visual filtering.

## Tools & Technologies Used

- Microsoft Excel
- Microsoft Power BI Desktop
- Power Query Editor
- DAX (Data Analysis Expressions)
- ArcGIS Maps for Power BI

## Dataset Description

The source workbook, `Store+Data.xlsx`, consists of four worksheets.

| Table | Records | Columns |
|---|---:|---:|
| Dim Customers | 50 | 7 |
| Dim Product | 30 | 4 |
| Dim Promotion | 5 | 5 |
| Transaction Data | 3,510 | 10 |

The dataset covers transactions from January 2020 to January 2024.

## Data Modeling

The Power BI model contains the following tables:

- Fact Table
- Dim Customers
- Dim Product
- Dim Promotion
- Date Table 1
- Date Table 2

The report also references a measure container named Measure Tables.

### Fact Table

The fact table contains sales transaction information, including:

- Order ID
- Customer ID
- Product ID
- Promotion ID
- Transaction Date
- Units Sold
- Price Per Unit
- Total Sales
- Discount Percentage
- Discount Amount
- Net Sales
- Estimated Profit

### Dimension Tables

**Dim Customers**

Contains customer identifiers, city, state and other customer attributes.

**Dim Product**

Contains product IDs, product names, product categories and product prices.

**Dim Promotion**

Contains promotional IDs, promotion names, advertising types and discount terms.

**Date Tables**

Support date-based analysis, date hierarchies and period comparisons.

## Steps Followed

### Step 1: Data Import

The four worksheets were used as the source data for Power BI.

### Step 2: Data Quality Assessment

The following observations were identified in the source workbook:

- 3,510 transaction records.
- Two exact repeated rows.
- 50 customers.
- 30 products.
- Five promotional campaigns.
- 2,790 records with the no-promotion code.
- 720 records with matching promotional codes.
- Empty calculated sales and discount columns.

Repeated transactions should be reviewed before removal because they may represent separate sales events.

### Step 3: Data Preparation

The following transformations can be used to reproduce the model:

- Standardize column names and data types.
- Validate product, customer and promotion identifiers.
- Convert transaction dates into Date data types.
- Retrieve product prices from the product dimension.
- Calculate gross sales, discount amounts and net sales.
- Calculate estimated profit.
- Create date tables for time-based analysis.

The original Power Query transformation sequence could not be independently verified.

## DAX Measures & Calculated Columns

The following formulas include equivalent aggregations and illustrative reconstructions of the calculations identified in the report.

They are not claimed to be the exact original saved DAX expressions.

### 1. Price Per Unit

```dax
Price Per Unit (INR) =
LOOKUPVALUE(
    'Dim Product'[Price (INR)],
    'Dim Product'[ProductID],
    'Fact Table'[Product ID]
)
```

**Purpose:** Retrieves the price of each product from the product dimension using Product ID.

**DAX Function:** LOOKUPVALUE()

### 2. Total Sales

```dax
Total Sales =
'Fact Table'[Units Sold] *
'Fact Table'[Price Per Unit (INR)]
```

**Purpose:** Calculates gross transaction value before discounts.

### 3. Discount Percentage

The promotion dataset contains the following discount categories:

| Promotion | Discount |
|---|---|
| Summer Sale | 20% |
| Festive Diwali | 10% |
| New Year Special | Buy 1 Get 1 Free |
| Weekend Flash Sale | 50% |
| Clearance Sale | 70% |

An illustrative calculation is:

```dax
Discount Percentage =
VAR Promo = 'Fact Table'[PromotionID] & ""
VAR Units = 'Fact Table'[Units Sold]

RETURN
    SWITCH(
        Promo,
        "0", 0,
        "PR001", 0.20,
        "PR002", 0.10,
        "PR003", DIVIDE(INT(Units / 2), Units, 0),
        "PR004", 0.50,
        "PR005", 0.70,
        BLANK()
    )
```

**DAX Functions Used:**

- VAR
- SWITCH()
- DIVIDE()
- INT()
- BLANK()

The Buy 1 Get 1 Free calculation assumes one free unit for every pair of units within a transaction.

### 4. Discount Amount

```dax
Discount Amount =
'Fact Table'[Total Sales] *
'Fact Table'[Discount Percentage]
```

**Purpose:** Calculates the monetary discount applied to each transaction.

### 5. Net Sales

```dax
Net Sales =
'Fact Table'[Total Sales] -
'Fact Table'[Discount Amount]
```

**Purpose:** Calculates transaction sales after discounts.

### 6. Estimated Profit

```dax
Profit (10% of Net Sales) =
'Fact Table'[Net Sales] * 0.10
```

**Purpose:** Calculates estimated profit based on the assumed 10% margin stated in the report.

The dataset does not contain actual product costs or operating expenses. Therefore, the profit values are modeled estimates rather than actual financial profits.

### 7. Total Net Sales

```dax
Total Net Sales =
SUM('Fact Table'[Net Sales ])
```

**Visuals Used:**

- Top 5 Products by Sales
- Bottom 5 Products by Sales
- Net Sales Analysis Over the Period
- Net Sales by City
- Period Comparison

### 8. Total Units Sold

```dax
Total Units Sold =
SUM('Fact Table'[Units Sold])
```

**Purpose:** Calculates total product units sold.

### 9. Total Estimated Profit

```dax
Total Estimated Profit =
SUM('Fact Table'[Profit (10% of Net Sales)])
```

**Purpose:** Calculates total estimated profit.

### 10. Total Gross Sales

```dax
Total Gross Sales =
SUM('Fact Table'[Total Sales  ])
```

**Purpose:** Calculates sales before promotional discounts.

### 11. Average Discount Offered

```dax
Average Discount Offered =
AVERAGE('Fact Table'[Discount Amount])
```

**Purpose:** Calculates the average monetary discount offered across different promotional categories.

### 12. Date Table

An illustrative date table can be created using:

```dax
Date Table 1 =
CALENDAR(
    MIN('Fact Table'[Date (dd/mm/yyyy)]),
    MAX('Fact Table'[Date (dd/mm/yyyy)])
)
```

A second date table can be created for independent period selections:

```dax
Date Table 2 =
SELECTCOLUMNS(
    'Date Table 1',
    "Date", 'Date Table 1'[Date]
)
```

### 13. Period Comparison Measures

The original report references the following custom measures:

- Sum of Net Sales
- Sum of Profits
- Sum of Units Sold

A possible implementation uses a disconnected second date table.

```dax
Sum of Net Sales =
CALCULATE(
    [Total Net Sales],
    REMOVEFILTERS('Date Table 1'),
    REMOVEFILTERS('Fact Table'[Date (dd/mm/yyyy)]),
    TREATAS(
        VALUES('Date Table 2'[Date]),
        'Fact Table'[Date (dd/mm/yyyy)]
    )
)
```

```dax
Sum of Profits =
CALCULATE(
    [Total Estimated Profit],
    REMOVEFILTERS('Date Table 1'),
    REMOVEFILTERS('Fact Table'[Date (dd/mm/yyyy)]),
    TREATAS(
        VALUES('Date Table 2'[Date]),
        'Fact Table'[Date (dd/mm/yyyy)]
    )
)
```

```dax
Sum of Units Sold =
CALCULATE(
    [Total Units Sold],
    REMOVEFILTERS('Date Table 1'),
    REMOVEFILTERS('Fact Table'[Date (dd/mm/yyyy)]),
    TREATAS(
        VALUES('Date Table 2'[Date]),
        'Fact Table'[Date (dd/mm/yyyy)]
    )
)
```

**DAX Functions Used:**

- CALCULATE()
- REMOVEFILTERS()
- TREATAS()
- VALUES()

These examples require the second date slicer to reference the disconnected Date Table 2. The original report references fact-date fields in both saved slicers, so the original measure logic should be verified.

### 14. Dynamic Visual Filtering

The report uses a measure named `Sum Dim` to filter blank measure results from slicers.

An illustrative implementation is:

```dax
Sum Dim =
IF(
    COUNTROWS('Fact Table') > 0,
    1,
    BLANK()
)
```

The measure can be added to the visual-level filters of each slicer with the condition "is not blank".

With suitable model relationships, this helps display dimension values associated with relevant transaction records.

# Dashboard Visualization & Analysis

The Power BI report consists of eight pages.

## Page 1: Top/Bottom 5 Products by Sales, Units & Profits

Six horizontal bar charts were created.

| Chart | Category | Value | Filter |
|---|---|---|---|
| Top 5 Products by Sales | Product Name | Net Sales | Top 5 |
| Bottom 5 Products by Sales | Product Name | Net Sales | Bottom 5 |
| Top 5 Products by Units Sold | Product Name | Units Sold | Top 5 |
| Bottom 5 Products by Units Sold | Product Name | Units Sold | Bottom 5 |
| Top 5 Products by Profits | Product Name | Estimated Profit | Top 5 |
| Bottom 5 Products by Profits | Product Name | Estimated Profit | Bottom 5 |

### Purpose

These charts identify the highest and lowest performing products based on sales value, sales volume and estimated profitability.

The Top N and Bottom N visual-level filters enable ranked comparisons.

### Dashboard Snapshot

<img width="889" height="488" alt="image" src="https://github.com/user-attachments/assets/0fc840cd-b677-4c7e-a210-38e8e35403f9" />

## Page 2: Net Sales Analysis Over the Period

**Visual Type:** Line Chart

**X-Axis:**

- Year
- Quarter
- Month
- Day

**Y-Axis:**

- Sum of Net Sales

**Purpose:**

- Analyze sales trends over time.
- Identify changes in net sales.
- Enable drill-down and drill-up using date hierarchies.

<img width="858" height="487" alt="image" src="https://github.com/user-attachments/assets/f8e334f7-5ac6-4950-bbdb-e0946f2ec0fc" />

## Page 3: Relationship between Net Sales & Profits

**Visual Type:** Scatter Chart

**X-Axis:**

- Profit (10% of Net Sales)

**Y-Axis:**

- Net Sales

**Purpose:**

Visualizes the relationship between net sales and modeled profit.

Since profit is calculated as a fixed percentage of net sales, this relationship is mathematically determined rather than an independent observation of business profitability.

<img width="853" height="487" alt="image" src="https://github.com/user-attachments/assets/55a0f495-0312-46b1-9ef6-a6667bac03fc" />

## Page 4: Average Discount Offered in Each Discount Category

**Visual Type:** Horizontal Bar Chart

**X-Axis:**

- Average of Discount Amount

**Y-Axis:**

- Promotion Name

**Visual-Level Filter:**

- Excludes blank promotion names.

**Purpose:**

Compares the average monetary discounts offered by different promotional campaigns.

<img width="874" height="486" alt="image" src="https://github.com/user-attachments/assets/0f6d222e-7d6f-43e7-985a-102e00bda355" />

## Page 5: Net Sales by City

**Visual Type:** ArcGIS Map

**Location:**

- City

**Size:**

- Sum of Net Sales

**Tooltips:**

- City
- Net Sales

**Purpose:**

Analyzes geographical sales distribution and identifies cities contributing higher net sales.

<img width="882" height="494" alt="image" src="https://github.com/user-attachments/assets/9383938a-d636-47c1-952c-5758551f6152" />

## Page 6: Comparing Sales, Profit & Units Across Two Periods

Two date-range slicers and three clustered column charts were created.

| Chart | Period 1 | Period 2 |
|---|---|---|
| Total Sales | Net Sales | Sum of Net Sales |
| Total Profit | Estimated Profit | Sum of Profits |
| Total Units Sold | Units Sold | Sum of Units Sold |

**Purpose:**

Compares sales performance, estimated profitability and sales volume across two selected periods.

<img width="867" height="479" alt="image" src="https://github.com/user-attachments/assets/2e5bf22e-7855-4002-b38b-06a7c4930e3b" />

## Page 7: Approach 2

An alternative period-comparison method was developed using visual interactions.

The page contains two date slicers and six bar chart visuals.

| Period 1 | Period 2 |
|---|---|
| Total Gross Sales | Total Gross Sales |
| Total Estimated Profit | Total Estimated Profit |
| Total Units Sold | Total Units Sold |

The saved report contains explicit visual-interaction settings between the slicers and chart groups.

**Purpose:**

Demonstrates an alternative method of comparing two date ranges using separate groups of visuals.

<img width="875" height="494" alt="image" src="https://github.com/user-attachments/assets/223ecc11-468b-4e16-abfc-04ab61b29fdb" />

## Page 8: Applying Different Visual Filters

**Visual Type:** Transaction Details Table

The following fields are displayed:

- Customer ID
- Order ID
- Product ID
- Promotion ID
- Transaction Date
- Discount Amount
- Discount Percentage
- Net Sales
- Price Per Unit
- Estimated Profit
- Total Sales
- Units Sold

### Interactive Slicers

- Date Hierarchy
- Customer Name
- Product Name
- Promotion Name

The `Sum Dim` measure is applied as a visual-level filter to exclude blank measure results from the four slicers.

**Purpose:**

Provides detailed transaction-level exploration through dynamic filtering.

<img width="888" height="494" alt="image" src="https://github.com/user-attachments/assets/0643e57f-3e16-4393-a86b-ff09a7426711" />

# Insights

The following findings were independently calculated from the source workbook.

Financial values are reconstructed using the product dimension prices, promotion terms and stated discount assumptions. They are not verified rendered dashboard outputs.

## 1. Overall Sales Overview

| Metric | Value |
|---|---:|
| Total Transaction Records | 3,510 |
| Total Units Sold | 7,125 |
| Total Customers | 50 |
| Total Products | 30 |
| Reconstructed Gross Sales | ₹129,494,075.00 |
| Modeled Discounts | ₹7,184,013.40 |
| Modeled Net Sales | ₹122,310,061.60 |
| Modeled Profit | ₹12,231,006.16 |

## 2. Top 5 Products by Units Sold

| Product | Units Sold |
|---|---:|
| Apple iPhone 14 | 281 |
| Raymond Suit | 274 |
| Zara Casual Shirt | 269 |
| Fossil Smartwatch | 269 |
| IFB Microwave Oven | 259 |

## 3. Bottom 5 Products by Units Sold

| Product | Units Sold |
|---|---:|
| Borosil Glass Set | 203 |
| FabIndia Kurta | 210 |
| Milton Thermos Flask | 214 |
| Tupperware Lunch Box | 215 |
| Nivea Body Lotion | 219 |

## 4. Top 5 Products by Modeled Net Sales

| Product | Net Sales |
|---|---:|
| Apple iPhone 14 | ₹21,439,732.00 |
| Apple MacBook Air | ₹19,646,787.60 |
| Sony Bravia 55" TV | ₹19,358,784.90 |
| Samsung Galaxy S21 | ₹15,308,781.30 |
| HP Pavilion Laptop | ₹14,351,779.20 |

## 5. Yearly Gross Sales Performance

| Year | Units Sold | Gross Sales |
|---|---:|---:|
| 2020 | 1,777 | ₹33,233,623 |
| 2021 | 1,692 | ₹31,186,608 |
| 2022 | 1,741 | ₹29,711,959 |
| 2023 | 1,913 | ₹35,311,887 |
| 2024 | 2 | ₹49,998 |

2023 recorded the highest gross sales and units sold among the complete calendar years.

The 2024 dataset contains only one day of transactions.

## 6. Promotional Discount Analysis

| Promotion | Modeled Average Discount |
|---|---:|
| Weekend Flash Sale | ₹22,572.81 |
| Clearance Sale | ₹17,727.08 |
| Summer Sale | ₹7,421.04 |
| New Year Special | ₹2,149.00 |
| Festive Diwali | ₹299.80 |

The Weekend Flash Sale has the highest average monetary discount under the modeled calculation.

## 7. Geographical Sales Analysis

| City | Modeled Net Sales |
|---|---:|
| Bhopal | ₹15,404,285.80 |
| Kanpur | ₹14,054,508.50 |
| Indore | ₹13,409,392.60 |
| Lucknow | ₹10,538,589.20 |
| Mumbai | ₹9,989,876.40 |

Bhopal contributes the highest modeled net sales among the cities included in the dataset.

## Skills Demonstrated

- Data Cleaning and Transformation
- Dimensional Modeling
- Fact and Dimension Tables
- DAX Measures
- Calculated Columns
- Date Tables and Date Hierarchies
- Top N and Bottom N Filters
- CALCULATE and Filter Context
- TREATAS and REMOVEFILTERS
- Dynamic Period Comparison
- Visual Interactions
- Measure-based Visual Filtering
- ArcGIS Maps
- Retail Sales Analysis

## Project Structure

```text
Retail-Sales-Analysis/
│
├── README.md
├── Store+Data.xlsx
├── Sales Analysis and Reports.pbix
│
└── Screenshots/
    ├── 01_Product_Rankings.png
    ├── 02_Sales_Trend.png
    ├── 03_Sales_Profit.png
    ├── 04_Discounts.png
    ├── 05_City_Sales.png
    ├── 06_Period_Comparison.png
    ├── 07_Approach_2.png
    └── 08_Visual_Filters.png
```

## Conclusion

This project demonstrates advanced retail sales analytics using Microsoft Power BI and multi-table Excel datasets.

The report combines product performance analysis, sales trends, promotional discount analysis, geographic visualization, dynamic period comparison and interactive transaction filtering.

The project highlights practical expertise in data modeling, DAX calculations, advanced visual filtering and business intelligence dashboard development.

---

**Author:** Preetham Chinthakindi

**Tools Used:** Excel | Power BI | Power Query | DAX | ArcGIS

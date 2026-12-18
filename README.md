# 🛒 Retail & Online Sales Performance Dashboard

An interactive **Power BI** dashboard that analyzes three years of orders (2023–2025) for a retail chain in Egypt selling through physical stores and online. The report compares **2025 with 2024**, shows where the growth came from, and answers four business questions using a **star schema** data model and **DAX** time intelligence.

> **Note:** The company and the data are fictitious (synthetically generated for training), but they are structured like real retail data.

<img width="578" height="325" alt="Screenshot 2026-12-18 03333333333321108" src="https://github.com/user-attachments/assets/3e758702-88d1-4a72-8222-bc0b4a9f00ab" />


---

## 📌 Table of Contents

1. [Business Problem](#-business-problem)
2. [Tools & Skills](#-tools--skills)
3. [Data Modeling (Star Schema)](#-data-modeling-star-schema)
4. [Date Table](#-date-table)
5. [DAX Measures (Source Code)](#-dax-measures-source-code)
6. [Dashboard Build Guide](#-dashboard-build-guide)
7. [Key Insights](#-key-insights)
8. [Repository Structure](#-repository-structure)
9. [About the Author](#-about-the-author)

---

## 🎯 Business Problem

A retail chain sells electronics, home appliances, furniture, fashion and grocery, in stores and online. Management needs one dashboard that compares 2025 with 2024 and explains the growth.

**Questions the dashboard answers**

1. How much did sales and profit grow?
2. Which categories and regions sell the most?
3. Which months are the peak season?
4. Which sales channel is the biggest?

---



## 🧰 Tools & Skills

- **Power BI Desktop**
- **Power Query:** loading, fixing data types, splitting the flat file into tables
- **Data Modeling:** star schema, active and inactive relationships
- **DAX:** base measures, time intelligence, calculated date table
- **Data Visualization:** KPI cards, slicers, bar, line, donut and matrix visuals

---

## ⭐ Data Modeling (Star Schema)

In Power Query the flat file was split into **one fact table** and **four dimension tables**.

<img width="602" height="301" alt="Screenshot 2026-12-18 021406" src="https://github.com/user-attachments/assets/aee5a49d-c0ef-4a86-91ce-917d2b2f3740" />


### Relationships

- Every relationship is **one-to-many (1:\*)** from the dimension to the fact table, with a **single** filter direction.
- `Fact sales[OrderDate]` → `Dim date[Date]` is **active**.
- `Fact sales[ShipDate]` → `Dim date[Date]` is **inactive** (dashed line), and can be activated inside a measure with `USERELATIONSHIP`.

### Fact table column logic

```
SalesAmount = Quantity × UnitPrice × (1 − Discount)
TotalCost   = Quantity × UnitCost
Profit      = SalesAmount − TotalCost
```

---

## 📅 Date Table

Setup steps:

1. Turn off **Auto date/time**: `File › Options › Current File › Data Load`.
2. Create the table with the DAX below (`Modeling › New table`).
3. Mark it: `Table tools › Mark as date table › Date`.
4. Link `OrderDate → Date` (active) and `ShipDate → Date` (inactive).
5. Set **Sort by column** for every name column:

| Column (shown) | Sort by |
|---|---|
| MonthName, MonthNameShort | MonthNumber |
| DayName, DayNameShort | DayOfWeek |
| YearMonthName | YearMonthNumber |
| YearQuarterName | YearQuarterNumber |

```dax
Dim date =
VAR _minYear = YEAR ( MIN ( 'Fact sales'[OrderDate] ) )
VAR _maxYear =
    YEAR (
        MAX ( MAX ( 'Fact sales'[OrderDate] ), MAX ( 'Fact sales'[ShipDate] ) )
    )
RETURN
ADDCOLUMNS (
    CALENDAR ( DATE ( _minYear, 1, 1 ), DATE ( _maxYear, 12, 31 ) ),
    -- Year
    "Year", YEAR ( [Date] ),
    "YearStart", DATE ( YEAR ( [Date] ), 1, 1 ),
    "YearEnd", DATE ( YEAR ( [Date] ), 12, 31 ),
    -- Month
    "MonthNumber", MONTH ( [Date] ),
    "MonthName", FORMAT ( [Date], "MMMM" ),
    "MonthNameShort", FORMAT ( [Date], "MMM" ),
    "MonthStart", DATE ( YEAR ( [Date] ), MONTH ( [Date] ), 1 ),
    "MonthEnd", EOMONTH ( [Date], 0 ),
    "DaysInMonth", DAY ( EOMONTH ( [Date], 0 ) ),
    "YearMonthNumber", INT ( FORMAT ( [Date], "YYYYMM" ) ),
    "YearMonthName", FORMAT ( [Date], "YYYY-MMM" ),
    -- Day and week (week runs Sunday to Saturday)
    "DayNumber", DAY ( [Date] ),
    "DayName", FORMAT ( [Date], "DDDD" ),
    "DayNameShort", FORMAT ( [Date], "DDD" ),
    "DayOfWeek", WEEKDAY ( [Date] ),
    "WeekNumber", WEEKNUM ( [Date] ),
    "WeekStart", [Date] - WEEKDAY ( [Date] ) + 1,
    "WeekEnd", [Date] + 7 - WEEKDAY ( [Date] ),
    -- Quarter
    "Quarter", QUARTER ( [Date] ),
    "QuarterName", "Q" & FORMAT ( [Date], "Q" ),
    "YearQuarterNumber", INT ( FORMAT ( [Date], "YYYYQ" ) ),
    "YearQuarterName", FORMAT ( [Date], "YYYY" ) & " Q" & FORMAT ( [Date], "Q" ),
    "QuarterStart", DATE ( YEAR ( [Date] ), QUARTER ( [Date] ) * 3 - 2, 1 ),
    "QuarterEnd", EOMONTH ( DATE ( YEAR ( [Date] ), QUARTER ( [Date] ) * 3, 1 ), 0 )
)
```

Optional hierarchy: **Year › QuarterName › MonthName › Date**.

---

## 🧮 DAX Measures (Source Code)

All measures are stored in one empty table so they are easy to find (`Home › Enter data`).

### Base measures

```dax
Total Sales = SUM ( 'Fact sales'[SalesAmount] )

Total Profit = SUM ( 'Fact sales'[Profit] )

Profit % = DIVIDE ( [Total Profit], [Total Sales] )

Orders = COUNTROWS ( 'Fact sales' )

Average Order Value = DIVIDE ( [Total Sales], [Orders] )

Customers = DISTINCTCOUNT ( 'Fact sales'[CustomerID] )
```

### Time intelligence

```dax
Sales LY =
CALCULATE ( [Total Sales], SAMEPERIODLASTYEAR ( 'Dim date'[Date] ) )

YoY % =
DIVIDE ( [Total Sales] - [Sales LY], [Sales LY] )
```



**YoY example (2025 vs 2024):** (4,544.5M − 3,918.0M) ÷ 3,918.0M ≈ **16.0%**

---

## 📊 Dashboard Build Guide

| Visual | Type | Fields |
|---|---|---|
| KPI cards (6) | Card | Total Sales, Total Profit, Profit %, Orders, Average Order Value, Customers |
| Year filter | Slicer | `'Dim date'[Year]` (set to 2025) |
| Category filter | Slicer | `'Dim product'[Category]` |
| Region filter | Slicer | `'Dim customer'[Customer Region]` |
| Reset button | Button + Bookmark | Clears all slicers |
| Sales by Category | Bar chart | Axis: Category · Values: Total Sales |
| Sales vs Last Year by Month | Line chart | Axis: Month name (sorted by Month Number) · Values: Total Sales, Sales LY |
| Sales by Store Type | Donut chart | Legend: StoreType · Values: Total Sales |
| Regional performance | Matrix | Rows: Customer Region (drill to governorate and city) · Values: Total Sales, Total Profit, Profit %, YoY % |

**Build steps**

1. Load the CSV and fix data types in Power Query.
2. Split it into `Fact sales` and the four dimension tables.
3. Create and set up `Dim date`, then build the relationships.
4. Write the DAX measures.
5. Add the six KPI cards, the three slicers and the four charts.
6. Align visuals, unify fonts and colors, and add the reset button.

---

## 💡 Key Insights

**2025 performance**

- **Sales:** EGP 4.54bn, up **16.0%** vs 2024 (EGP 3.92bn).
- **Profit:** EGP 1.08bn, a profit margin of **23.85%**, stable across all regions (23.7% to 23.95%).
- **Orders:** 385K · **Customers:** 20K · **Average order value:** about EGP 11.8K.

**Categories**

- **Electronics** leads with EGP 2,327M, about **51%** of total sales.
- Home Appliances (951M), Fashion (709M) and Furniture (516M) follow.
- Grocery is the smallest category at EGP 41M.

**Regions**

- **Greater Cairo** is the biggest region with EGP 1,554M (about 34%), followed by Delta (1,040M) and Alexandria & Coast (860M).
- All regions grew between **15% and 17%**; Canal (17.15%) and Delta (16.59%) grew fastest.

**Peak season**

- **November and December** are the peak, with EGP 538M and 562M versus roughly 310M to 373M in other months.
- These two months alone make up about **24%** of yearly sales.

**Sales channels**

- **Online** is the biggest channel (30.75%), followed by Hypermarket (28.47%), Street (20.42%) and Mall (20.36%).

**Recommendations**

- Prepare stock and marketing campaigns early for the November–December peak.
- Keep investing in the online channel, the largest and a major growth driver.
- Protect electronics margins, since the category drives about half of revenue.

---

## 📁 Repository Structure

```
├── README.md
├── Retail_Sales_Dashboard.pbix     # Power BI report
└── images/
    ├── dashboard.png
    └── star-schema.png
```

---

## 👤 About the Author

**Hashem Dandrawi**, mathematics graduate and data analyst (Excel · Power Query · Power Pivot · Power BI · DAX).

- 💼 LinkedIn: [https://www.linkedin.com/feed/]
- 📧 Email: [hashemdandrawi.0@gmail.com]

⭐ If you find this project useful, feel free to star the repository.

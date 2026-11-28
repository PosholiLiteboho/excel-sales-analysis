# Excel Sales Analysis Dashboard

## 1. Project Overview

This project uses Microsoft Excel to clean, analyse and visualise a
fictional retail sales dataset. The aim was to turn raw sales records
into useful business information through data preparation, calculated
fields, PivotTables, PivotCharts and an interactive dashboard.

The dashboard summarises sales performance and allows the viewer to
explore the figures using a shared regional filter.

**Project type:** Data cleaning, exploratory data analysis and dashboard
development\
**Tool:** Microsoft Excel\
**Dataset:** Simulated 2025 retail sales data\
**Currency:** Lesotho Maloti (M)

> **Data note:** The dataset is fictional and was created for portfolio
> and learning purposes. It does not represent the records of a real
> business.

## 2. Business Problem

Raw transaction records can be difficult to interpret without organising
and summarising them. A business may need to understand which products
generate the most revenue, how sales differ across regions, how
performance changes from month to month, and which payment methods
customers use.

This project addresses those questions by preparing the sales data and
presenting the results in a dashboard that makes the main patterns
easier to explore.

## 3. Project Objectives

The objectives were to:

-   Inspect the raw dataset and identify data-quality issues.
-   Remove a duplicate order identifier.
-   Standardise inconsistent text entries and clean unwanted whitespace.
-   Retain missing source values as blanks rather than inventing
    information.
-   Calculate gross sales, discount amounts and net sales.
-   Analyse sales by product, region, month and payment method.
-   Summarise key performance indicators (KPIs).
-   Build an Excel dashboard with charts and a shared regional filter.
-   Communicate findings and practical recommendations based on the
    analysis.

## 4. Dataset Description

The original dataset contains 12 fields describing retail transactions.
The cleaned analysis contains **240 sales records**, as reflected by the
order count in the completed analysis.

  Column             Description
  ------------------ ------------------------------------------------
  `Order_ID`         Identifier assigned to an order
  `Order_Date`       Date on which the order was recorded
  `Customer`         Customer name or identifier
  `Region`           Region associated with the sale
  `Product`          Product sold
  `Category`         Product category
  `Quantity`         Number of units recorded for the order
  `Unit_Price_M`     Unit price in Maloti
  `Discount_Rate`    Discount rate applied to the order
  `Payment_Method`   Method used to pay
  `Sales_Rep`        Sales representative associated with the order
  `Order_Status`     Status recorded for the order

Four additional fields were created during the analysis:

-   `Gross_Sales`
-   `Discount_Amount`
-   `Net_Sales`
-   `Month`

## 5. Tools and Excel Features

The project was completed in **Microsoft Excel**, using:

-   Worksheet-based data inspection and preparation
-   Excel formulas
-   PivotTables for summarising and comparing data
-   PivotCharts for visualising results
-   KPI cards and dashboard formatting
-   A shared regional filter to explore regional results

## 6. Data Cleaning and Preparation

The raw data was inspected before analysis. The following preparation
steps were completed:

-   Removed the duplicate `Order_ID` entry `LS-1036`.
-   Standardised inconsistent region names, including changing `maseru`
    to `Maseru` and removing the trailing space from `Leribe`.
-   Standardised product text, including `smartphone` to `Smartphone`.
-   Standardised payment-method text, including `Mobile money` to
    `Mobile Money`.
-   Cleaned whitespace in the `Sales_Rep` field.
-   Left missing values in `Customer`, `Quantity`, `Unit_Price_M`,
    `Order_Date` and `Discount_Rate` blank.

Missing source values were not filled with guessed values. This
preserves the distinction between information supplied in the dataset
and information that was unavailable.

### Data-quality limitation

Some missing values affect calculated fields. For example, Excel
multiplication involving a blank quantity or unit price can return zero.
A blank discount rate can result in a calculated discount amount of
zero, which makes net sales equal gross sales in that row. This does
**not** establish that the customer received no discount; the actual
discount is unknown.

Consequently, calculated totals should be interpreted with this
limitation in mind. In a real business setting, the missing values
should be checked against the original transaction records before
decisions are made.

## 7. Calculated Fields

The following calculated columns were added to the cleaned dataset:

  -----------------------------------------------------------------------
  Calculated field        Formula                 Purpose
  ----------------------- ----------------------- -----------------------
  `Gross_Sales`           `=G2*H2`                Quantity multiplied by
                                                  unit price

  `Discount_Amount`       `=M2*I2`                Gross sales multiplied
                                                  by discount rate

  `Net_Sales`             `=M2-N2`                Gross sales less
                                                  discount amount

  `Month`                 `=TEXT(B2,"mmmm")`      Month extracted from
                                                  the order date
  -----------------------------------------------------------------------

The formulas were filled down the dataset to calculate the values for
each record.

## 8. Data Analysis

PivotTables were created to summarise the cleaned data and examine
several aspects of sales performance.

The analysis covered:

1.  Overall performance: total revenue, number of orders and average
    order value.
2.  Product performance: net sales generated by each product.
3.  Regional performance: net sales across the five regions.
4.  Monthly performance: net sales across the months of the year.
5.  Payment-method analysis: sales associated with each payment method.

## 9. Dashboard Development

The dashboard brings the main results together in one Excel worksheet.

### Key performance indicators

  KPI                            Result
  --------------------- ---------------
  Total Revenue           M2,399,506.38
  Total Orders                      240
  Average Order Value         M9,997.94
  Units Sold                      1,039

### Charts and interactivity

The dashboard includes chart visualisations and a shared regional
filter. The filter was tested by selecting a region such as Maseru and
confirming that the displayed charts respond to the selection.

The PivotCharts in this workbook share the same field configuration and
regional filtering behaviour. Their displayed analysis is therefore
presented consistently as **Revenue by Region**, rather than assigning
different chart titles to charts that may display the same regional
breakdown. The shared filter allows the viewer to focus on a selected
region across the dashboard.

The dashboard was formatted with a consistent blue colour scheme, light
chart backgrounds, data labels, chart titles, legends and aligned visual
elements. Worksheet gridlines were hidden to give the dashboard a
cleaner presentation.

## 10. Key Business Insights

All revenue figures below are based on the completed analysis and are
expressed in Maloti.

### 10.1 Product performance

  Product               Net Sales
  --------------- ---------------
  Laptop            M1,160,263.53
  Smartphone          M481,284.25
  Desk                M400,151.01
  Office Chair        M169,819.70
  Headphones          M116,895.19
  Backpack             M41,422.39
  USB Drive            M16,912.53
  Notebook              M9,340.52
  Printer Paper         M8,817.26

**Insight:** Laptops generated the highest revenue, contributing
approximately 48.4% of total revenue. Printer Paper generated the lowest
revenue in the product analysis.

### 10.2 Regional performance

  Region            Net Sales   Approx. share
  ------------- ------------- ---------------
  Qacha's Nek     M582,975.72             24%
  Maseru          M554,523.42             23%
  Leribe          M437,329.03             18%
  Berea           M416,958.43             18%
  Mafeteng        M407,719.78             17%

**Insight:** Qacha's Nek recorded the highest revenue, followed closely
by Maseru. Together, these two regions contributed approximately 47% of
total revenue. Mafeteng recorded the lowest regional revenue.

### 10.3 Monthly performance

  Month           Net Sales
  ----------- -------------
  January       M145,565.65
  February       M63,755.35
  March         M338,760.29
  April          M83,514.91
  May           M283,189.24
  June          M255,725.83
  July          M207,050.72
  August        M168,708.01
  September     M222,675.66
  October       M204,283.21
  November      M120,864.02
  December      M305,413.49

**Insight:** March recorded the highest monthly revenue, while February
recorded the lowest. December was the second-highest month. The
variation suggests that sales were not evenly distributed throughout the
year. Since the dataset covers one year, further data would be needed to
establish whether these patterns represent recurring seasonality.

### 10.4 Payment-method analysis

  Payment Method       Net Sales   Approx. share
  ---------------- ------------- ---------------
  Bank Transfer      M697,687.11           29.1%
  Mobile Money       M615,915.50           25.7%
  Card               M609,879.85           25.4%
  Cash               M476,023.92           19.8%

**Insight:** Bank Transfer generated the highest revenue among the
payment methods. The three electronic methods---Bank Transfer, Mobile
Money and Card---accounted for approximately 80.2% of total revenue.
Cash accounted for the remaining 19.8%.

## 11. Business Recommendations

Based on the patterns observed in the dataset, the following actions
could be considered:

-   **Product management:** Prioritise appropriate stock planning for
    laptops, which generated nearly half of the recorded revenue.
    Investigate the demand, pricing and stock allocation of
    lower-revenue products before deciding whether changes are needed.
-   **Regional planning:** Maintain suitable stock availability in
    Qacha's Nek and Maseru. Investigate whether demand, product
    availability, pricing or marketing could explain the lower revenue
    recorded in Mafeteng.
-   **Monthly planning:** Review the factors that contributed to the
    stronger results in March and December. Investigate the lower
    results in February and April. Use more years of data before
    treating these patterns as seasonal.
-   **Payment facilities:** Maintain reliable electronic payment
    options, given their combined contribution to revenue. Continue
    monitoring customer payment preferences.

These are recommendations for further investigation, not proof of the
causes behind the observed sales patterns.

## 12. Limitations

-   The dataset is simulated and should not be treated as evidence of
    the performance of a real business.
-   Some source fields contain missing values that were deliberately
    left blank.
-   Blank values can affect calculated sales fields, particularly where
    quantity, unit price or discount rate is missing.
-   The analysis covers one year, so it cannot establish long-term
    trends or recurring seasonality.
-   The analysis describes patterns in the available data; it does not
    establish why those patterns occurred.
-   Recommendations should be validated with complete business records
    and additional context before being used for operational decisions.

## 13. Conclusion

This project demonstrates an end-to-end Excel sales-analysis workflow,
from inspecting and preparing raw data to calculating sales measures,
summarising results with PivotTables, and presenting findings in a
dashboard.

The analysis identified differences in product, regional, monthly and
payment-method performance. It also demonstrated how a shared regional
filter can help a dashboard user explore results interactively.

The project provided practical experience in data cleaning,
formula-based calculations, data summarisation, visualisation and
communicating findings in a business context.

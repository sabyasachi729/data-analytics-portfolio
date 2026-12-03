# DAX measures — Retail Sales Dashboard

Use these in **Power BI Desktop**. After running
`python clean_data.py`, import `data/cleaned_sales.xlsx`
(Get Data > Excel, sheet Cleaned_Data) and rename the table to **`Sales`**.
The measures below use `Sales[Sales]` for revenue and `Sales[Profit]`
for profit, matching the column names in the cleaned file.

> You need a Date table for the YoY / MoM measures. In Power BI:
> Modeling > New Table, then paste the `Calendar` formula below and
> mark it as a date table (Table tools > Mark as date table > Date).
> Then create a relationship: `Calendar[Date]` (one) to
> `Sales[Order Date]` (many).

## Date table (paste as a new table)

```dax
Calendar =
ADDCOLUMNS (
    CALENDAR ( DATE ( 2015, 1, 1 ), DATE ( 2018, 12, 31 ) ),
    "Year", YEAR ( [Date] ),
    "Month Number", MONTH ( [Date] ),
    "Month Name", FORMAT ( [Date], "mmmm" ),
    "Year-Month", FORMAT ( [Date], "yyyy-mm" ),
    "Quarter", "Q" & FORMAT ( [Date], "q" )
)
```

## Core measures

```dax
-- Total money taken in. Checked value: $2,297,200.86
Total Revenue =
SUM ( Sales[Sales] )
```

```dax
-- Total money kept after product cost. Checked value: $286,397.02
Total Profit =
SUM ( Sales[Profit] )
```

```dax
-- Profit as a share of revenue. Checked value: 12.47%
-- DIVIDE is used so a zero-revenue period shows blank, not an error.
Profit Margin =
DIVIDE ( [Total Profit], [Total Revenue] )
```

```dax
-- Number of order lines in the current filter. Checked value: 9,994
Order Lines =
COUNTROWS ( Sales )
```

```dax
-- Number of separate orders (an order can have several lines).
-- Checked value: 5,009
Distinct Orders =
DISTINCTCOUNT ( Sales[Order ID] )
```

```dax
-- Average money per order. Checked value: $458.61
Avg Order Value =
DIVIDE ( [Total Revenue], [Distinct Orders] )
```

## Growth measures

```dax
-- Revenue in the same month / period last year.
-- Needs the Calendar relationship above.
Revenue Last Year =
CALCULATE (
    [Total Revenue],
    SAMEPERIODLASTYEAR ( 'Calendar'[Date] )
)
```

```dax
-- Year-on-year growth. Example, checked from the data:
-- 2017 revenue grew +29.47% vs 2016; 2018 grew +20.36% vs 2017;
-- 2016 fell -2.83% vs 2015.
YoY Revenue Growth =
DIVIDE (
    [Total Revenue] - [Revenue Last Year],
    [Revenue Last Year]
)
```

```dax
-- Month-on-month growth (this month vs last month).
MoM Revenue Growth =
VAR CurrentRevenue = [Total Revenue]
VAR PreviousRevenue =
    CALCULATE (
        [Total Revenue],
        DATEADD ( 'Calendar'[Date], -1, MONTH )
    )
RETURN
    DIVIDE ( CurrentRevenue - PreviousRevenue, PreviousRevenue )
```

```dax
-- Profit in the same period last year, for a YoY profit comparison.
-- Checked: profit grew +24.37% in 2016, +32.74% in 2017, +14.24% in 2018.
Profit Last Year =
CALCULATE (
    [Total Profit],
    SAMEPERIODLASTYEAR ( 'Calendar'[Date] )
)

YoY Profit Growth =
DIVIDE (
    [Total Profit] - [Profit Last Year],
    [Profit Last Year]
)
```

## How to check your measures

Put the measures in a Card visual and compare with these checked values
(all from the cleaned data, 3 Jan 2015 – 30 Dec 2018):

| Measure | Checked value |
|---|---|
| Total Revenue | $2,297,200.86 |
| Total Profit | $286,397.02 |
| Profit Margin | 12.47% |
| Order Lines | 9,994 |
| Distinct Orders | 5,009 |
| Avg Order Value | $458.61 |
| YoY Revenue Growth, 2018 | +20.36% |
| YoY Revenue Growth, 2017 | +29.47% |

If a card shows a different number, first check: (1) the table is the
cleaned file (9,994 rows, not the 10,800-row raw file), (2) the Calendar
relationship is active, (3) no slicer is filtering the card.

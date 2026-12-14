# MySkill Sales Analytics Project

## Overview

This repository contains two Microsoft Excel workbooks created for the MySkill Microsoft Excel Basic course, built on a 9,994-row U.S. retail order dataset covering 2014 through 2017. One workbook answers six business analysis exercises using PivotTables and charts, and the other presents an interactive sales dashboard with slicers, KPI cards, and PivotCharts.

![Sales Analytics Dashboard](dashboard_screenshot.png)

## Background

Retail sales teams track revenue, profit margins, order volume, and product demand across regions and customer segments over time. Raw transaction tables make those patterns hard to read directly. Both workbooks in this project summarize 9,994 line-item orders into PivotTables and charts inside Excel, without external scripts or databases.

## Objectives

The project answers six business questions and packages the main metrics into a single-screen dashboard:

1. Calculate total sales, total profit, total quantity sold, and overall profit margin.
2. Track monthly sales and profit margin trends across the calendar year.
3. Measure sales share across Consumer, Corporate, and Home Office customer segments.
4. Rank the top 10 products by total sales revenue.
5. Break down sales, profit, and unit volume across product categories and sub-categories.
6. Filter metrics interactively by time period, customer segment, and U.S. geography.

## Features

Both workbooks share the same `Order Data` worksheet (`A1:W9995`), containing 20 raw order columns (`A:T`) and three formula-derived date columns (`U:W`): `Calendar` (`=DAY(B2)`), `Month` (`=TEXT(B2,"MMMM")`), and `Year` (`=TEXT(B2,"YYYY")`).

### Practice workbook

`Creating Sales Analytic.xlsx` contains the `Order Data` sheet and an Indonesian-language `Praktek` worksheet with six analysis sections:

- `PivotTable1` (`A11:B15`) computes Total Sales, Total Profit, Total Quantity, and a `profit margin` calculated field (`SUM(Profit)/SUM(Sales)`).
- `PivotTable2` (`A18:B30`) and a line chart (`Tren Sales Setiap Bulan`) aggregate sales by month from January to December.
- `PivotTable3` (`A37:B41`) and a pie chart break down sales percentages across the three customer segments.
- `PivotTable4` (`J2:K12`) and a horizontal bar chart (`Top 10 Product based on Sales`) rank the highest-grossing products.
- `PivotTable5` (`J18:N41`) summarizes sales, profit, and quantity by `Category` and `Sub-Category`.
- `PivotTable8` (`J44:K44`) adds a standalone `Month` report filter, while `Region` and `Calendar` (day-of-month) slicers filter all six PivotTables on the sheet.

### Sales analytics dashboard

`Sales Analytics Dashboard.xlsx` separates calculation tables from presentation across `Helper Sheet` and `Dashboard`:

- `Helper Sheet` holds four PivotTables backed by `Order Data` and a `Profit Margin` calculated field (`Profit/Sales`).
- `Dashboard` hides gridlines and arranges a `SALES DASHBOARD` banner, four KPI cards (`Total Sales`, `Total Profit`, `Quantity`, `Profit Margin`), three PivotCharts, and five slicers (`Year`, `Month`, `Segment`, `Region`, `State`).
- The monthly combo chart pairs column bars for `Sum of Sales` with a secondary-axis line for `Sum of Profit Margin` across January through December.
- The segment pie chart displays sales share with percentage data labels, and the horizontal bar chart displays `Top 10 Products based on Sales`.
- All five slicers use Report Connections to filter all four PivotTables on `Helper Sheet` simultaneously.

## Technology stack

This project runs exclusively in Microsoft Excel (authored in Excel 16.0300, compatible with Excel 2016, Excel 2019, and Microsoft 365; Excel 2010 or later is required for Slicers). It uses worksheet formulas (`DAY`, `TEXT`), PivotTables, PivotCache date grouping (`Months`, `Quarters`, `Years`), calculated fields, PivotCharts, Slicers, and drawing shapes. It contains no VBA macros, Power Query scripts, Power Pivot models, or external data connections.

## Repository structure

```text
MySkill-Sales-Analytics-Project/
├── Creating Sales Analytic.xlsx
├── README.md
├── Sales Analytics Dashboard.xlsx
└── dashboard_screenshot.png
```

| File | Size | Description |
| :--- | ---: | :--- |
| [Creating Sales Analytic.xlsx](Creating%20Sales%20Analytic.xlsx) | 2.24 MB | Practice workbook with `Order Data` and `Praktek` (6 PivotTables, 3 charts, 2 slicers) |
| [Sales Analytics Dashboard.xlsx](Sales%20Analytics%20Dashboard.xlsx) | 2.26 MB | Dashboard workbook with `Order Data`, `Helper Sheet`, and `Dashboard` (4 PivotTables, 3 charts, 5 slicers) |
| [dashboard_screenshot.png](dashboard_screenshot.png) | 328 KB | Screenshot of the `Dashboard` worksheet |
| [README.md](README.md) | | Project documentation |

## Installation and setup

1. Install Microsoft Excel 2010 or later (Excel 2016 or newer is recommended for chart and slicer styling).
2. Clone this repository or download the `.xlsx` files directly from GitHub:

```bash
git clone https://github.com/aldiansyahbs/MySkill-Sales-Analytics-Project.git
```

No package installation, environment variables, or external datasets are needed because all 9,994 order records and PivotCaches are embedded in the workbooks.

## Usage

1. Open [Sales Analytics Dashboard.xlsx](Sales%20Analytics%20Dashboard.xlsx) in Microsoft Excel and go to the `Dashboard` tab to view the visual report.
2. Click buttons in the `Year`, `Month`, `Segment`, `Region`, or `State` slicers on the left side to filter the three PivotCharts. Hold `Ctrl` (Windows) or `Command` (macOS) to select multiple items, or click the clear-filter icon on a slicer header to reset it.
3. Open [Creating Sales Analytic.xlsx](Creating%20Sales%20Analytic.xlsx) and go to the `Praktek` tab to inspect the six exercise tables and charts, or filter them with the `Region` and `Calendar` slicers.
4. If you add or edit rows on `Order Data`, select `Data > Refresh All` in Excel so all PivotTables and PivotCharts recompute from the updated range.

## Results and outputs

Across all 9,994 transaction rows (5,009 unique orders, 793 customers, 1,862 product IDs across 49 U.S. states and 531 cities from January 3, 2014 to December 30, 2017), the unfiltered dataset produces these totals:

| Metric | Value |
| :--- | ---: |
| Total Sales | $2,297,200.86 |
| Total Profit | $286,397.02 |
| Total Quantity | 37,873 units |
| Overall Profit Margin (`Profit / Sales`) | 12.47% |
| Average Discount | 15.62% (range: 0% to 80%) |

Sales composition by customer segment:

| Segment | Sales | Share of Sales |
| :--- | ---: | ---: |
| Consumer | $1,161,401.35 | 50.56% |
| Corporate | $706,146.37 | 30.74% |
| Home Office | $429,653.15 | 18.70% |

Category performance and loss-making sub-categories:

| Category | Sales | Profit | Quantity |
| :--- | ---: | ---: | ---: |
| Technology | $836,154.03 | $145,454.95 | 6,939 |
| Furniture | $741,999.80 | $18,451.27 | 8,028 |
| Office Supplies | $719,047.03 | $122,490.80 | 22,906 |

Three of the 17 sub-categories record a net loss across the four-year period: `Tables` (-$17,725.48), `Bookcases` (-$3,472.56), and `Supplies` (-$1,189.10). Combined across 2014 to 2017, monthly sales peak in November ($352,461.07), December ($325,293.50), and September ($307,649.95), and reach their lowest point in February ($59,751.25). The top-selling product is `Canon imageCLASS 2200 Advanced Copier` at $61,599.82.

## Limitations

Several workbook and platform behaviors affect how these files work today:

- The four KPI cards on `Dashboard` are static text shapes (`textlink=""`) unlinked from `Helper Sheet`, so selecting slicers updates the three charts without changing the KPI numbers at the top.
- KPI number formatting mixes comma and dot separators (`$2,297,201` and `$286,397` versus `37.873` for Quantity).
- `Dashboard` leaves custom titles blank on the monthly combo chart and the segment pie chart (which defaults to `Total`), while `Helper Sheet` still holds duplicate copies of all three charts and five slicers.
- In `Creating Sales Analytic.xlsx`, `Order Data!A1` is labeled `a` instead of `Order ID`, `Praktek!A15` reads `Proft Margin`, Question 1's prompt text says `sales/profit` while the calculated field computes `SUM(Profit)/SUM(Sales)`, Question 5 asks for `product name` while `PivotTable5` groups by `Category` and `Sub-Category`, `PivotTable8` (`Month`) is not linked to the other five PivotTables, and the `Calendar` slicer filters by day-of-month (`1` to `31`) instead of full dates.
- Both `.xlsx` files embed their own copy of the 9,994-row dataset, and non-Excel viewers (Google Sheets, LibreOffice Calc, Apple Numbers) can lose slicer controls or alter chart and shape layouts.

## Future improvements

- Link the four KPI card shapes on `Dashboard` directly to cells `Helper Sheet!C3:C6` with consistent number formatting.
- Remove the duplicate charts and slicers from `Helper Sheet` and add descriptive titles to the monthly combo chart and segment pie chart on `Dashboard`.
- Clean up the header, typo, and Question 5/6 discrepancies in `Creating Sales Analytic.xlsx`, or add a `LICENSE` file and raw CSV export to the repository.

## Author

Created by Aldiansyah Bintang ([aldiansyahbs](https://github.com/aldiansyahbs)). No `LICENSE` file is included in this repository.

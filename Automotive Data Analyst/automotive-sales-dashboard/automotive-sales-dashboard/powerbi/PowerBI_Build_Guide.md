# Automotive Sales & Profitability: Power BI Build Guide

All data is synthetic. Currency is INR.

## 1. Power Query
In Power BI Desktop: **Home > Transform data > New source > Blank query > Advanced Editor**. Create each query below with the name shown, and change the folder path.

### Sales
```m
let
  Source = Csv.Document(File.Contents("C:\Project\automotive-sales-dashboard\data\raw_sales.csv"), [Delimiter=",", Encoding=65001]),
  Head = Table.PromoteHeaders(Source),
  Clean = Table.TransformColumns(Head, {
    {"Dealer", each Text.Proper(Text.Trim(_)), type text},
    {"Model", each Text.Proper(Text.Trim(_)), type text},
    {"City", Text.Trim, type text}}),
  Types = Table.TransformColumnTypes(Clean, {
    {"InvoiceDate", type date}, {"Units", Int64.Type}, {"SellingPrice", Currency.Type},
    {"UnitCost", Currency.Type}, {"Discount", Currency.Type}}, "en-US"),
  Unique = Table.Distinct(Types, {"InvoiceNo"}),
  Key = Table.AddColumn(Unique, "VehicleKey", each [Model] & "|" & [Variant], type text)
in
  Key
```

### Dealer
```m
let
  Source = Table.Distinct(Table.SelectColumns(Sales, {"DealerID","Dealer","City","Region"}))
in
  Source
```

### Vehicle
```m
let
  Source = Table.Distinct(Table.SelectColumns(Sales, {"VehicleKey","Model","Variant","Segment","FuelType"}))
in
  Source
```

### Targets
```m
let
  Source = Csv.Document(File.Contents("C:\Project\automotive-sales-dashboard\data\targets.csv"), [Delimiter=",", Encoding=65001]),
  Head = Table.PromoteHeaders(Source),
  Types = Table.TransformColumnTypes(Head, {
    {"DealerID", type text}, {"MonthStart", type date}, {"TargetRevenue", Currency.Type}}, "en-US")
in
  Types
```

## 2. Date table (Modeling > New table)
```dax
Date =
ADDCOLUMNS(
    CALENDAR(DATE(2025,1,1), DATE(2026,12,31)),
    "Year", YEAR([Date]),
    "MonthNo", MONTH([Date]),
    "Month", FORMAT([Date], "MMM")
)
```
Mark it as a date table, and sort **Month** by **MonthNo**.

## 3. Relationships (one-to-many, single direction)
- Date[Date] → Sales[InvoiceDate]
- Date[Date] → Targets[MonthStart]
- Dealer[DealerID] → Sales[DealerID]
- Dealer[DealerID] → Targets[DealerID]
- Vehicle[VehicleKey] → Sales[VehicleKey]

## 4. Measures
```dax
Revenue = SUMX(Sales, Sales[Units] * Sales[SellingPrice] - Sales[Discount])
Total Cost = SUMX(Sales, Sales[Units] * Sales[UnitCost])
Gross Profit = [Revenue] - [Total Cost]
Margin % = DIVIDE([Gross Profit], [Revenue])
Units Sold = SUM(Sales[Units])
Total Discount = SUM(Sales[Discount])
Discount % = DIVIDE([Total Discount], [Revenue] + [Total Discount])
Target = SUM(Targets[TargetRevenue])
Target Achievement % = DIVIDE([Revenue], [Target])
Revenue LY =
VAR LastSale = CALCULATE(MAX(Sales[InvoiceDate]), REMOVEFILTERS())
RETURN
    CALCULATE([Revenue],
        SAMEPERIODLASTYEAR(FILTER(VALUES('Date'[Date]), 'Date'[Date] <= LastSale)))
YoY Growth % = IF(NOT ISBLANK([Revenue LY]), DIVIDE([Revenue] - [Revenue LY], [Revenue LY]))
Loss Making Invoices =
COUNTROWS(FILTER(Sales,
    Sales[Units] * (Sales[SellingPrice] - Sales[UnitCost]) - Sales[Discount] < 0))
```
Targets are by dealer and month, so use target visuals only with Date and Dealer fields, not model or salesperson.

## 5. Report pages
Add **Year** and **Region** slicers to each page.

| Page | Visuals |
|---|---|
| Executive Summary | Cards: Revenue, Gross Profit, Margin %, Units, YoY. Line: Revenue and Gross Profit by Month |
| Dealer Performance | Clustered bar: Revenue vs Target by Dealer. Matrix: Dealer, Salesperson, Revenue, Margin % |
| Profitability | Bar: Margin % by Model and Variant. Scatter: Discount % vs Margin % by Salesperson. Card: Loss Making Invoices |
| Product Mix | Donut: Units by FuelType. Stacked column: Revenue by Month and Segment |

## 6. Finish
Check that Power BI totals for Jan–Nov match the Excel dashboard. Then write three findings with one recommended action each.

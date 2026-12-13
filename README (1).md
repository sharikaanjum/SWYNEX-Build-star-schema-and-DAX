# Task 02 – Build Star Schema and DAX (Power BI Internship, Swynex)

**Author:** Sharika Anjum F
**Project:** Management reporting (simulated)
**Date:** 13 December 2026

> All data in this repository is synthetic or supplied practice data. No real customer, student or company records are used.

## 1. Purpose

Turn the cleaned sales table from Task 1 into a star schema (one fact table, date and product dimensions) and create DAX measures for sales and profit, then prove the model with documented validation tests.

## 2. Tools

- Power BI Desktop, version 2.160.1233.0 (64-bit, November 2026): Power Query Editor, Model view, DAX
- Microsoft Excel (validation sheet)

## 3. Inputs

| File | Description |
|---|---|
| `practice-data.csv` | Supplied practice input, 160 rows, 7 fields: sale_id, date, region, product, units, price, cost (identical to the Task 1 input) |
| `data-dictionary.csv` | Supplied field descriptions |
| `validation-template.csv` | Supplied validation template |

The starting point is the cleaned query `Clean_Sales` from Task 1 (`SalesCleaning.pbix`), saved as a new file `StarSchema.pbix`.

## 4. Original-to-output workflow

```
practice-data.csv
   -> Power Query: Clean_Sales (Task 1 cleaning, staging only, load disabled)
        -> FactSales    (reference of Clean_Sales, 160 rows, loaded)
        -> DimProduct   (reference of Clean_Sales, only product, duplicates removed, 5 rows, loaded)
   -> DAX table: DimDate (CALENDAR 1 Jan 2026 to 31 May 2026, 151 rows)
   -> Relationships in Model view (one-to-many, single direction)
   -> DAX measures on FactSales
   -> Validation tests T01 to T04
```

The Task 1 queries `Audit_DuplicateSaleIDs`, `practice-data csv`, `Test_Synthetic` and `Test_Audit_Duplicates` stay in the file with **Enable load switched off**, so they do not enter the model.

## 5. Star schema

![Model diagram](03_evidence/04_model_diagram.png)

| Table | Type | Columns | Key |
|---|---|---|---|
| FactSales | Fact | sale_id, date, region, product, units, price, cost | sale_id |
| DimProduct | Dimension | product | product |
| DimDate | Dimension | Date, Year, Month Number, Month Name, Quarter | Date |

| Relationship | Cardinality | Filter direction |
|---|---|---|
| DimProduct[product] to FactSales[product] | One to many | Single (dimension to fact) |
| DimDate[Date] to FactSales[date] | One to many | Single (dimension to fact) |

`DimDate` is created with DAX:

```
DimDate =
ADDCOLUMNS (
    CALENDAR ( DATE ( 2026, 1, 1 ), DATE ( 2026, 5, 31 ) ),
    "Year", YEAR ( [Date] ),
    "Month Number", MONTH ( [Date] ),
    "Month Name", FORMAT ( [Date], "MMMM" ),
    "Quarter", "Q" & QUARTER ( [Date] )
)
```

## 6. DAX measures

```
Total Units     = SUM ( FactSales[units] )
Total Sales     = SUMX ( FactSales, FactSales[units] * FactSales[price] )
Total Cost      = SUMX ( FactSales, FactSales[units] * FactSales[cost] )
Profit          = [Total Sales] - [Total Cost]
Profit Margin % = DIVIDE ( [Profit], [Total Sales] )
```

`SUMX` is used because the data has no sales-amount column and price changes from row to row. `DIVIDE` returns blank instead of an error when sales is zero.

Test measures used for validation:

```
Test Empty Margin     = CALCULATE ( [Profit Margin %], DimProduct[product] = "Product 9" )
Test Unmatched Dates  = COUNTROWS ( FILTER ( FactSales, ISBLANK ( RELATED ( DimDate[Date] ) ) ) ) + 0
Test Cost Above Price = COUNTROWS ( FILTER ( FactSales, FactSales[cost] > FactSales[price] ) ) + 0
```

## 7. Assumptions

- `price` and `cost` are **per unit** and in the same currency.
- Sales = units x price; Cost = units x cost; Profit = Sales - Cost.
- The product name is used as the product key, because the data has no product ID.
- Price is kept in the fact table, because it varies within each product.
- The date table covers 1 January to 31 May 2026, the range of the sales data.
- `region` stays in `FactSales`; a separate region dimension was not required by the task and was not built.

## 8. Decisions

- `Clean_Sales` is kept as a staging query and `FactSales` is a reference to it, so the Task 1 cleaning stays traceable.
- Measures, not calculated columns, are used for all calculations.
- Relationships filter in a single direction, from dimensions to the fact table.
- Test queries from Task 1 are excluded from the model by disabling load.

## 9. Validation summary

Details are in `task2-validation-completed.xlsx`; screenshots are in `03_evidence/`. Expected values were calculated from the CSV outside Power BI before testing.

| Test | Case | Result | Evidence |
|---|---|---|---|
| T01 | Normal input: five measures over all rows | Pass: 3,349 units; sales 933,826; cost 94,116; profit 839,710; margin 89.92% | `05_measures_vs_expected.png` |
| T02 | Filter by product through DimProduct | Pass: all five products and the total row match | `06_t02_by_product.png` |
| T03 | Empty input: margin for a non-existent product | Pass: blank, no error | `07_t03_empty_blank.png` |
| T04 | Constraint check: dates exist in DimDate; cost not above price | Pass: both counts are 0 | `08_t04_constraints_zero.png` |

## 10. How to reproduce

1. Open `02_working/StarSchema.pbix` in Power BI Desktop.
2. Click **Home > Transform data**. If a `DataSource.NotFound` error appears, open the gear icon next to **Source** for `Clean_Sales` and browse to `practice-data.csv` in `01_original/`.
3. Click **Close & Apply**, then open **Model view** to see the star schema.
4. Add the measures to a Table visual and compare them with section 9.

## 11. Limitations

- The data is synthetic and small (160 rows, 5 products, 5 months).
- Cost values are far below prices, so the profit margin (about 90%) is unrealistic; this is a property of the practice data.
- The practice data contains no rows that break the documented rules, so T04 shows that the rules hold but does not show behaviour on bad data.
- `DimDate` has a fixed range and must be extended for later data.
- Time-intelligence measures (year to date, previous month) were outside the task and not built.
- File paths in Power Query are absolute; if the folder moves, update the Source step.
- Numbers on screen use Indian digit grouping (for example 9,33,826 = 933,826).

## 12. Repository structure

```
01_original/    practice-data.csv, data-dictionary.csv, validation-template.csv
02_working/     StarSchema.pbix
03_evidence/    screenshots 01 to 09, task2-validation-completed.xlsx
README.md
```

# PR. 1 Fundamental Booster

A practical spreadsheet project demonstrating core Excel functions—from conditional logic and aggregations to dynamic lookups, text manipulation, date math, and array filtering—across three datasets.

## Workbook Contents

| Worksheet | Dataset | Key Tasks Implemented |
| :--- | :--- | :--- |
| **`Students Grade`** | 20 student records (`Student ID`, `Name`, `Math`, `Science`, `English`, `Enrollment Date`) | Average score (`ROUND`, `AVERAGE`), letter grade classification (Nested `IF`), dual-subject check (`IF` + `AND`), name extraction (`LEFT` + `FIND`, `UPPER`), conditional counts and averages (`COUNTIFS`, `AVERAGEIFS`), ID lookup (`VLOOKUP`), and top-performer extraction (`FILTER`). |
| **`Sales Data`** | 20 sales transactions (`Sales ID`, `Product`, `Region`, `Salesperson`, `Amount`, `Date`) | Currency and date formatting, tiered discounts with absolute cell references (`$N$1`), discount eligibility (`IF` + `OR`), financial rounding (`CEILING`, `FLOOR`), multi-criteria totals (`SUMIFS`), lookups (`VLOOKUP`, `XMATCH`, `XLOOKUP`, two-criteria `INDEX`/`MATCH`), and dynamic range calculations (`INDIRECT`, `OFFSET`). |
| **`Employee Data`** | 20 employee records (`Employee ID`, `Name`, `Department`, `Salary`, `Joining Date`) | Tenure in days (`TODAY()` date difference), text normalization (`LOWER`), and flexible employee lookups (`XLOOKUP`, `INDEX`/`MATCH`). |

## Functions & Concepts Covered

- **References & Formatting:** Relative (`A1`) and absolute (`$N$1`) cell references, Currency, and Short Date formatting.
- **Logical Functions:** `IF`, Nested `IF`, `AND`, `OR`.
- **Conditional Aggregations:** `COUNTIFS`, `SUMIFS`, `AVERAGEIFS`.
- **Lookup & Reference:** `VLOOKUP`, `XLOOKUP`, `XMATCH`, `INDEX` + `MATCH`, `INDIRECT`, `OFFSET`.
- **Text, Date & Math:** `LEFT`, `FIND`, `UPPER`, `LOWER`, `TODAY`, `ABS`, `ROUND`, `CEILING`, `FLOOR`.
- **Dynamic Arrays:** `FILTER`.

## Files

- `PR. 1 Fundamental Booster.xlsx` — Completed Excel workbook containing all data, formulas, and summary blocks.
- `README.md` — Project documentation.

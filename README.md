# Transaction Reconciliation Report

An Excel project that reconciles multi-currency transactions: it converts each amount to INR, matches it to an employee and department, flags duplicate Order IDs, and summarises the results in a dashboard.

![Dashboard]
<img width="833" height="595" alt="Screenshot (188)" src="https://github.com/user-attachments/assets/2163836b-fb42-40ee-890b-02866a23393e" />


## Overview

| Metric | Value |
|---|---|
| Transaction rows | 2,499 |
| Unique Order IDs | 2,489 |
| Total value (including duplicates) | ₹23,11,56,90,973.37 (about ₹2,311.57 crore) |
| Clients | 8 |
| Currencies | USD, EUR, GBP, SGD, AED |
| Period | 1 January 2026 to 1 May 2026 |

## Features

- **INR conversion:** `VLOOKUP` fetches the exchange rate, which is multiplied by the transaction amount.
- **Employee mapping:** `VLOOKUP` fetches the employee name and department from the employee master.
- **Error handling:** `IFERROR` labels IDs that are not found.
- **Duplicate check:** `COUNTIF` marks every row whose Order ID appears more than once.
- **Pivot tables:** totals by department, currency, client, employee and date.
- **Dashboard:** KPI cards, charts, and slicers for client, currency and department.

## Workbook structure

| Sheet | Contents |
|---|---|
| `Transactions` | Transaction data, formulas and reporting |
| `Employee Master` | 250 employees with ID, name and department |
| `FX Rates` | Fixed INR rate for each currency |
| `Task Instructions` | Project requirements |

## Key formulas

Formulas are shown for row 2.

```excel
Rate:        =VLOOKUP(E2,'FX Rates'!$A$2:$B$6,2,FALSE)
INR Amount:  =$C2*$D2
Employee:    =IFERROR(VLOOKUP(I2,'Employee Master'!$A$2:$B$251,2,FALSE),"Employee not found")
Department:  =IFERROR(VLOOKUP(I2,'Employee Master'!$A$2:$C$251,3,FALSE),"Department not found")
Duplicate:   =IF(COUNTIF($A$2:$A$2500,A2)>1,"Duplicate","Unique")
```

## Data quality findings

- 20 rows share an Order ID with another row (10 extra entries, about ₹9.51 crore).
- 14 rows have an Employee ID that is not in the employee master.

## Pivot tables

![Pivot tables]
<img width="723" height="607" alt="Screenshot (189)" src="https://github.com/user-attachments/assets/f6d4a52d-afb1-4859-a80b-6d63352cbd7b" />


## How to use

1. Download `Transaction_Reconciliation_Report.xlsx`.
2. Open it in desktop Microsoft Excel.
3. Use the slicers to filter the dashboard.
4. After changing data, select **Data > Refresh All** to update the pivot tables.

## Skills demonstrated

Lookup formulas, error handling, duplicate detection, pivot tables, pivot charts, slicers and dashboard design.

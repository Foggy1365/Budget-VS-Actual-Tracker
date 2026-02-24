# Budget vs. Actuals Tracker
**Tools:** Microsoft Excel | XLOOKUP | SUMIFS | Pivot Tables | Conditional Formatting

---

## Project Overview

This project simulates a real-world financial analysis task where raw transaction data is cleaned, aggregated, and compared against approved departmental budgets. The goal is to identify over- and under-budget cost centers across departments and quarters, providing actionable insight for stakeholder review.

---

## Business Problem

Finance and operations teams regularly receive large volumes of raw expenditure data that contains errors, inconsistencies, and missing values. Before any meaningful analysis can be done, the data must be cleaned and validated. This project replicates that end-to-end workflow — from dirty raw data to a clean executive summary.

---

## Dataset

| Sheet | Rows | Description |
|---|---|---|
| Actuals_Raw | 6,500 | Transaction-level spend data (cleaned from 8,500 raw records) |
| Budget_Table | 400 | Approved budget by department, category, and quarter |
| Budget_vs_Actuals | 400 | Cleaned summary with variance analysis |
| Variance by Dept | — | Pivot table executive summary |
| Data_Dictionary | — | Column definitions and known data issues |

**Dimensions:** 10 departments, 10 cost categories, 4 quarters (Q1–Q4 2024), 13 columns

---

## Data Cleaning

The original dataset contained 8,500 rows with multiple quality issues. Cleaning was performed directly in the Actuals_Raw sheet, reducing the dataset to 6,500 validated records. Issues identified and resolved:

- Removed unapproved transactions (Approved = "No")
- Removed rows with blank Department values
- Standardized department name casing using `PROPER()` and removed trailing spaces using `TRIM()`
- Removed rows with NULL, zero, or negative Amount values
- Standardized inconsistent date formats and removed rows with missing dates
- Identified and removed duplicate invoice numbers (INV-55555)

**Result:** Dataset reduced from 8,500 rows to 6,500 validated records

---

## Analysis Approach

**Step 1 — Aggregate Actuals**
Used `SUMIFS` to calculate total actual spend for each Department + Cost Category + Quarter combination from the cleaned transaction data.

**Step 2 — Pull Budget Figures with XLOOKUP**
Created a concatenated lookup key (`Department|Cost_Category|Quarter`) in the Budget_Table sheet, then used `XLOOKUP` to match and return the corresponding budgeted amount for each row in the analysis sheet.

```excel
=XLOOKUP(A2&"|"&B2&"|"&C2, Budget_Table!$E:$E, Budget_Table!$D:$D, 0)
```

**Step 3 — Calculate Variances**
- Variance ($): `=Actual - Budget`
- Variance (%): `=IFERROR((Actual - Budget) / Budget, 0)`

**Step 4 — Status Flags**
Applied an IF formula to label each row as Over Budget, Under Budget, On Budget, or No Spend, with conditional formatting to highlight over-budget rows in red and under-budget rows in green.

**Step 5 — Pivot Summary**
Built a Pivot Table summarizing total actuals, budget, and variance by department with an interactive slicer for filtering by department and quarter.

---

## Key Skills Demonstrated

- Data cleaning and validation on large datasets (8,500 rows)
- XLOOKUP with concatenated multi-column lookup keys
- SUMIFS for conditional aggregation across sheets
- Variance analysis (dollar and percentage)
- Conditional formatting for at-a-glance reporting
- Pivot Tables with slicers for interactive summaries
- Data dictionary documentation

---

## File Structure

```
budget-vs-actuals/
│
├── budget_vs_actuals_project.xlsx   # Main project file
└── README.md                        # Project documentation
```

---

## How to Use

1. Open `budget_vs_actuals_project.xlsx`
2. Start on the `Data_Dictionary` sheet to understand the data structure
3. Review `Actuals_Raw` to see the cleaned transaction data
4. Review the completed variance analysis on the `Budget_vs_Actuals` sheet
5. See the executive summary on the `Variance by Dept` sheet

---

## Project Context

This project was built as part of a data analytics portfolio targeting Business Analyst and Data Analyst roles. It demonstrates the ability to handle realistic, messy data and produce a clean, stakeholder-ready output using core Excel skills.

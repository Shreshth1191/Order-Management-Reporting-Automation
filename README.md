# Order Management & Reporting Automation

An Excel-based project focused on organizing retail order data, tracking orders, identifying potential issues, and creating MIS reports with the help of Excel automation.

## About the Project

This project was built to make retail order data easier to manage and analyze. It brings together data cleaning, order tracking, issue identification, reporting, and basic VBA automation in one Excel workbook.

## Tools & Technologies

- Microsoft Excel
- Power Query
- PivotTables
- VLOOKUP
- VBA (Macros)

## What I Built

**1. Data Cleaning & Transformation**
- Used Power Query to clean and organize raw retail order data.
- Standardized column names and corrected data types.

**2. Order Tracking**
- Created structured order trackers to organize order information.
- Added order-level record counts and status conflict flags.

**3. Issue Tracking**
- Created an issue tracker using VLOOKUP.
- Identified 214 orders associated with multiple recorded statuses for further review.

**4. MIS Reporting**

Created four PivotTable-based reports:

- Order Status Summary
- Monthly Order Trends
- Category & Channel Analysis
- Geographic Order Summary

**5. Data Quality Checks**

Created a separate summary to check:
- Missing Order IDs, Customer IDs, Dates, and Statuses.
- Exact duplicate records.
- Orders associated with multiple statuses.

## VBA Automation

Added two macros to make recurring reporting tasks easier:

- **RefreshMISReports:** Triggers the workbook refresh command.
- **FormatMISReports:** Automatically adjusts column widths across MIS report sheets.

## Workbook Structure

| Worksheet | Purpose |
|---|---|
| Raw_Data | Original dataset |
| Clean_Data | Cleaned data |
| Order_Tracker | Order tracking |
| Order_Tracker_Final | Final order tracker |
| Issue_Tracker | Issue review and tracking |
| MIS_Order_Status | Status-wise reporting |
| MIS_Monthly_Report | Monthly reporting |
| MIS_Category_Channel | Category and channel analysis |
| MIS_Geography | State and city-wise reporting |
| Data_Quality_Summary | Data quality results |

## Key Findings

- **31,047** source records processed.
- **0** exact duplicate records across all columns.
- **0** missing values in the checked key fields.
- **214** orders associated with multiple recorded statuses and flagged for review.

These status conflicts are review candidates, not necessarily confirmed data errors.

## Project Files

- Excel workbook (`.xlsx`)
- Macro-enabled Excel workbook (`.xlsm`)

## Note

This is a self-built practice project using a retail order dataset. It demonstrates practical skills in Excel, Power Query, MIS reporting, data validation, and basic VBA automation.

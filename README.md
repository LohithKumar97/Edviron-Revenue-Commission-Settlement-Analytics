## Edviron Revenue, Commission & Settlement Analytics

This repository contains an Excel-based analytics model built for the **Edviron – Revenue, Commission & Settlement Analytics** assignment.

### Project Overview

The model analyzes transactional earnings from Edviron’s platform across three pricing layers:
- **Edviron Buying Price** – cost at which Edviron buys payment processing.
- **Partner Pricing (ERP Pricing)** – rate at which Edviron sells payment processing to ERP partners.
- **Merchant Pricing (School Pricing)** – rate at which ERP sells payment processing to schools.

Using these layers, the workbook computes:
- **ERP Revenue** = Merchant Pricing − Partner Pricing  
- **Edviron Net Revenue** = Partner Pricing − Edviron Buying  
- **Edviron Gross Revenue** = ERP Revenue + Edviron Net Revenue  
- Exposure and settlement metrics (amount payable to ERP, amount retained by Edviron, pending exposure, etc.).

### Files

- `Commission Report File 1 (1).xlsx`  
  Main Excel workbook containing:
  - Raw transaction data.
  - Pricing normalization (Flat / % converted to INR per transaction).
  - Revenue and settlement calculations.
  - Pivot-based reports (time, partner, gateway, payment method, exposure).
  - Interactive dashboard with slicers/filters and KPIs.

> Note: The assignment requires a macro-enabled workbook (`.xlsm`). When working locally, save the Excel file as **Excel Macro-Enabled Workbook (.xlsm)** before final submission.

### How to Use

1. **Open the Excel workbook** in Microsoft Excel 2019 or later (or Microsoft 365).
2. If prompted, **enable macros** so any VBA utilities (such as refresh helpers) can run.
3. Use the **Dashboard** sheet to:
   - Filter by date range, partner (ERP), gateway, and payment method.
   - View KPIs such as Total Transactions, GMV, ERP Revenue, Edviron Net, Edviron Gross, Pending Exposure, Unique Users, and frequency of payments per user.
4. Use the **Reports** sheet(s) to inspect underlying PivotTables and detailed breakdowns.
5. Refer to the **Assumptions/Notes** sheet (if present) for:
   - Revenue logic.
   - Data and pricing assumptions.
   - Dashboard design rationale.

### Technologies

- **Microsoft Excel** (2019 / Microsoft 365)
- **PivotTables, PivotCharts, Slicers/Timeline**
- Optional **VBA** (macros) for refresh/navigation helpers


# Automated Sales Dashboard (Excel)

An interactive, automated Excel dashboard built from raw order records using text cleanup, cross-sheet lookups, conditional logic, data validation, PivotTables, and Slicers.

## Dashboard Preview
![Dashboard Preview](dashboard_preview.png)

## Key Features & Formulas Used
- **Data Cleaning & Validation:** Standardized sales rep names using `PROPER(TRIM())` and restricted region entries with drop-down Data Validation lists.
- **Cross-Sheet Lookups:** Used `XLOOKUP` with fallback handling to pull product names, categories, and unit prices from the `Products` master list (`Invalid ID` / `Unknown` fallback for invalid SKUs like `PRD-999`).
- **Dynamic Calculations:** Calculated line-item revenue, dynamic commission rates using absolute cell references (`$L$1`), and `IF` logic to flag `High Value` orders (≥ 20,000).
- **Regional Summary:** Built a conditional summary box using `COUNTIF` and `SUMIF` across North, South, East, and West regions.
- **Interactive Reporting:** Connected a PivotTable, Clustered Column PivotChart, and `Category` / `Order Status` Slicers on the `Dashboard` tab.

## Key Findings
- **Total Revenue:** 156,500 across 10 orders (**South** leads at 69,000, followed by **North** at 56,000, **East** at 16,000, and **West** at 15,500).
- **Top Accessories Region:** **West** leads Accessories revenue at 15,500.

## Dashboard Verification Questions & Answers
1. **Dynamic Rate Test:** *When changing the commission rate on `Sales_Data` from `5%` to `10%` and refreshing the PivotTable, did all commission numbers update automatically without editing any formulas?*
   - **Answer:** **Yes.** Every commission figure updated automatically (doubling each value) without modifying any formulas because the commission formula uses an absolute cell reference (`$L$1`).
2. **Slicer Filter Test:** *When filtering `Accessories` on the Category Slicer, which region has the highest revenue?*
   - **Answer:** **West** has the highest revenue for **Accessories** at **15,500** (`ORD-04` for 7,500 + `ORD-08` for 8,000), followed by North (11,000), East (4,000), and South (0).
3. **Chart Rule Check:** *Why is a Column Chart better than a Line Chart for displaying Revenue by Region?*
   - **Answer:** A **Column Chart** is better because **Region** (`North`, `South`, `East`, `West`) consists of discrete, unordered categories rather than continuous time-series data. Connecting separate regions with a line would falsely suggest a continuous trend or progression between them, whereas vertical columns cleanly compare individual totals.

## Repository Contents
- `Sales_Dashboard.xlsx` — Complete Excel workbook containing `Products`, `Sales_Data`, and `Dashboard` sheets.
- `dashboard_preview.png` — Visual preview of the interactive PivotTable, PivotChart, Slicers, and verification notes.

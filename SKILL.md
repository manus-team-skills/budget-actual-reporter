---
name: budget-actual-reporter
description: Generates a formula-driven, font-color-coded Budget vs. Actual Excel spreadsheet and a clean slide deck. Uses the standard financial spreadsheet color convention (blue = hardcoded, black = same-sheet formula, green = cross-sheet link, red = error/external). Use when the user asks to create a budget vs. actual comparison, financial report, or presentation for a specific company and period.
---

# Budget vs. Actual Reporter

This skill automates the creation of a professional, formula-driven Budget vs. Actual (BvA) Excel spreadsheet and a corresponding clean slide deck presentation.

## When to Use

Use this skill when the user requests:
- A budget vs. actual comparison spreadsheet
- A financial report comparing budgeted to actual figures
- A slide deck summarizing financial performance against a budget
- Anonymized financial reporting templates

## Workflow

1. **Generate the Spreadsheet:**
   Run the bundled Python script to generate the formula-driven Excel workbook. The script takes the company name, period, and output file path as arguments.
   
   ```bash
   python3.11 /home/ubuntu/skills/budget-actual-reporter/scripts/build_bva_spreadsheet.py "Company Name" "Period (e.g., April 2026)" "/path/to/output.xlsx"
   ```
   
   *Note: If no arguments are provided, it defaults to "Anonymized Company, Inc." and "Current Period".*

2. **Generate the Slide Deck:**
   Use the `slide_initialize` tool to create a new presentation project, then use `slide_edit` to create clean, text-and-data-focused slides summarizing the financial results.
   
   - **Style:** Professional, ledger-paper aesthetic. Use monospaced fonts for numbers/headers (e.g., Roboto Mono) and sans-serif for body text (e.g., DM Sans). Use 1px solid borders and pill-shaped containers for key metrics.
   - **Content:** Focus on key variances, revenue performance, expense discipline, and the financial bridge.
   - **Prohibitions:** Do NOT use images, screenshots, or website UI styles (rounded corners, shadows). Keep it clean and data-driven.

3. **Deliver to User:**
   Present the slides using `slide_present` and deliver the Excel spreadsheet via the `message` tool.

## Spreadsheet Features

The generated Excel workbook includes:
- **Cover:** Company header, table of contents, and cell-type legend.
- **Budget vs. Actual — P&L:** Full income statement with formula-driven variance analysis.
- **Revenue Breakdown:** Revenue by client, linked to P&L inputs.
- **Expense Breakdown:** Expenses by category, linked to P&L inputs.
- **Dashboard:** KPI summary and variance chart.

**Layout:** Five columns — Line Item, Budget, Actual, Variance ($), Variance (%). The Status column has been removed; variance direction is communicated entirely through background color coding. Section headers (REVENUE, OPERATING EXPENSES) use dark blue (`#003366`).

**Cell-Type Convention — Font Color (non-variance columns, white background):**

| Color | Usage | Hex | RGB |
|---|---|---|---|
| **Blue** | Hard-coded inputs & historical data | `#0000FF` | (0, 0, 255) |
| **Black** | Formulas within the same worksheet | `#000000` | (0, 0, 0) |
| **Green** | Links/References to other worksheets or workbooks | `#008000` | (0, 128, 0) |
| **Red** | Errors, warnings, or external file links | `#FF0000` | (255, 0, 0) |

**Variance Columns Convention — Background Color (font always black):**

Variance ($), Variance (%), and Status columns (D, E, F) use **black font** on a **color-coded background** that reflects whether the variance is favorable or unfavorable. Favorability is context-aware:

| Background | Meaning | Revenue rows | Expense rows |
|---|---|---|---|
| Green (`#C6EFCE`) | Favorable | Actual > Budget | Actual < Budget |
| Red (`#FFC7CE`) | Unfavorable | Actual < Budget | Actual > Budget |
| White | On target | Variance = 0 | Variance = 0 |

A full legend (font colors + variance backgrounds) is embedded on the Cover sheet and Dashboard of every generated workbook.

## Slide Deck Structure (Example)

1. **Title Slide:** Company Name, "Monthly Financial Review", Period.
2. **Executive Summary:** High-level KPIs (Revenue, Gross Income, OpEx, Net Income) and key insight.
3. **Revenue Performance:** Table showing revenue by stream/client with variances.
4. **Expense Variance:** List of key expense categories and their variances.
5. **Expense Discipline & Margin:** Bridge table showing the path from previous net income to current/projected net income.
6. **Financial Bridge:** Summary table of key metrics (Revenue, EBITDA, Net Income, Margin) comparing actuals to budget.
7. **Appendix: Detailed Variance:** Detailed line-item variance analysis table.

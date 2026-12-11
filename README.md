[README (1).md](https://github.com/user-attachments/files/36236521/README.1.md)
# Blinkit Inventory Analytics Dashboard

An interactive inventory dashboard built in Microsoft Excel using PivotTables, slicers, charts, formulas and VBA. It provides visibility into stock levels, low-stock risks, sales versus purchase trends and reorder requirements across four warehouses. The workbook also includes **Chotu**, a VBA-based assistant that answers common inventory questions.

---

## Table of Contents

1. [Project Information](#1-project-information)
2. [Objective](#2-objective)
3. [Tools & Technologies](#3-tools--technologies)
4. [Dataset Description](#4-dataset-description)
5. [Key Features](#5-key-features)
6. [Workbook Structure](#6-workbook-structure)
7. [Development Approach](#7-development-approach)
8. [Getting Started](#8-getting-started)
9. [Challenges & Resolutions](#9-challenges--resolutions)
10. [Learning Outcomes](#10-learning-outcomes)
11. [Conclusion](#11-conclusion)
12. [Repository Structure](#12-repository-structure)
13. [Screenshots](#13-screenshots)

---

## 1. Project Information

| Field | Details |
|---|---|
| Project Title | Blinkit Inventory Analytics Dashboard |
| Category | Inventory & Supply Chain Management |
| Duration | 4 Days |
| Software | Microsoft Excel (Desktop) |
| Automation | VBA (macros and UserForm) |
| Student Name | Sounak Kundu |
| AF Code | AF05375520 |
| Trainer | Sayan Sir |
| Submission Date | 11.12.2026 |
| GitHub Username | [Sounak-Kundu](https://github.com/Sounak-Kundu) |

---

## 2. Objective

The goal of this project is to convert a raw inventory sheet into a decision-support tool for managers. The dashboard tracks stock quantity, inventory value, sales and purchase values, and low-stock items across four warehouses.

- **Slicers** allow filtering by warehouse, category and stock status.
- **Chotu**, the built-in assistant, lets users ask simple questions instead of navigating PivotTables manually.

---

## 3. Tools & Technologies

| Area | Details |
|---|---|
| Spreadsheet | Microsoft Excel for data storage and analysis |
| Analysis | 10 PivotTables and PivotCharts |
| Filtering | Slicers for Warehouse, Stock Status and Category |
| Formulas | `IF`, `MAX`, `TEXT`, `OFFSET`, `IFERROR`, `GETPIVOTDATA` |
| Named Range | `InventoryData` |
| Automation | VBA: `RefreshDashboard` macro and Chotu UserForm |

---

## 4. Dataset Description

The `Inventory` sheet contains **1,000 records** covering **January to December 2025**.

### Source Fields

| Field | Description |
|---|---|
| Date | Date of the record |
| Product | 13 products, e.g. Mixer Grinder, Bluetooth Speaker, Office Chair, WiFi Router |
| Category | 6 categories: Electronics, Furniture, Home Appliances, Office Supplies, Personal Care, Others |
| Warehouse | 4 locations: BLR Central, HSR Hub, MYS Hub, Whitefield Hub |
| Supplier | 4 suppliers: ABC Distributors, Greenline Trading, Metro Wholesale, Sunrise Traders |
| Quantity | Units currently in stock |
| Reorder Level | Minimum stock level before reordering |
| Unit Price (₹) | Price per unit |
| Sales Qty | Units sold |

### Calculated Fields

Stock Status, Purchase Value, Sales Value, Month, Inventory Value, Reorder Quantity, Above Reorder Quantity and Above Reorder Inventory Value.

### Stock Status Logic

| Condition | Status |
|---|---|
| Quantity = 0 | Out of Stock |
| Quantity ≤ Reorder Level | Low Stock |
| Otherwise | In Stock |

### Status Distribution

| Status | Records |
|---|---|
| In Stock | 761 |
| Low Stock | 234 |
| Out of Stock | 5 |
| **Total** | **1,000** |

---

## 5. Key Features

### KPI Cards

Total Inventory Value, Total Quantity, Low Stock Count, Total Sales Value, Total Purchase Value and Average Unit Price. All cards update dynamically with slicer selections.

### Slicers

Filter the entire dashboard by **Warehouse**, **Stock Status** and **Category**.

### Charts

- Monthly Sales vs Purchase Trend
- Inventory Value by Category
- Top 10 Products Above Reorder Level
- Inventory Turnover by Category
- Stock Status Breakdown
- Purchase Value by Supplier
- Stock Quantity by Warehouse

### Chotu Inventory Assistant (VBA)

A chat interface built with an Excel UserForm. Users type a question, click **Send**, and receive an answer drawn from the workbook data.

Sample queries:

- What is the total stock quantity?
- Which products are low in stock?
- Show out of stock products
- Show Refrigerator 250L
- Give me BLR Central stock report

> **Note:** Chotu uses VBA keyword matching with predefined responses. It is **not** connected to any external AI service.

---

## 6. Workbook Structure

| Sheet | Purpose |
|---|---|
| `Dashboard` | Final dashboard with KPIs, charts, slicers and the Chotu button |
| `Pivot` | PivotTables and KPI calculations feeding the dashboard |
| `Inventory` | Raw data and calculated columns |
| `Questions` | Test questions used to validate the assistant |
| `Sheet1` | Supporting PivotTables |

Raw data, analysis and presentation are kept on separate sheets so that changes to one layer do not break the others.

---

## 7. Development Approach

1. **Data preparation:** Created the `Inventory` sheet with 1,000 rows, added calculated columns and defined the named range `InventoryData`.
2. **PivotTables:** Built summaries on the `Pivot` sheet for KPIs, monthly trend, category value, top products, warehouse stock and supplier purchases.
3. **Charts:** Created PivotCharts from these summaries and placed them on the `Dashboard`.
4. **Slicers:** Connected the Warehouse, Stock Status and Category slicers so the dashboard filters together.
5. **Dynamic KPIs:** Used `GETPIVOTDATA()` wrapped in `IFERROR` so the cards respond to slicers.
6. **VBA development:** Built the Chotu UserForm (chat box, question box, Send and Close buttons), implemented keyword-matching logic and wrote a macro to refresh the dashboard.
7. **Testing:** Compared dashboard figures against raw data under multiple filter combinations and tested a wide range of assistant queries.

---

## 8. Getting Started

1. Download the repository (**Code** → **Download ZIP**) and extract it.
2. Open `BLINKIT_DASHBOARD_Project.xlsb` in **Microsoft Excel Desktop**.
3. Click **Enable Macros** when prompted. Chotu requires macros, so a macro-free `.xlsx` copy will not work.
4. Go to the **Dashboard** sheet and use the slicers to filter the data.
5. Open the **Chotu** section, type a question and click **Send**.

**Requirements:** Microsoft Excel Desktop with macros enabled.

---

## 9. Challenges & Resolutions

| # | Challenge | Resolution |
|---|---|---|
| 1 | **Managing many PivotTables.** Some were deleted during restructuring, breaking dependent charts. | Recreated the required PivotTables and consolidated them on a dedicated `Pivot` sheet. |
| 2 | **Slicers not updating every report.** Selecting a category did not change all reports. | Organised the PivotTables properly and verified each slicer's report connections. |
| 3 | **KPI cards ignoring slicers.** Formulas read directly from `Inventory`, which slicers do not filter. | Switched to `GETPIVOTDATA()` so the cards read from slicer-connected PivotTables. |
| 4 | **`#REF!` error** in Total Inventory Value after a refresh. | Traced the broken references and replaced them with PivotTable-based references. |
| 5 | **KPI showing ₹0.0K.** `GETPIVOTDATA()` pointed to the wrong PivotTable. | Re-pointed it to the PivotTable containing the Inventory Value field. |
| 6 | **KPI values disappearing after refresh.** | Made pivot references more robust and wrapped formulas in `IFERROR`. |
| 7 | **VBA error "Invalid inside procedure".** `Option Explicit` was placed inside a procedure. | Moved it to the top of the module, before any procedure, and cleaned up the code. |
| 8 | **"Compile VBAProject" greyed out.** The project was stuck in Break Mode. | Reset the project to exit Break Mode, after which compilation worked. |
| 9 | **Chotu missing queries** such as "What is the stock?" due to narrow keywords. | Added keyword variations to handle different phrasings. |
| 10 | **Building the chat window.** The history box, input box and buttons had to work together. | Wrote code to display the question, generate the answer, clear the input and scroll to the latest message. |
| 11 | **Dashboard fragility.** Deleting a PivotTable could break charts and KPIs. | Separated data, pivots and dashboard into different sheets. |
| 12 | **Verifying accuracy.** | Repeatedly compared dashboard values, pivot totals and Chotu's answers against raw records under different filters. |

---

## 10. Learning Outcomes

- Building PivotTables, PivotCharts and slicer-driven dashboards
- Creating dynamic KPI cards with `GETPIVOTDATA()`
- Applying `IF`, `TEXT`, `MAX`, `OFFSET`, `IFERROR` and named ranges
- Diagnosing formula problems such as `#REF!` and incorrect references
- Writing VBA, including module structure, UserForms and event handling
- Debugging and testing an Excel application
- Organising and documenting a project on GitHub

---

## 11. Conclusion

This project demonstrates how Excel can transform raw inventory records into an actionable decision-support tool. The dashboard highlights low-stock items, shows how sales and purchases move across the year, and compares warehouses and categories at a glance. The Chotu assistant makes the data more accessible, and resolving the errors encountered along the way provided practical debugging experience beyond the standard workflow.

---

## 12. Repository Structure

```text
blinkit-inventory-analytics-dashboard/
├── README.md
├── BLINKIT_DASHBOARD_Project.xlsb
├── Advanced_Excel_Project_Report.docx
└── screenshots/
    ├── dashboard.png
    ├── pivot-analysis.png
    └── chotu-assistant.png
```

---

## 13. Screenshots

### Dashboard
![Dashboard](https://github.com/Sounak-Kundu/Blinkit_Dashboard/blob/main/prt%20sc/dashboard.png)

### Pivot Analysis
![Pivot Analysis](https://github.com/Sounak-Kundu/Blinkit_Dashboard/blob/main/prt%20sc/pivot-analysis.png)

### Chotu Assistant
![Chotu Assistant](https://github.com/Sounak-Kundu/Blinkit_Dashboard/blob/main/prt%20sc/chotu-assistant.png)

---

**Author:** Sounak Kundu · [GitHub](https://github.com/Sounak-Kundu)

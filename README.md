# 📦 Blinkit Inventory Analytics Dashboard

An interactive inventory dashboard I built in Microsoft Excel using PivotTables, slicers, charts, formulas and VBA. It shows what's in stock, what's running low, how sales compare with purchases, and which products need reordering. It also has a small VBA chat assistant called **Chotu** that answers inventory questions.

---

## 1. Project Information

| Details | Information |
|---|---|
| Project Title | Blinkit Inventory Analytics Dashboard |
| Category | Inventory & Supply Chain Management |
| Duration | 4 Days |
| Software | Microsoft Excel (Desktop) |
| Automation | VBA (macros and UserForm) |
| Student Name | [Your Name] |
| AF Code | [Your AF Code] |
| Trainer Name | [Trainer Name] |
| Submission Date | [Date] |
| GitHub Username | [Your GitHub Username] |

---

## 2. Project Objective

I wanted to turn a plain inventory sheet into something a manager could actually use. The dashboard tracks stock quantity, inventory value, sales and purchase values, and low-stock items across four warehouses. With slicers, anyone can filter the numbers by warehouse, category or stock status, and the Chotu assistant lets them ask simple questions instead of digging through pivots.

---

## 3. Tools & Technologies Used

- **Microsoft Excel**: data storage and analysis
- **PivotTables and PivotCharts**: summarising the data (10 PivotTables in total)
- **Slicers**: Warehouse, Stock Status and Category filters
- **Formulas:** `IF`, `MAX`, `TEXT`, `OFFSET`, `IFERROR`, `GETPIVOTDATA`
- **Named range:** `InventoryData`
- **VBA:** the `RefreshDashboard` macro and the Chotu assistant UserForm

---

## 4. Dataset Description

The `Inventory` sheet has **1,000 records** covering **January to December 2025**.

| Field | What it means |
|---|---|
| Date | Date of the record |
| Product | 13 products, e.g. Mixer Grinder, Bluetooth Speaker, Office Chair, WiFi Router |
| Category | 6 categories: Electronics, Furniture, Home Appliances, Office Supplies, Personal Care, Others |
| Warehouse | 4 locations: BLR Central, HSR Hub, MYS Hub, Whitefield Hub |
| Supplier | 4 suppliers: ABC Distributors, Greenline Trading, Metro Wholesale, Sunrise Traders |
| Quantity | Units currently in stock |
| Reorder Level | Minimum stock before reordering |
| Unit Price (₹) | Price per unit |
| Sales Qty | Units sold |

**Columns I calculated with formulas:** Stock Status, Purchase Value, Sales Value, Month, Inventory Value, Reorder Quantity, Above Reorder Quantity and Above Reorder Inventory Value.

**How Stock Status works:**
- Quantity is 0: **Out of Stock**
- Quantity is at or below the Reorder Level: **Low Stock**
- Anything else: **In Stock**

Out of the 1,000 records, 761 are In Stock, 234 are Low Stock and 5 are Out of Stock.

---

## 5. Key Features

### KPI Cards
Total Inventory Value, Total Quantity, Low Stock Count, Total Sales Value, Total Purchase Value and Average Unit Price. These update when you use the slicers.

### Slicers
Filter the whole dashboard by **Warehouse**, **Stock Status** and **Category**.

### Charts
- Monthly Sales vs Purchase Trend
- Inventory Value by Category
- Top 10 Products Above Reorder Level
- Inventory Turnover by Category
- Stock Status Breakdown
- Purchase Value by Supplier
- Stock Quantity by Warehouse

### Chotu Inventory Assistant (VBA)
A chat window built with an Excel UserForm. You type a question, press Send, and it answers from the workbook data. Some questions it understands:
- What is the total stock quantity?
- Which products are low in stock?
- Show out of stock products
- Show Refrigerator 250L
- Give me BLR Central stock report

> **Note:** Chotu works with VBA keyword matching and ready-made answers. It is **not** connected to any external AI service.

---

## 6. Workbook Structure

| Sheet | Purpose |
|---|---|
| `Dashboard` | The final dashboard: KPIs, charts, slicers and the Chotu button |
| `Pivot` | PivotTables and KPI calculations that feed the dashboard |
| `Inventory` | The raw data plus calculated columns |
| `Questions` | Test questions I used to check the assistant |
| `Sheet1` | Supporting PivotTables |

I kept the raw data, the pivot analysis and the dashboard on separate sheets so that changing one doesn't break the others.

---

## 7. How I Built It (Step by Step)

1. **Prepared the data.** I created the `Inventory` sheet with 1,000 rows and added calculated columns for Stock Status, Purchase Value, Sales Value, Month and Inventory Value. I named the data range `InventoryData`.
2. **Created PivotTables.** On the `Pivot` sheet I built the summaries for KPIs, monthly trend, category value, top products, warehouse stock and supplier purchases.
3. **Built the charts.** I made PivotCharts from those summaries and placed them on the `Dashboard`.
4. **Added slicers.** I connected the Warehouse, Stock Status and Category slicers so the dashboard filters together.
5. **Made the KPI cards dynamic.** I used `GETPIVOTDATA()` (wrapped in `IFERROR`) so the cards change with the slicers.
6. **Wrote the VBA.** I built the Chotu UserForm with a chat box, a question box, and Send and Close buttons, and added keyword-matching logic. I also wrote a macro to refresh the dashboard.
7. **Tested everything.** I compared the dashboard figures with the raw data under different filters and tried many questions on the assistant.

---

## 8. How to Use

1. Download the repository (green **Code** button, then **Download ZIP**) and extract it.
2. Open `BLINKIT_DASHBOARD_Project.xlsb` in **Microsoft Excel Desktop**.
3. Click **Enable Macros** if asked. Chotu needs macros, so a macro-free `.xlsx` copy won't work.
4. Go to the **Dashboard** sheet and use the slicers to filter the data.
5. Click the **Chotu** section, type a question and press **Send**.

---

## 9. Challenges I Faced & How I Solved Them

**1. Managing many PivotTables**
Some PivotTables got deleted while I was restructuring the dashboard, but the charts depended on them. I recreated the needed ones and kept them all on a separate `Pivot` sheet.

**2. Slicers not updating everything**
Picking a category (for example Electronics) didn't change every report. I fixed this by organising the PivotTables properly and checking each slicer's report connections.

**3. KPI cards not responding to slicers**
Total Inventory Value and Total Quantity stayed the same whatever I selected. The reason was that my formulas read directly from the `Inventory` sheet, which slicers don't filter. I switched to `GETPIVOTDATA()` so the cards read from slicer-connected PivotTables.

**4. `#REF!` error**
After a refresh, Total Inventory Value showed `#REF!`. I traced the broken references and replaced the old calculation with PivotTable-based references.

**5. KPI showing ₹0.0K**
After adding `GETPIVOTDATA()` the value showed zero. I had pointed it at the wrong PivotTable. It has to point to the one that contains the Inventory Value field.

**6. KPI values disappearing after refresh**
Some cards went blank or showed errors after refreshing. I made the references to the pivots more reliable and wrapped the formulas in `IFERROR`.

**7. VBA error: "Invalid inside procedure"**
I had placed `Option Explicit` inside a procedure. It must be at the very top of the module, before any procedure. I moved it and cleaned up the code.

**8. "Compile VBAProject" greyed out**
The VBA project was stuck in Break Mode. I reset the project to exit Break Mode, and compiling worked again.

**9. Chotu not understanding questions**
It missed questions like "What is the stock?" because my keywords were too narrow. I added more keyword variations so it handles different ways of asking.

**10. Building the chat window**
The UserForm needed a chat history box, an input box, and Send and Close buttons to work together. I wrote the code so it shows the question, generates the answer, clears the input and scrolls to the latest message.

**11. Keeping the dashboard from breaking**
Charts and KPIs depend on PivotTables, so deleting one could break things. Separating the data, pivots and dashboard into different sheets solved this.

**12. Checking the numbers**
I repeatedly compared dashboard values, pivot totals and Chotu's answers against the raw records under different filters to make sure they matched.

---

## 10. Learning Outcomes

- Building PivotTables, PivotCharts and slicer-driven dashboards
- Making KPI cards dynamic with `GETPIVOTDATA()`
- Using `IF`, `TEXT`, `MAX`, `OFFSET`, `IFERROR` and named ranges
- Fixing formula problems like `#REF!` and wrong references
- Writing VBA, including module structure, UserForms and event handling
- Debugging and testing an Excel application
- Organising a project and documenting it on GitHub

---

## 11. Conclusion

This project showed me how Excel can turn raw inventory records into something useful. The dashboard makes low-stock items easy to spot, shows how sales and purchases move over the year, and compares warehouses and categories at a glance. The Chotu assistant makes the data easier to reach, and fixing the errors along the way taught me more than the happy path did.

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

![Dashboard](screenshots/dashboard.png)
![Pivot Analysis](screenshots/pivot-analysis.png)
![Chotu Assistant](screenshots/chotu-assistant.png)

---

**Author:** [Your Name] | **GitHub:** [Your Repository Link]

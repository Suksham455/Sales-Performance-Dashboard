# Global Superstore 2016 — Sales Performance Analysis & Dashboard

An end-to-end exploratory data analysis and interactive **Sales Performance Dashboard** built in **Microsoft Excel** using the `global_superstore_2016.xlsx` dataset (`51,290` retail transactions across global markets).

> **Dashboard Preview:**
> ![Sales Performance Dashboard](screenshots/dashboard_preview.png)

---

## Project Overview

The goal of this project is to transform raw retail order data (`51,290` line items) into actionable business insights and an executive-ready interactive dashboard. The workbook is structured into analytical and presentation tabs:

- **`Orders`:** Primary transactional dataset (`51,290` rows) enhanced with Conditional Formatting to highlight the top 10 highest-value sales transactions.
- **`Returns` & `People`:** Supporting reference tables for returned orders and regional sales managers.
- **`Objectives`:** Core statistical summary, regional sales aggregations, and validation checks.
- **`Dashboard`:** Executive visual dashboard featuring 4 KPI cards, 4 PivotTable-driven charts, and interactive **Region** and **Category** slicers.

---

## Key Metrics & Statistical Findings

| Metric | Formula Used | Result | Business Insight |
| :--- | :--- | :--- | :--- |
| **Total Sales** | `=SUM(Orders!S2:S51291)` | **$12,642,501.91** | Gross revenue generated across all 51,290 order lines. |
| **Total Profit** | `=SUM(Orders!V2:V51291)` | **$1,467,457.29** | Net profit across the dataset, representing an **11.61%** overall profit margin. |
| **Total Orders** | `=COUNTA(Orders!B2:B51291)` | **51,290** | Total order line items analyzed across global territories. |
| **Mean Order Value** | `=AVERAGE(Orders!S2:S51291)` | **$246.49** | Arithmetic average revenue per order line. |
| **Median Order Value** | `=MEDIAN(Orders!S2:S51291)` | **$85.05** | Typical middle order size; 50% of all transactions are $\$85.05$ or less. |
| **Mode Order Value** | `=MODE.SNGL(Orders!S2:S51291)` | **$12.96** | Most frequently occurring single transaction amount. |

### Key Analytical Takeaways
1. **Right-Skewed Revenue Distribution:** The **Mean ($246.49)** is nearly $3\times$ higher than the **Median ($85.05)** because a small cluster of high-ticket enterprise purchases (such as `$22,638.48` videoconferencing units and `$17,499.95` copiers) pulls the overall average upward.
2. **Regional Performance Concentration:** **Western Europe** leads all global territories in total sales, followed by **Central America** and **Oceania**.
3. **Category Revenue vs. Profitability:** **Technology** leads both revenue and profit margins, whereas **Furniture** generates high gross sales volume (`$4M+`) with significantly tighter net profit due to discounting and shipping costs.
4. **Customer Segment Share:** **Consumer** accounts for the largest share of revenue (~50%), followed by **Corporate** (~30%) and **Home Office** (~20%).

---

## Dashboard Architecture & Features

### 1. Executive KPI Cards
- **Total Orders:** `51,290`
- **Total Sales:** `$12,642,501.91`
- **Total Profit:** `$1,467,457.29`
- **Average Order:** `$246.49`

### 2. Visualizations
- **Region-wise Total Sales (Horizontal Bar Chart):** Compares gross revenue across all global regions to identify top-performing markets.
- **Sales by Customer Segment (Pie Chart):** Displays revenue distribution across *Consumer*, *Corporate*, and *Home Office* segments.
- **Top 10 Sub-Categories by Sales (Column Chart):** Highlights the highest-revenue product lines, led by *Phones*, *Copiers*, *Chairs*, and *Bookcases*.
- **Sales & Profit by Categories (Clustered Column Chart):** Contrasts gross sales against net profit across *Furniture*, *Office Supplies*, and *Technology*.

### 3. Interactive Controls & Data Highlighting
- **Dynamic Slicers:** Connected **Region** and **Category** slicers allow instant filtering across dashboard visuals.
- **Conditional Formatting:** Applied a **Top 10 Values** highlight rule on `Orders!S2:S51291` to flag the highest-grossing individual transactions (`$22,638.48` down to `$8,749.95`).

---

## Repository Structure

```text
├── global_superstore_2016.xlsx      # Completed Excel workbook (Data, Objectives, PivotTables & Dashboard)
├── assets/
│   └── dashboard_preview.png        # High-resolution screenshot of the Dashboard tab
└── README.md                        # Project documentation and key findings
```

---

## How to Use This Workbook

1. Download `global_superstore_2016.xlsx` from this repository.
2. Open the file in **Microsoft Excel** (Desktop or Excel for the Web).
3. Navigate to the **`Dashboard`** tab.
4. Click buttons in the **Region** or **Category** slicers on the right side of the dashboard to filter the charts dynamically, or click the **Clear Filter** icon in the top-right corner of each slicer to reset to full totals.

---

## Tools & Excel Functions Used
- **Data Analysis & Formulas:** `SUM`, `AVERAGE`, `MEDIAN`, `MODE.SNGL`, `COUNTA`, `SUMIF`
- **Data Summarization:** PivotTables & PivotCharts
- **Interactivity & Formatting:** PivotTable Slicers, Report Connections, Conditional Formatting (Top 10 Rules), Custom KPI Cards

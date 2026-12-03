# 📊 Excel Data Analytics Projects

Hands-on Microsoft Excel projects completed as part of my **Advanced Data Analytics** course at **Future Vision Computers Institute**. Each project comes with the official step-by-step instruction sheet (PDF) and my completed workbook (XLSX).

![Excel](https://img.shields.io/badge/Tool-Microsoft%20Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Projects](https://img.shields.io/badge/Projects-3-blue?style=for-the-badge)
![Status](https://img.shields.io/badge/Status-Completed-success?style=for-the-badge)

---

## 📁 Repository Structure

```
excel-data-analytics-projects/
├── project-1-fernwood-art-center/
│   ├── Fernwood_Art_Center_Enrollment.xlsx
│   └── Instructions_Q1.pdf
├── project-2-sales-bonus-analysis/
│   ├── Sales_Bonus_Analysis.xlsx
│   └── Instructions_Q2.pdf
├── project-3-employee-evaluations/
│   ├── Employee_Evaluations.xlsx
│   └── Instructions_Q3.pdf
└── README.md
```

## 🗂️ Projects at a Glance

| # | Project | Main Skills | Key Functions / Features |
|---|---------|-------------|--------------------------|
| 1 | [Fernwood Art Center – Enrollment Totals](#-project-1-fernwood-art-center--enrollment-totals) | Formulas, formatting, page setup | `PRODUCT`, `SUM`, Accounting & Percent style, Merge & Center, footer, print setup |
| 2 | [Sales Bonus Analysis](#-project-2-sales-bonus-analysis) | Lookups, logic, named ranges, statistics | `SUM`, `VLOOKUP`, `IF`, `MEDIAN`, `AVERAGE`, `COUNTA`, `TODAY`, Named Ranges |
| 3 | [Employee Evaluations](#-project-3-employee-evaluations) | Data visualisation | `AVERAGE`, Sparklines, Clustered Bar Chart, Clustered Column Chart, Chart Sheet |

---

## 🎨 Project 1: Fernwood Art Center – Enrollment Totals

**Goal:** Calculate the session fee for members (after discount) and the total fees collected for each adult class in Session 2, then format the sheet professionally for printing.

**Files:** [`Fernwood_Art_Center_Enrollment.xlsx`](project-1-fernwood-art-center/Fernwood_Art_Center_Enrollment.xlsx) · [`Instructions_Q1.pdf`](project-1-fernwood-art-center/Instructions_Q1.pdf)

**Key formulas**

| Cell | Formula | Purpose |
|------|---------|---------|
| `E9` | `=PRODUCT(D9-(D9*C9))` | Member session fee after discount (copied down) |
| `H9` | `=SUM(D9*F9,E9*G9)` | Total fees = non-member fees + member fees (copied down) |

**What was done (16 steps in short)**
- Column width, centered and wrapped headers, merged & centered *Total Fees Collected*
- Updated a fee value and inserted a new row
- Percent style for discounts, Accounting style for fees
- Outside borders and a dark green fill with white font for the *Total Fees Collected* label
- Page setup: centered horizontally, landscape orientation, footer (*Future Vision Computers* on the left, today's date on the right)
- Print gridlines and headings, and a duplicate worksheet named **Copy**

**Result:** Total fees collected across the four classes = **10,005** (Black & White Photography is the highest at 3,920).

---

## 💰 Project 2: Sales Bonus Analysis

**Goal:** Analyse 2015 quarterly sales for 13 sales representatives, find each rep's region, decide who earns a bonus, and summarise the data.

**Files:** [`Sales_Bonus_Analysis.xlsx`](project-2-sales-bonus-analysis/Sales_Bonus_Analysis.xlsx) · [`Instructions_Q2.pdf`](project-2-sales-bonus-analysis/Instructions_Q2.pdf)

**Key formulas**

| Cell | Formula | Purpose |
|------|---------|---------|
| `B24:E24` | `=SUM(B11:B23)` | Total sales for each quarter |
| `F11` | `=SUM(B11:E11)` | Total yearly sales per rep |
| `H11` | `=VLOOKUP(G11,code,2)` | Looks up the region from the region-code table |
| `I11` | `=IF(F11>=sales_goal,"Bonus","NA")` | Bonus if the total meets or beats the goal |
| `B28` | `=MEDIAN(F11:F23)` | Median sales |
| `B29` | `=AVERAGE(F11:F23)` | Average sales amount |
| `B30` | `=COUNTA(A11:A23)` | Number of sales reps |
| `B3` | `=TODAY()` | Current date |

**Named ranges:** `sales_goal` → `B4` (250,000) and `code` → `E2:F6` (region table)

**Formatting:** Accounting format for quarterly values and totals, Comma Style for the data range.

**Results**

| Metric | Value |
|--------|-------|
| Median sales | 237,311 |
| Average sales | 229,830.69 |
| Number of sales reps | 13 |
| Reps eligible for bonus | 4 (Swathi, Larry, John, Greg) |

---

## 👥 Project 3: Employee Evaluations

**Goal:** Summarise the 2016 performance ratings of five employees across five categories and present them with sparklines and charts.

**Files:** [`Employee_Evaluations.xlsx`](project-3-employee-evaluations/Employee_Evaluations.xlsx) · [`Instructions_Q3.pdf`](project-3-employee-evaluations/Instructions_Q3.pdf)

**Key formulas**

| Cell | Formula | Purpose |
|------|---------|---------|
| `G4` | `=AVERAGE(B4:F4)` | Employee average (copied down) |
| `B9` | `=AVERAGE(B4:B8)` | Category average (copied across) |

**Visualisations**
- **Column sparklines** in `H4:H8` (Accent 1, Darker 50% style) showing the high point and a dark red low point
- **Clustered bar chart** (Style 12) titled *2016 Employee Evaluations by Category*, placed in `A12:G40`, with the value axis maximum set to 5.0
- **Clustered column chart** on its own chart sheet named **Overall Evaluations**: titled *Overall Evaluation Scores for 2016*, outside-end data labels, dark blue series and formatted axes

**Results**

| Insight | Value |
|---------|-------|
| Highest employee average | Belinda (4.7) |
| Lowest employee average | Denise (3.1) |
| Strongest category | Productivity (4.0) |
| Weakest category | Initiative (3.6) |
| Overall average | 3.82 |

---

## 🛠️ Skills Demonstrated

`Excel formulas` · `Cell references (relative / absolute)` · `Named ranges` · `Lookup functions` · `Logical functions` · `Statistical functions` · `Number formatting` · `Conditional bonus logic` · `Page setup & printing` · `Sparklines` · `Charts & chart sheets`

## ▶️ How to Use

1. Download or clone this repository.
2. Open any `.xlsx` file in **Microsoft Excel** (Excel 2016 or later recommended, since sparklines and chart styles are used).
3. Open the matching `Instructions` PDF to see the steps followed.

## 👩‍💻 Author

**Avani Vyas** · Data Analytics Student
`Excel` `SQL` `Power BI` `Python` `Pandas` `NumPy`

🔗 GitHub: [AvaniVyasSurat](https://github.com/AvaniVyasSurat)

---
⭐ If you found this helpful, please star the repo!

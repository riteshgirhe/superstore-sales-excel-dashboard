# Superstore Sales Analysis – Excel Dashboard

End-to-end Excel analytics project on the classic Superstore retail dataset (US, 2015–2018).
Cleaned 10,800 raw rows → interactive dashboard tracking **$2.30M sales** and **12.5% profit margin**.

> **Note:** Public sample dataset used for learning purposes, not a real company's data. Delivery targets on the Lookups sheet are my own assumptions.

![Dashboard Preview](Dashboard_Preview.png)

---

## Business Question
Where does the retail chain make and lose money — by product, region, customer segment, discount level, and shipping speed — and what should be fixed first?

---

## Key Insights

| Insight | Detail |
|---------|--------|
| Overall performance | $2,297,201 sales · $286,397 profit · 12.5% margin · 5,009 orders · 793 customers |
| Growth | Sales grew +51% from 2015 ($484K) to 2018 ($733K) |
| Strongest category | Technology – 17.4% margin |
| Weakest category | Furniture – only 2.5% margin despite $742K sales |
| Loss-making sub-categories | Tables (–$17.7K), Bookcases (–$3.5K), Supplies (–$1.2K) |
| Discount impact | Discounts >40% → every line loses money (–$99.6K total). No discount → 29.5% margin |
| Regional margins | West 14.9% · East 13.5% · South 11.9% · Central 7.9% |
| Returns | 5.9% of orders returned (296 / 5,009) |
| Pareto | Top 20% of customers generate ~48% of sales |

---

## Recommendations

1. **Cap discounts at 40%.** Every order line above this level loses money (–$99.6K in total).
2. **Review pricing on Tables, Bookcases and Supplies.** These sub-categories are loss-making.
3. **Investigate the Central region.** Its 7.9% margin is well below West (14.9%).
4. **Protect top customers.** The top 20% of customers drive about 48% of sales, so retention matters more than acquisition.

---

## Project Structure

| Sheet | Purpose |
|-------|---------|
| **Dashboard** | Interactive 16:9 dashboard – 6 KPI cards, 6 charts, Top-10 customers. Year & Region filters drive everything |
| **Pivot_Analysis** | 7 formula-driven summary tables (Category × Year, Region × Category, Segments, Sub-Categories, Discount bands, Shipping, Returns) |
| **Customer_Lookup** | Searchable customer tool + 793-customer profile table (SUMIFS, MINIFS, MAXIFS, RANK, VLOOKUP, INDEX/MATCH) |
| **Clean_Data** | Cleaned dataset as Excel Table (`tblSales`). Green headers = calculated columns |
| **Cleaning_Log** | Every data-quality issue found vs. fixed, with live formulas and full reconciliation |
| **Raw_Data** | Untouched original import (for audit) |
| **Returns / Lookups** | Reference tables + editable assumptions (blue cells) |
| **Dash_Data** | Backend calculations feeding the dashboard |

---

## Data Cleaning Summary

| Issue in raw file | Fix |
|-------------------|-----|
| Returns table appended below sales data (800 rows) | Moved to its own sheet, de-duplicated to 296 unique orders |
| 6 empty records | Removed |
| Order dates and numbers stored as text | Converted to real dates and numbers |
| 11 missing postal codes (all Burlington, VT) | Filled with 05401 |
| 438 postal codes missing leading zero | Restored to 5 digits |
| Reconciliation | Raw rows = returns + blanks + clean rows (10,800 = 800 + 6 + 9,994) |

---

## Tools & Excel Skills

**Tools:** Microsoft Excel (Tables, formulas, data validation, charts)

- **Data Cleaning**: Text-to-date/number conversion, TRIM, leading-zero restore, missing-value handling, blank/duplicate checks, returns table separation, full reconciliation
- **Formulas**: `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `MINIFS`/`MAXIFS`, `SUMPRODUCT`, `RANK`, `LARGE`, `IF`/`AND`/`IFERROR`, `YEAR`/`MONTH`/`TEXT`
- **Lookups**: Exact & approximate `VLOOKUP`, two-way `INDEX/MATCH`, dynamic customer search
- **Dashboard**: Data-validation drop-downs, dynamic KPIs, Top-N ranking with formulas, consistent colour system
- **Analysis**: Cross-tabs, share of total, YoY growth, margin analysis, discount-band impact

---

## How to Explore

1. Download and open `Superstore_Sales_Analysis_Excel_Project.xlsx` in Excel
2. Go to the **Dashboard** sheet
3. Click the yellow **Year** or **Region** cells (top-right) and choose a value — all KPIs and charts update instantly
4. Explore **Customer_Lookup** to search any customer
5. Review **Cleaning_Log** to see the full data-quality trail

> Tip: Want a native PivotTable?
> Select any cell in `Clean_Data` → Insert → PivotTable → use `tblSales`.

---

## Files Included

- `Superstore_Sales_Analysis_Excel_Project.xlsx` – Complete workbook
- `superstore_raw.csv` – Original downloaded data
- `superstore_cleaned.csv` – Cleaned data (matches Clean_Data sheet)
- `Dashboard_Preview.png` – Dashboard screenshot

---

## Dataset Source
Public Superstore sample dataset: [leonism/sample-superstore](https://github.com/leonism/sample-superstore)

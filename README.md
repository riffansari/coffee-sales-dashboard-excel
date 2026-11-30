# Coffee Sales Dashboard (Excel)

An interactive sales analytics dashboard built entirely in Microsoft Excel. It combines three related data tables (orders, customers, products) into a single analysis model and turns roughly four years of transactions into a self-service reporting tool for revenue, product, customer and market performance.

> **Dataset:** sample coffee-retail data covering **1,000 order lines**, **1,000 customers** and **48 products** (January 2019 – August 2022). All figures are in USD.

---

## 📊 Dashboard Preview

<img width="884" height="276" alt="Coffee Sales Dashboard" src="https://github.com/user-attachments/assets/30920064-12fa-4fd6-a9af-920da263fb68" />

The dashboard gives stakeholders a one-screen view of sales performance, with a date timeline and slicers to explore the data without touching the underlying tables.

| Component | Type | What it shows |
|---|---|---|
| **Total Sales Over Time** | Line chart | Monthly sales for each coffee type (Arabica, Excelsa, Liberica, Robusta) |
| **Sales by Country** | Horizontal bar chart | Total sales for the United States, Ireland and the United Kingdom |
| **Top 5 Customers** | Ranked bar chart | The five highest-spending customers |
| **Order Date Timeline** | Timeline filter | Narrow every chart to any date range |
| **Roast Type / Size / Loyalty Card** | Slicers | Segment the sales trend by roast, bag size and loyalty membership |

---

## 💼 Business Value

Retail teams often hold sales data in separate tables (transactions in one place, customer details in another, product pricing in a third), so answering even basic questions means manual lookups and one-off reports. This project shows how that problem can be solved with tools most businesses already have.

**What the dashboard delivers**

- **One connected data model.** Every order is automatically enriched with customer, country, loyalty status, coffee type, roast, size and price, so analysis is never based on hand-matched data.
- **Self-service reporting.** Managers can filter by date, roast, size or loyalty status in a click, instead of requesting a new report from an analyst each time.
- **Faster, more consistent decisions.** Everyone works from the same numbers, calculated the same way, from the same source.
- **Low barrier to adoption.** It runs in Excel, so there is no new software, licensing or training overhead for a small or mid-sized business.

**Decisions it can support**

| Business question | Dashboard view | Example decision |
|---|---|---|
| Is revenue growing, seasonal or volatile? | Total Sales Over Time + Timeline | Plan inventory purchasing and promotions around peak and slow months |
| Which coffee types and roasts drive revenue? | Sales trend + Roast slicer | Prioritise stock, shelf space and marketing for top performers |
| Which bag sizes matter most? | Size slicer | Adjust pricing, bundles and pack-size mix |
| Where do sales come from geographically? | Sales by Country | Decide where to focus marketing or whether to reduce reliance on one market |
| Who are the most valuable customers? | Top 5 Customers | Target key accounts with offers and retention efforts |
| Are loyalty-card members worth more? | Loyalty Card slicer | Evaluate and refine the loyalty programme |

### Sample insights from the data

These figures come straight from the workbook and can be reproduced with the dashboard's filters.

| Area | Finding |
|---|---|
| **Overall** | **$45,134** in total sales across 957 unique orders and 3,551 units sold, from 913 purchasing customers |
| **Geography** | The **United States generates 79.0%** of sales ($35.6K), followed by Ireland (14.8%) and the United Kingdom (6.2%), a clear market-concentration signal |
| **Coffee type** | Sales are fairly balanced: Excelsa 27.3%, Liberica 26.7%, Arabica 26.1%, with Robusta lowest at 20.0% |
| **Roast** | Light roast leads (38.5%), ahead of Medium (32.3%) and Dark (29.2%) |
| **Bag size** | **2.5 kg bags account for 52.7% of sales** while making up only about a quarter of order lines |
| **Loyalty** | Loyalty-card holders generate 46.3% of sales |
| **Customer concentration** | The top 5 customers spend between $278 and $317 each and together represent only about 3% of sales, so revenue does not depend on any single account |
| **Peak month** | February 2020 was the strongest month at roughly $1,798 |

> **Note:** 2022 data runs only through 19 August, so year-over-year comparisons involving 2022 should be treated as partial-year.

---

## 🧱 Data Model & Workflow

```mermaid
flowchart LR
    A["customers<br/>1,000 rows"] --> D
    B["products<br/>48 rows"] --> D
    C["orders<br/>1,000 rows"] --> D["Enriched OrdersTable<br/>XLOOKUP · INDEX-MATCH · IF"]
    D --> E["3 PivotTables"]
    E --> F["PivotCharts"]
    F --> G["Dashboard<br/>Slicers + Timeline"]
```

1. **Import & prepare** the raw CSV data into three worksheets (`orders`, `customers`, `products`), apply date and number formatting, and check for duplicates (none found in the orders data).
2. **Enrich the orders table** by pulling customer and product attributes in with lookup formulas, then calculate `Sales` for each line.
3. **Summarise** the enriched `OrdersTable` with three PivotTables. Because the PivotTables use the table as their source, they pick up new rows when refreshed.
4. **Visualise** the PivotTables as PivotCharts and assemble them into a formatted dashboard.
5. **Add interactivity** with an Order Date timeline and slicers.

### Worksheet guide

| Sheet | Purpose |
|---|---|
| `Dashboard` | Final interactive dashboard (charts, timeline and slicers) |
| `TotalSales` | PivotTable feeding the Total Sales Over Time chart |
| `Country Bar Chart` | PivotTable feeding the Sales by Country chart |
| `Top5Customers` | PivotTable feeding the Top 5 Customers chart |
| `orders` | Transaction data plus calculated columns (`OrdersTable`) |
| `customers` | Customer details: name, email, country, loyalty status |
| `products` | Product catalogue: coffee type, roast, size, unit price, profit |

---

## 🧮 Formula Highlights

The `orders` sheet brings the three tables together. Formulas below are shown as used in the workbook (row 2 example).

**Customer attributes with `XLOOKUP`** (customer name, country and loyalty status)

```excel
=XLOOKUP(C2, customers!$A$1:$A$1001, customers!$B$1:$B$1001, , 0)
```

**Product attributes with a header-driven two-way `INDEX-MATCH`**: one formula, copied across the coffee type, roast, size and unit price columns, finds both the right row (by Product ID) and the right column (by matching the header name).

```excel
=INDEX(products!$A$1:$G$49, MATCH($D2, products!$A$1:$A$49, 0), MATCH(J$1, products!$A$1:$G$1, 0))
```

**Blank-safe email lookup**: customers with no email on file would otherwise show `0`, so the lookup is wrapped in an `IF` to return an empty cell instead.

```excel
=IF(XLOOKUP(C2, customers!$A$1:$A$1001, customers!$C$1:$C$1001, , 0)=0, "", XLOOKUP(C2, customers!$A$1:$A$1001, customers!$C$1:$C$1001, , 0))
```

**Readable labels with nested `IF`** (turns codes like `Ara`/`Rob` and `L`/`M`/`D` into Arabica/Robusta and Light/Medium/Dark)

```excel
=IF(J2="Rob","Robusta",IF(J2="Exc","Excelsa",IF(J2="Ara","Arabica",IF(J2="Lib","Liberica",""))))
```

**Sales calculation**

```excel
=M2*E2        // Unit Price × Quantity
```

---

## 🛠️ Skills Demonstrated

| Category | Skills |
|---|---|
| **Data preparation** | Date and number formatting, duplicate checking, structured tables, PivotTable source management |
| **Formulas** | `XLOOKUP`, `INDEX-MATCH` (two-way lookup), nested `IF`, error-safe lookups, calculated columns |
| **Analysis** | PivotTables, trend analysis, geographic analysis, top-N customer analysis, segmentation by roast, size and loyalty status |
| **Dashboard design** | PivotCharts, timeline, slicers, layout, formatting and visual hierarchy |
| **Business communication** | Translating raw data into KPIs and decision-ready views |

---

## 🚀 Getting Started

1. Download **`Coffee Sales Portfolio Project.xlsx`** from this repository.
2. Open it in **Microsoft Excel 2021 or Microsoft 365** (the workbook uses `XLOOKUP`, which older versions do not support). The desktop app is recommended for full slicer and timeline support.
3. Enable editing, then go to the **Dashboard** sheet and use the timeline and slicers to explore the data.
4. To work from source data, open **`Coffee Sales Raw Data.xlsx`**. After changing data, use **Data → Refresh All** to update the PivotTables and charts.

> **Tip:** The timeline works across all three dashboard charts. The roast, size and loyalty slicers filter the Total Sales Over Time view.

---

## 📁 Repository Structure

```
coffee-sales-dashboard-excel/
├── Coffee Sales Portfolio Project.xlsx   # Final workbook: data model, PivotTables, dashboard
├── Coffee Sales Raw Data.xlsx            # Original unprocessed data
├── images/
│   └── dashboard-preview.png             # Dashboard screenshot used in this README
└── README.md
```

---

## 🔭 Potential Enhancements

- Add **KPI cards** (total sales, orders, average order value, customers) to the top of the dashboard.
- Surface the **Profit** field already present in the `products` sheet to analyse margin by coffee type, roast and size.
- Add **retention metrics** such as repeat-purchase rate, since most customers in the sample placed a single order.
- Rebuild the data pipeline with **Power Query** and the reporting layer in **Power BI** for larger datasets and scheduled refresh.

---

## 👤 Author

**Riffansari** · [GitHub](https://github.com/riffansari)

<!-- Add your LinkedIn or email here -->

*This project uses sample data for portfolio and learning purposes.*

# 📊 Sales & Revenue Dashboard — RevenueIQ

A fully interactive, browser-based sales analytics dashboard with no backend required.

---

## 🚀 Getting Started

### Option A — Open directly (simplest)
Just double-click `index.html` in your browser.  
> Note: file:// origin may block the fetch for sample_data.csv in some browsers. Use Option B if the table appears empty.

### Option B — Local dev server (recommended)
```bash
# Python 3
python -m http.server 8080

# Node.js (npx)
npx serve .

# Then open: http://localhost:8080
```

---

## 📁 Project Structure

```
sales-dashboard/
├── index.html          ← Main app
├── css/
│   └── style.css       ← All styles (dark theme, charts, table)
├── js/
│   └── app.js          ← Dashboard logic (parsing, charts, filters, table)
└── data/
    └── sample_data.csv ← 85-row sample dataset
```

---

## ✨ Features

### Data Import
- **CSV** — Upload any `.csv` file
- **Excel** — Upload `.xlsx` or `.xls` files (powered by SheetJS)
- **Sample data** — Click "Load Sample Data" to instantly populate
- **Export** — Download filtered view as CSV

### KPI Cards
| KPI | Description |
|-----|-------------|
| Total Revenue | Sum of Revenue for filtered records |
| Total Profit | Revenue − Cost |
| Units Sold | Total quantity across all orders |
| Total Orders | Row count (transactions) |
| Avg Order Value | Revenue ÷ Orders |
| Profit Margin | Profit ÷ Revenue × 100 |

### Charts (all reactive to filters)
- **Revenue & Profit Over Time** — Monthly line chart
- **Revenue by Category** — Doughnut chart
- **Revenue by Region** — Grouped bar chart (Revenue vs Profit)
- **Salesperson Performance** — Horizontal bar chart
- **Units Sold by Month** — Column bar chart
- **Top Products** — Animated horizontal bar ranking

### Filters & Slicers
- Date range (From / To)
- Region, Category, Salesperson dropdowns
- Full-text search (searches all columns)
- Reset all filters button

### Data Table
- Sortable columns (click header)
- Pagination (10 / 25 / 50 / 100 rows per page)
- Category badges with color-coding
- Profit & margin calculated per row

---

## 📋 CSV Format

Your CSV should have these columns (case-sensitive):

| Column | Type | Example |
|--------|------|---------|
| Date | YYYY-MM-DD | 2024-03-15 |
| Product | Text | Laptop Pro X |
| Category | Text | Electronics |
| Region | Text | North |
| Units | Number | 12 |
| Revenue | Number | 23988 |
| Cost | Number | 14400 |
| Salesperson | Text | Alice Johnson |

Extra columns are ignored. Missing columns fall back gracefully.

---

## 🛠 Tech Stack

| Library | Purpose |
|---------|---------|
| Chart.js 4 | All charts |
| SheetJS (xlsx) | Excel file parsing |
| Google Fonts | Syne + JetBrains Mono |
| Vanilla JS | No framework needed |

---

## 🎨 Design

Dark industrial theme with cyan/purple accent palette.  
Fully responsive — works on desktop, tablet, and mobile.

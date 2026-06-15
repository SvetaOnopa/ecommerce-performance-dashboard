# E-Commerce Performance Dashboard

A fully interactive, formula-driven Excel dashboard built from a six-table
e-commerce dataset (users, products, sessions, on-site interactions,
purchases, and reviews — about 132,000 rows total). Every KPI, chart, and
ranking is a live native Excel formula, with four dashboards, per-page
filter panels, and a Year/Quarter/Month trend view — no Power Query, pivot
tables, or VBA anywhere in the file.

**Workbook:** [`output/Ecommerce_Performance_Dashboard.xlsx`](output/Ecommerce_Performance_Dashboard.xlsx)

---

## 1. Project Overview

I built this as a portfolio piece to demonstrate end-to-end analyst work:
starting from raw, unaggregated transactional data, designing a data model
and KPI framework around realistic business questions, and delivering it
as a polished, interactive Excel dashboard that a non-technical stakeholder
could actually open and use — change a filter and watch every card, chart,
and table on the page update.

The workbook is generated entirely from Python (`src/build_dashboard.py`),
which reads the six source CSVs and writes a 19-sheet workbook with
`openpyxl`: styled Excel Tables, named ranges, dropdown filters,
conditional KPI cards, and 23 native Excel charts. Python/pandas is only
used to load the data and precompute a few static orderings (e.g. category
ranking by revenue) — every number you see in the workbook is calculated
live by Excel itself.

---

## 2. Business Problem

A mid-sized online retailer wants a single dashboard that answers four
questions its stakeholders keep asking, on repeat:

1. **How is the business performing overall** — revenue, orders,
   customers, conversion, and order economics — and how does that change
   year over year, quarter over quarter, or month over month?
2. **Who are our customers**, how loyal are they, and which segments
   (loyalty tier, age, country, device) actually drive value?
3. **Which products and categories make money**, which products get
   traffic but never convert, and how healthy is the
   view → cart → purchase funnel?
4. **What do customers think of what they bought** — ratings, sentiment,
   and which products are loved vs. at risk of returns or complaints?

Rather than a one-off report, the goal was something stakeholders can
self-serve from: pick a time period, a category, a country, a customer
segment, and get an answer immediately, without anyone running a new query.

---

## 3. Dashboard Objectives

- Turn ~132K raw rows across six CSVs into an executive-ready story that
  can be presented directly from the file.
- Make every dashboard filterable by **Period** (All Time / Year / Quarter
  / Month) plus 1–3 page-specific dimensions (category, country,
  subcategory, customer type, sentiment), with a consistent filter
  architecture behind all of them.
- Give every dashboard a **Trend View** toggle (Year/Quarter/Month) so the
  same trend chart can show 4 yearly bars, 14 quarterly points, or 41
  monthly points without changing the underlying data.
- Be explicit about scope: metrics that are lifetime classifications or
  sourced from the 100K-row interaction log are labeled **"(All-Time)"**
  rather than silently not responding to filters.
- Keep the whole thing 100% native Excel formulas, so it's auditable,
  editable, and portable — no add-ins, no external data connections.

---

## 4. Dataset Overview

| Source file | Rows | Grain | Key fields |
|---|---|---|---|
| `users.csv` | 10,000 | one row per customer | age, gender, country, signup_date, income_level, loyalty_tier, preferred_category |
| `products.csv` | 1,000 | one row per product | category, subcategory, brand, price, rating_avg, review_count, stock_quantity |
| `sessions.csv` | 19,315 | one row per browsing session | device_type, referrer_source, is_converted |
| `interactions.csv` | 100,000 | one row per on-site event | interaction_type (view / click / add_to_cart / add_to_wishlist / etc.), dwell_time_ms |
| `purchases.csv` | 1,737 | one row per order line item (1,440 distinct orders) | quantity, unit_price, total_amount, order_date |
| `reviews.csv` | 1,253 | one row per product review | rating (1-5), title, review_text, review_date |

`users.user_id` is the central key joining sessions, purchases, and
reviews; `products.product_id` joins interactions, purchases, and reviews;
`purchases.order_id` groups line items into orders. Full schema, computed
columns, and the entity-relationship model are in
[`docs/data_dictionary.md`](docs/data_dictionary.md).

---

## 5. Key KPIs

| KPI | Definition |
|---|---|
| **Period Filter** | Every dashboard's All Time / Year / Quarter / Month dropdown — drives every period-aware KPI, chart, and table on that page |
| **Trend View** | A Year / Quarter / Month selector that switches a dashboard's trend chart(s) between pre-built yearly, quarterly, and monthly tables, independent of the Period filter |
| **Total Revenue** | Sum of `total_amount` across matching order line items — filterable by Period, Category & Country (Subcategory too, on Product & Revenue) |
| **Total Orders** | Count of distinct `order_id`s matching the filter selection |
| **Paying Customers** | Count of distinct customers with ≥1 matching order |
| **Average Order Value (AOV)** | Total Revenue ÷ Total Orders |
| **Conversion Rate** | Converted sessions ÷ total sessions, filterable by Period & Country |
| **Repeat Purchase Rate** | % of paying customers with >1 lifetime order — always (All-Time) |
| **New vs. Returning** | "Returning" once a customer's lifetime order count exceeds 1 (All-Time classification); the Customer Type filter isolates one group |
| **Order Lines / Revenue per Order Line** | (Product & Revenue) line-item count and revenue per line item, for the selected filters |
| **View-to-Cart / Cart-to-Purchase / View-to-Purchase Rate** | Funnel conversion at each stage of product page → add-to-cart → purchase — (All-Time) |
| **Missed Opportunity** | Products with ≥15 page views but 0 units sold — (All-Time) |
| **Review Sentiment** | 1-2★ = Negative, 3★ = Neutral, 4-5★ = Positive |
| **Reviews per Order** | Count of reviews ÷ count of orders, filterable by Period |

Full definitions and formula logic for every KPI: [`docs/methodology.md`](docs/methodology.md).

---

## 6. Dashboard Pages

### Cover
Title page with headline all-time KPIs and clickable navigation to each
dashboard sheet.

### Executive Overview
Filter panel: **Period, Category, Country, Trend View**. Drives 6 primary
KPI cards (Total Revenue, Total Orders, Paying Customers, AOV, Conversion
Rate, Repeat Purchase Rate) and 6 secondary cards. Charts: Revenue & Orders
trend (switchable Year/Quarter/Month), Revenue by Category, a
Sessions/New Customers/Conversion Rate trend, Revenue by Country (Top 10),
and a 4-stage Conversion Funnel (Sessions → Product Views → Add to Cart →
Purchases, All-Time).

### Customer Analytics
Filter panel: **Period, Customer Type (All/New/Returning), Country, Trend
View**. Drives 6 primary KPI cards (Active Customers, Revenue, Orders,
AOV, Avg Revenue/Customer, plus the All-Time Repeat Purchase Rate) and 6
secondary cards. Charts: New vs. Returning customers (donut), Revenue by
Loyalty Tier, Revenue by Age Group, Customers by Country (Top 10), Purchase
Frequency Distribution (All-Time), Engagement & Conversion by Device, and a
Revenue Trend (New vs. Returning, stacked area, switchable). Plus a Top 10
Customers by Revenue table that re-ranks live as filters change.

### Product & Revenue
Filter panel: **Period, Category, Subcategory, Country, Trend View**.
Drives 6 primary KPI cards (Revenue, Units Sold, Order Lines, Revenue/Order
Line, Avg Selling Price, % of Total Revenue) and 6 secondary cards
(including All-Time Avg Rating). Charts: Revenue & Units Trend (switchable),
Top 10 Subcategories by Revenue, Top 10 Products by Revenue, Top 10
Most-Viewed Products (All-Time), Conversion Funnel Rates by Category
(All-Time), and Revenue vs. Units Sold by Category. Plus three tables: a
Category Deep-Dive, a Missed Opportunity list (high-traffic, zero-sale
products), and a Top 15 Products by Revenue table that re-ranks live.

### Reviews & Sentiment
Filter panel: **Period, Category, Sentiment, Trend View**. Drives 6 KPI
cards (Total Reviews, Average Rating, % Positive, % Negative, Reviews per
Order, Avg Review Length). Charts: Rating Distribution (1-5 stars),
Sentiment Breakdown (donut), Average Rating by Category, Avg Review Length
by Rating (All-Time), and a Review Volume & Average Rating Trend
(switchable). Plus Top 5 / Bottom 5 rated products tables (All-Time, min.
3 reviews).

### Data Dictionary
In-workbook reference: KPI definitions and calculation logic, the data
model and ER summary, the filter architecture (`Calc_Filters` and its 33
named ranges), the "(All-Time)" labeling convention, methodology and
assumptions, and the full source schema for all six CSVs.

---

## 7. Key Insights from the Data

*(All-time figures, January 2023 – May 2026)*

- **Revenue is heavily concentrated in Electronics** ($40.3K, ~31% of the
  $129,510.85 total revenue) — more than 2x the next category, Sports &
  Outdoors ($21.0K). The top 5 individual products — led by an "Apple
  Book4 Ultrabook" ($7.2K) and an "Apple Accessorie Stand" ($6.1K),
  followed by a "Wilson Book19 Fitness Equipment" ($5.9K), "Instant Pot
  Microfiber Kitchenware" ($5.2K), and "Wilson Fitness Equipment Pro"
  ($3.5K) — together account for ~22% of total revenue, suggesting a
  long-tail catalog of 1,000 SKUs where a small number of hero products
  carry the business.

- **Repeat purchasing is low (~11.3%)** — only 146 of 1,287 paying
  customers placed more than one order. Combined with an AOV of **$89.94**
  across **1,440 orders**, this points to a business that is still
  primarily acquisition-driven; a loyalty/retention program could be a
  high-leverage lever.

- **Conversion is ~7.5% of sessions (1,440 of 19,315)** and is essentially
  flat across devices (mobile 7.5%, desktop 7.4%, tablet 7.3%) — device
  type isn't a meaningful lever for conversion on its own, so optimization
  effort is likely better spent on funnel/UX or merchandising rather than
  device-specific experiences.

- **The view → purchase funnel leaks hard at the top**: of 50,463 product
  views, only 11,860 (23.5%) become an "add to cart," and of those only
  2,339 units are ultimately sold (19.7% cart→purchase / ~4.6%
  view→purchase overall). **104 of 1,000 products (10.4%) are a "missed
  opportunity"** — they attract real interest (≥15 views) but have never
  sold a single unit, making them the single most actionable list for a
  merchandising or pricing review.

- **Customer value skews toward 35-44 year-olds** ($49.9K of revenue, the
  largest age band) and toward "bronze" loyalty-tier customers ($99.5K,
  77% of revenue) — mostly because bronze is by far the largest tier
  (7,927 of 10,000 users). The higher tiers (silver/gold/platinum) are
  smaller in count but represent the more "developed" customer
  relationships worth protecting.

- **Geographically, the US dominates** ($44.7K, ~35% of revenue), followed
  by GB ($12.7K), CA ($8.9K), DE ($7.3K), and FR ($7.0K) — the top 5
  countries account for over 60% of total revenue.

- **Customer sentiment is solidly positive**: average rating **4.07 / 5**
  across 1,253 reviews, with 74.3% rated 4-5★ ("Positive") vs. 13.7% rated
  1-2★ ("Negative"). Electronics and Home & Kitchen are the highest-rated
  categories (~4.16-4.17 avg), while Clothing & Accessories is the lowest
  (3.96 avg) and the largest review volume (210 reviews) — a candidate for
  a closer look at sizing/fit or quality issues. Reviews-per-order is 0.87,
  and the average review is ~154 words, indicating an engaged reviewer
  base.

A short narrative version of these, plus headline numbers, is in
[`docs/project_summary.md`](docs/project_summary.md).

---

## 8. Technical Implementation

- **Python (pandas)** loads the six CSVs and precomputes static dimension
  orderings (category/country/subcategory ranked by all-time revenue, the
  month/quarter/year "trend spine," dropdown lists) — anything that should
  be a fixed order rather than a live formula.
- **openpyxl** generates the entire 19-sheet workbook: styled Excel
  Tables, 60 named ranges, Data Validation dropdowns, per-dashboard filter
  panels, conditional KPI cards, and 23 native Excel charts (bar, line,
  combo, doughnut, stacked area).
- **A custom filter architecture** (`Calc_Filters` sheet + `EX_*`/`CA_*`/
  `PR_*`/`RV_*` named ranges) classifies each dashboard's Period dropdown
  into Year/Quarter/Month and feeds a shared `SUMPRODUCT`-based match
  pattern used by every period-aware KPI.
- **A Year/Quarter/Month trend system** (`build_trend_block`) builds
  yearly/quarterly/monthly source tables plus one "active" table per
  dashboard that switches with the Trend View dropdown — used by all 9
  trend charts across the 4 dashboards.
- **100% native Excel formulas** — `XLOOKUP`, `SUMIFS`/`COUNTIFS`/
  `AVERAGEIFS`, `RANK`, `FILTER`/`SORT`/`UNIQUE` dynamic arrays,
  `SUMPRODUCT`, `INDEX`/`MATCH`. Open the file in Excel (365/2021+) and
  everything recalculates live.
- **Three post-save XML patches** fix gaps in how openpyxl serializes
  newer Excel functions and chart elements (`_xlfn.`/`_xlfn._xlws.`
  prefixes on ~52K formulas, `sourceLinked="0"` on chart data-label
  formats, and `<strRef>` vs `<numRef>` on chart category axes).
- **Two validation scripts** (`src/verify_workbook.py`,
  `src/verify_formulas.py`) check structural integrity (table/column/
  named-range/sheet references) and formula-pattern correctness on every
  rebuild.

Full write-up of the architecture, filter system, and build pipeline:
[`docs/architecture.md`](docs/architecture.md).

---

## 9. Dashboard Screenshots

### Executive Overview
![Executive Overview dashboard](screenshots/executive-overview.png)

### Customer Analytics
![Customer Analytics dashboard](screenshots/customer-analytics.png)

### Product & Revenue
![Product & Revenue dashboard](screenshots/product-revenue.png)

### Reviews & Sentiment
![Reviews & Sentiment dashboard](screenshots/reviews-sentiment.png)

---

## 10. Skills Demonstrated

- **Business analysis** — translating open-ended stakeholder questions
  ("how are we doing?", "who are our best customers?") into a concrete KPI
  framework, with explicit scope decisions (the "(All-Time)" convention)
  documented rather than left implicit.
- **Data modeling** — building an order-grain fact table and a
  customer-grain summary table from line-item data, with derived columns
  (sentiment, age groups, repeat-purchase sequencing, period classification)
  computed entirely with formulas.
- **Advanced Excel formula design** — `XLOOKUP`, `SUMPRODUCT`-based
  multi-dimensional filtering, `RANK` with tiebreaking, dynamic arrays
  (`FILTER`/`SORT`/`UNIQUE`), and a reusable Year/Quarter/Month trend
  pattern.
- **Dashboard / BI design** — consistent filter panels, KPI cards, chart
  styling, and a fixed-order layout for category/country breakdowns so
  filtering changes values without reshuffling the visual layout.
- **Programmatic spreadsheet generation** — a ~3,600-line Python build
  script using `openpyxl`, including post-processing the saved `.xlsx`'s
  XML to work around library limitations.
- **Debugging at the file-format level** — diagnosing and fixing issues
  that only manifest after Excel opens the file (formula rewriting,
  `#NAME?` errors from missing function prefixes, locale-dependent date
  formatting bugs in both cell and chart rendering).
- **Documentation** — a full data dictionary, methodology doc, and
  architecture doc, written so someone else (or future me) could pick up
  and extend this without reverse-engineering the formulas.

---

## 11. Portfolio Positioning

This project is meant to demonstrate the full range of what a Data Analyst
role actually involves — not just "I can make a chart," but: can you take
a messy multi-table dataset, design a sensible data model and KPI
framework around real business questions, build something genuinely
interactive without specialized BI tooling, document your design decisions
and their trade-offs, and communicate the findings clearly?

If you're a **hiring manager or recruiter**, the fastest path through this
repo is: the screenshots above, then `docs/project_summary.md` for the
headline findings, then `docs/interview_talking_points.md` for how I'd
talk through the technical decisions.

If you're evaluating this as a **freelance work sample**, the workbook
itself (`output/Ecommerce_Performance_Dashboard.xlsx`) is the deliverable
a client would receive — open it, try the filters, and the
`docs/methodology.md` and `docs/data_dictionary.md` are the kind of
handoff documentation I'd provide alongside it.

---

## Project Structure

```
.
├── README.md
├── LICENSE
├── data/                    six source CSVs (users, products, sessions,
│                            interactions, purchases, reviews)
├── src/
│   ├── build_dashboard.py   generates the workbook end-to-end
│   ├── verify_workbook.py   structural validator (tables, named ranges,
│   │                         cross-sheet references)
│   └── verify_formulas.py   formula-pattern sanity checks
├── output/
│   └── Ecommerce_Performance_Dashboard.xlsx
├── screenshots/             dashboard screenshots (used above)
└── docs/
    ├── data_dictionary.md
    ├── methodology.md
    ├── architecture.md
    ├── project_summary.md
    └── interview_talking_points.md
```

## How to Run

```bash
pip install pandas openpyxl
python3 src/build_dashboard.py     # regenerates output/Ecommerce_Performance_Dashboard.xlsx
python3 src/verify_workbook.py     # structural validation
```

## How to Open the Dashboard

1. Open `output/Ecommerce_Performance_Dashboard.xlsx` in Excel (365 or
   2021+ recommended for dynamic array support).
2. Start on the **Cover** sheet and use the navigation links to jump to
   any dashboard.
3. Try each dashboard's **filter panel** — e.g. on Executive Overview, set
   **Period** to `2025` or `Mar-2025` and watch every KPI card, chart, and
   table update; switch **Trend View** between Year/Quarter/Month to change
   the trend chart granularity. Product & Revenue adds Category/Subcategory
   filters, Customer Analytics adds a Customer Type filter, and Reviews &
   Sentiment adds a Sentiment filter — each panel's note explains exactly
   which metrics respond to which filters, and which are intentionally
   `(All-Time)`.
4. Refer to the **Data Dictionary** sheet (or `docs/data_dictionary.md`)
   for KPI definitions and the data model.

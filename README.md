# E-Commerce Performance Dashboard

A fully interactive, formula-driven Excel dashboard built from a six-table
e-commerce dataset (users, products, sessions, interactions, purchases,
reviews). Designed as a portfolio piece for a Data Analyst role: every KPI,
chart, and ranking recalculates live in Excel from the raw data — no Power
Query, pivot tables, or VBA.

**File:** `output/Ecommerce_Performance_Dashboard.xlsx`

---

## 1. Business Problem

A mid-sized online retailer wants a single executive dashboard that answers
four recurring stakeholder questions:

1. **How is the business performing overall** — revenue, orders, customers,
   conversion, and order economics — and how does that vary by year,
   quarter, or month?
2. **Who are our customers**, how loyal are they, and which segments
   (loyalty tier, age, country, device) drive the most value?
3. **Which products and categories actually make money**, which products get
   traffic but never convert (a "missed opportunity" list for merchandising),
   and how healthy is the view → cart → purchase funnel?
4. **What do customers think of what they bought** — ratings, sentiment, and
   which products are loved vs. at risk of returns/complaints?

The workbook turns ~132K raw rows across six CSVs into an executive-ready
story that a non-technical stakeholder can open, filter, and present from
directly — drilling into any time period (year/quarter/month) and any
category, country, customer segment, or sentiment without touching a formula.

---

## 2. The Data

| Source file | Rows | Grain | Key fields |
|---|---|---|---|
| `users.csv` | 10,000 | one row per customer | age, gender, country, signup_date, income_level, loyalty_tier, preferred_category |
| `products.csv` | 1,000 | one row per product | category, subcategory, brand, price, rating_avg, review_count, stock_quantity |
| `sessions.csv` | 19,315 | one row per browsing session | device_type, referrer_source, is_converted |
| `interactions.csv` | 100,000 | one row per on-site event | interaction_type (view / click / add_to_cart / add_to_wishlist / etc.), dwell_time_ms |
| `purchases.csv` | 1,737 | one row per order line item (1,440 distinct orders) | quantity, unit_price, total_amount, order_date |
| `reviews.csv` | 1,253 | one row per product review | rating (1-5), title, review_text, review_date |

`users.user_id` is the central key joining sessions, purchases, and reviews;
`products.product_id` joins interactions, purchases, and reviews;
`purchases.order_id` groups line items into orders. Full schema and an
entity-relationship summary are documented in the **Data Dictionary** sheet.

---

## 3. Workbook Structure

The workbook has **19 sheets** organized in three layers:

| Layer | Sheets | Purpose |
|---|---|---|
| **Data** | `Data_Products`, `Data_Users`, `Data_Sessions`, `Data_Purchases`, `Data_Reviews`, `Data_Interactions` | Raw records loaded as native Excel Tables, plus formula-driven helper columns (e.g., `order_seq`, `order_quarter`, `is_repeat`, `sentiment`, `revenue_rank`, `age_group`) computed entirely with Excel formulas |
| **Calc** | `Calc_Orders`, `Calc_Customers`, `Calc_Executive`, `Calc_Products`, `Calc_Reviews`, `Calc_Filters` | Aggregation/staging sheets — SUMPRODUCT / SUMIFS / COUNTIFS / AVERAGEIFS / RANK / dynamic arrays (FILTER, SORT, UNIQUE) build every summary table, Top-N ranking, and Year/Quarter/Month trend table the dashboards consume. `Calc_Filters` re-exposes each dashboard's filter-panel cells as named ranges and classifies the Period selection into PeriodType/Year/Quarter/Month for every period-aware formula |
| **Presentation** | `Cover`, `Executive Overview`, `Customer Analytics`, `Product & Revenue`, `Reviews & Sentiment`, `Data Dictionary` | The dashboard itself |

### Navigation

- **Cover** — title, headline all-time KPIs, and clickable links (`HYPERLINK`)
  to each dashboard sheet. Start here.

- **Executive Overview** — a filter panel (**Period** — All Time / Year /
  Quarter / Month, **Category**, **Country**, and a **Trend View** selector)
  drives 6 primary KPI cards (Total Revenue, Total Orders, Paying Customers,
  AOV, Conversion Rate, Repeat Purchase Rate) and 6 secondary cards (Units
  Sold, Items/Order, plus four All-Time catalog metrics). 5 charts: a
  Revenue & Orders trend (switchable Year/Quarter/Month), Revenue by Category,
  a Sessions/New Customers/Conversion Rate trend, Revenue by Country (Top 10),
  and a 4-stage Conversion Funnel (Sessions → Product Views → Add to Cart →
  Purchases, All-Time).

- **Customer Analytics** — a filter panel (**Period**, **Customer Type** —
  All/New/Returning, **Country**, **Trend View**) drives 6 primary KPI cards
  (Active Customers, Revenue, Orders, AOV, Avg Revenue/Customer — all
  Period-aware — plus the All-Time Repeat Purchase Rate) and 6 All-Time
  secondary cards. 7 charts: New vs. Returning customers (donut), Revenue by
  Loyalty Tier, Revenue by Age Group, Customers by Country (Top 10), Purchase
  Frequency Distribution (All-Time), Engagement & Conversion by Device, and a
  Revenue Trend (New vs. Returning, stacked area, switchable Year/Quarter/
  Month). Plus a Top 10 Customers by Revenue table that re-ranks live as the
  filters change.

- **Product & Revenue** — a filter panel (**Period**, **Category**,
  **Subcategory**, **Country**, **Trend View**) drives 6 primary KPI cards
  (Revenue, Units Sold, Order Lines, Revenue/Order Line, Avg Selling Price,
  and % of Total Revenue — all for the selected Period) and 6 secondary cards
  (Products in Selection plus five All-Time catalog/engagement metrics,
  including Avg Rating). 6 charts: a Revenue & Units Trend (switchable Year/
  Quarter/Month), Top 10 Subcategories by Revenue, Top 10 Products by Revenue,
  Top 10 Most-Viewed Products (All-Time), Conversion Funnel Rates by Category
  (All-Time), and Revenue vs. Units Sold by Category. Plus three tables: a
  Category Deep-Dive (Top 10 products in the current selection), a Missed
  Opportunity list (high-traffic, zero-sale products, All-Time), and a Top 15
  Products by Revenue table that re-ranks live.

- **Reviews & Sentiment** — a filter panel (**Period**, **Category**,
  **Sentiment**, **Trend View**) drives 6 KPI cards (Total Reviews, Average
  Rating, % Positive, % Negative, Reviews per Order, Avg Review Length). 5
  charts: Rating Distribution (1-5 stars), Sentiment Breakdown (donut),
  Average Rating by Category, Avg Review Length by Rating (All-Time), and a
  Review Volume & Average Rating Trend (switchable Year/Quarter/Month). Plus
  Top 5 / Bottom 5 rated products tables (All-Time, min. 3 reviews).

- **Data Dictionary** — KPI definitions and calculation logic (including the
  Period filter and Trend View mechanics), the data model and ER summary, the
  filter architecture (`Calc_Filters` and its 33 named ranges), the
  "(All-Time)" labeling convention, methodology/assumptions, and the full
  source schema for all six CSVs.

All charts, KPI cards, and tables are formulas referencing the `Calc_*`
sheets — changing any filter dropdown, or editing a value on a `Data_*`
sheet, recalculates the entire workbook live.

---

## 4. Key KPIs

| KPI | Definition |
|---|---|
| **Period Filter** | Every dashboard's "All Time / Year / Quarter / Month" dropdown — drives every period-aware KPI, chart, and table on that page |
| **Trend View** | A Year / Quarter / Month selector that switches a dashboard's trend chart(s) between pre-built yearly, quarterly, and monthly tables, independent of the Period filter (trends always span the full date range) |
| **Total Revenue** | Sum of `total_amount` across matching order line items — filterable by Period, Category & Country (Subcategory too, on Product & Revenue) |
| **Total Orders** | Count of distinct `order_id`s matching the filter selection |
| **Paying Customers** | Count of distinct customers with ≥1 matching order |
| **Average Order Value (AOV)** | Total Revenue ÷ Total Orders |
| **Conversion Rate** | Converted sessions ÷ total sessions, filterable by Period & Country (Category doesn't apply to session-level data) |
| **Repeat Purchase Rate** | % of paying customers with >1 lifetime order — always (All-Time), independent of the Period filter |
| **New vs. Returning** | "Returning" once a customer's lifetime order count exceeds 1 (All-Time classification); the Customer Type filter isolates one group within any Period/Country selection |
| **Order Lines / Revenue per Order Line** | (Product & Revenue) count of purchase line items, and revenue per line item, for the selected Period/Category/Subcategory/Country |
| **View-to-Cart / Cart-to-Purchase / View-to-Purchase Rate** | Funnel conversion at each stage of the product page → add-to-cart → purchase journey — (All-Time), sourced from the 100K-row interaction log |
| **Missed Opportunity** | Products with ≥15 page views but 0 units sold — (All-Time) |
| **Review Sentiment** | 1-2★ = Negative, 3★ = Neutral, 4-5★ = Positive; the Sentiment filter isolates one class |
| **Reviews per Order** | Count of reviews ÷ count of orders, filterable by Period |

Full definitions, formula logic, and the dashboard location of each KPI are
in the **Data Dictionary** sheet (Section 1).

---

## 5. Key Insights from the Data

*(All-time figures, 2023-01 through 2026-05)*

- **Revenue is heavily concentrated in Electronics** ($40.3K, ~31% of the
  $129,510.85 total revenue) — more than 2x the next category, Sports &
  Outdoors ($21.0K). The top 5 individual products — led by an "Apple Book4
  Ultrabook" ($7.2K) and an "Apple Accessorie Stand" ($6.1K), followed by a
  "Wilson Book19 Fitness Equipment" ($5.9K), "Instant Pot Microfiber
  Kitchenware" ($5.2K), and "Wilson Fitness Equipment Pro" ($3.5K) — together
  account for ~22% of total revenue, suggesting a long-tail catalog of 1,000
  SKUs where a small number of hero products carry the business.

- **Repeat purchasing is low (~11.3%)** — only 146 of 1,287 paying customers
  placed more than one order. Combined with an AOV of **$89.94** across
  **1,440 orders**, this points to a business that is still primarily
  acquisition-driven; a loyalty/retention program could be a high-leverage
  lever.

- **Conversion is ~7.5% of sessions (1,440 of 19,315)** and is essentially
  flat across devices (mobile 7.5%, desktop 7.4%, tablet 7.3%) — device type
  is not a meaningful lever for conversion on its own, so optimization
  efforts are likely better spent on funnel/UX or merchandising rather than
  device-specific experiences.

- **The view → purchase funnel leaks hard at the top**: of 50,463 product
  views, only 11,860 (23.5%) become an "add to cart," and of those only
  2,339 units are ultimately sold (19.7% cart→purchase / ~4.6%
  view→purchase overall). **104 of 1,000 products (10.4%) are a "missed
  opportunity"** — they attract real interest (≥15 views) but have never
  sold a single unit, making them the single most actionable list for a
  merchandising/pricing review.

- **Customer value skews toward 35-44 year-olds** ($49.9K of revenue, the
  largest age band) and toward "bronze" loyalty-tier customers ($99.5K, 77%
  of revenue) — simply because bronze is by far the largest tier (7,927 of
  10,000 users). Higher tiers (silver/gold/platinum) are smaller in count
  but represent the more "developed" customer relationships worth
  protecting.

- **Geographically, the US dominates** ($44.7K, ~35% of revenue), followed
  by GB ($12.7K), CA ($8.9K), DE ($7.3K), and FR ($7.0K) — the top 5
  countries account for over 60% of total revenue.

- **Customer sentiment is solidly positive**: average rating **4.07 / 5**
  across 1,253 reviews, with 74.3% rated 4-5★ ("Positive") vs. 13.7% rated
  1-2★ ("Negative"). Electronics and Home & Kitchen are the highest-rated
  categories (~4.16-4.17 avg), while Clothing & Accessories is the lowest
  (3.96 avg) and the largest review volume (210 reviews) — a candidate for
  a closer look at sizing/fit or quality issues. Reviews-per-order is 0.87,
  and the average review is ~154 words, indicating an engaged reviewer base.

---

## 6. Methodology & Assumptions

- **As-of date**: 2026-06-01 (used for "days since" / recency calculations).
- **Order grain**: 1,737 purchase line items roll up to 1,440 distinct
  orders (`order_id`); revenue and AOV are computed at the order level.
- **New vs. Returning**: an all-time, not period-dependent, classification
  based on lifetime order count (`order_seq` helper column). The Customer
  Type filter (Customer Analytics) isolates New or Returning customers
  within any Period/Country selection.
- **Currency**: all monetary values are treated as USD, formatted `$#,##0`.
- **Sentiment thresholds**: 1-2★ = Negative, 3★ = Neutral, 4-5★ = Positive.
- **Conversion**: `is_converted` flag on the Sessions table; funnel
  conversion rates use `interactions` (view, add_to_cart) joined to
  `purchases` (units_sold) by `product_id`.
- **Missed Opportunity threshold**: ≥15 product-page views AND 0 units sold
  (104 of 573 products with zero sales qualify).
- **Top/Bottom Rated threshold**: minimum 3 reviews, to avoid small-sample
  noise (93 of 1,000 products meet this bar).
- **Interactivity**: each of the four dashboards has its own filter panel —
  a **Period** dropdown (All Time / Year / Quarter / Month), 1-3 dimension
  filters (Category, Subcategory, Country, Customer Type, or Sentiment,
  depending on the page), and a **Trend View** selector (Year/Quarter/Month)
  for that page's trend chart(s). All are plain Data-Validation dropdowns;
  each is re-exposed as a named range on the `Calc_Filters` sheet (33 named
  ranges in total — `EX_*`, `CA_*`, `PR_*`, `RV_*`), which also classifies
  the Period selection into PeriodType/Year/Quarter/Month for every
  period-aware `SUMPRODUCT` formula. No macros, Power Query, or pivot tables
  anywhere in the workbook.
- **"(All-Time)" labeling**: not every metric is filter-reactive. Repeat
  Purchase Rate, the Purchase Frequency Distribution, Review Length by
  Rating, and the Top/Bottom Rated Products tables are lifetime or
  distributional views; View-to-Cart, Cart-to-Purchase, View-to-Purchase,
  Missed Opportunity, and the Top-Viewed-Products table are sourced from the
  100,000-row interaction log and are not re-aggregated per filter for
  performance reasons. These are clearly marked `(All-Time)` in their labels
  and subtitles and intentionally do not respond to the Period or dimension
  filters.

See the **Data Dictionary** sheet for the full KPI catalog, ER diagram, and
source-column reference for all six CSVs.

---

## 7. Tools Used

- **Python (pandas)** for exploratory data analysis and to drive the build
  script.
- **openpyxl** to programmatically generate the entire workbook: styled
  Excel Tables, named ranges, Data Validation dropdowns, per-dashboard
  filter panels, conditional KPI cards, and 23 native Excel charts (bar,
  line, combo, doughnut, stacked area).
- **100% native Excel formulas** (XLOOKUP, SUMIFS/COUNTIFS/AVERAGEIFS,
  RANK, FILTER/SORT/UNIQUE dynamic arrays, SUMPRODUCT, INDEX/MATCH) — open
  the file in Excel (365/2021+) and everything recalculates live.

---

## 8. How to Open

1. Open `output/Ecommerce_Performance_Dashboard.xlsx` in Excel (365 or 2021+
   recommended for dynamic array support).
2. Start on the **Cover** sheet and use the navigation links to jump to any
   dashboard.
3. Try each dashboard's **filter panel** — e.g. on Executive Overview, set
   **Period** to `2025` or `Mar-2025` and watch every KPI card, chart, and
   table update; switch **Trend View** between Year/Quarter/Month to change
   the trend chart granularity. Product & Revenue adds Category/Subcategory
   filters, Customer Analytics adds a Customer Type filter, and Reviews &
   Sentiment adds a Sentiment filter — each panel's note explains exactly
   which metrics respond to which filters, and which are intentionally
   `(All-Time)`.
4. Refer to the **Data Dictionary** sheet for KPI definitions and the data
   model.

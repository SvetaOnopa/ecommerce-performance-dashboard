# Data Dictionary

This document describes every source field used to build the dashboard,
plus every column that gets added along the way as Excel formulas. It's a
companion to the **Data Dictionary** sheet inside the workbook itself —
think of this as the long-form version you'd read before opening Excel,
and the in-sheet version as the quick reference while you're working in it.

The dataset is synthetic (generated to look like a realistic mid-sized
online retailer), but the schema and the relationships between tables are
modeled the way a real e-commerce analytics stack would look: a users
table, a product catalog, a browsing/session log, a raw interaction log,
order line items, and product reviews.

---

## 1. Source tables (raw CSVs)

### `users.csv` — 10,000 rows, one row per customer

| Column | Type | Description |
|---|---|---|
| `user_id` | text | Primary key. Format `U00001`–`U10000`. |
| `age` | integer | Customer age in years. |
| `gender` | text | Self-reported gender. |
| `country` | text | Two-letter country code (20 distinct countries). |
| `city` | text | City name. |
| `signup_date` | date | Date the account was created. |
| `income_level` | text | `low` / `medium` / `high` / `very_high`. |
| `preferred_category` | text | Self-declared favorite product category. |
| `loyalty_tier` | text | `Bronze` / `Silver` / `Gold` / `Platinum`. |

### `products.csv` — 1,000 rows, one row per product

| Column | Type | Description |
|---|---|---|
| `product_id` | text | Primary key. Format `P0001`–`P1000`. |
| `product_name` | text | Display name. |
| `product_description` | text | Long-form description (dropped before loading — not used by any KPI or chart). |
| `category` | text | Top-level category (10 categories). |
| `subcategory` | text | Subcategory (53 distinct values). |
| `brand` | text | Brand name. |
| `price` | currency | List price (USD). |
| `rating_avg` | decimal | Pre-computed average rating from the source data (not used directly — the workbook recomputes `avg_review_rating` from `reviews.csv` so it always matches what's on screen). |
| `review_count` | integer | Pre-computed review count from the source data (same note as above). |
| `stock_quantity` | integer | Units currently in stock. |
| `date_added` | date | Date the product was added to the catalog. |

### `sessions.csv` — 19,315 rows, one row per browsing session

| Column | Type | Description |
|---|---|---|
| `session_id` | text | Primary key. |
| `user_id` | text | Foreign key → `users.user_id`. |
| `start_time` | datetime | When the session started. |
| `device_type` | text | `mobile` / `desktop` / `tablet`. |
| `referrer_source` | text | Traffic source (organic, paid, email, social, direct, etc.). |
| `is_converted` | boolean | `TRUE` if the session resulted in at least one purchase. |

### `interactions.csv` — 100,000 rows, one row per on-site event

| Column | Type | Description |
|---|---|---|
| `interaction_id` | text | Primary key. |
| `user_id` | text | Foreign key → `users.user_id`. |
| `product_id` | text | Foreign key → `products.product_id`. |
| `session_id` | text | Foreign key → `sessions.session_id`. |
| `interaction_type` | text | `view`, `click`, `add_to_cart`, `add_to_wishlist`, etc. |
| `timestamp` | datetime | When the event happened. |
| `dwell_time_ms` | integer | Time spent on the product page, in milliseconds. |

This is the largest table and the only one **not** extended with formula
columns — at 100K rows, adding live formulas to every cell would make the
workbook noticeably slower to open and recalculate, for KPIs that are
already covered by the smaller, pre-aggregated `products.csv`-derived
metrics (views, add-to-cart counts). It's kept as a clean Excel Table so
it's still fully usable for ad-hoc `COUNTIFS`/PivotTable analysis if needed.

### `purchases.csv` — 1,737 rows, one row per order line item

| Column | Type | Description |
|---|---|---|
| `purchase_id` | text | Primary key (line-item level). |
| `order_id` | text | Groups line items into orders — 1,440 distinct orders. |
| `user_id` | text | Foreign key → `users.user_id`. |
| `product_id` | text | Foreign key → `products.product_id`. |
| `session_id` | text | Foreign key → `sessions.session_id`. |
| `interaction_id` | text | Foreign key → `interactions.interaction_id`. |
| `quantity` | integer | Units of this product in this line item. |
| `unit_price` | currency | Price per unit at time of purchase. |
| `total_amount` | currency | `quantity * unit_price` for this line item. |
| `order_date` | datetime | Timestamp of the order. |

This is the financial core of the workbook — every revenue, AOV, units,
and order-count figure traces back to `total_amount` and `order_id` here.

### `reviews.csv` — 1,253 rows, one row per product review

| Column | Type | Description |
|---|---|---|
| `review_id` | text | Primary key. |
| `user_id` | text | Foreign key → `users.user_id`. |
| `product_id` | text | Foreign key → `products.product_id`. |
| `purchase_id` | text | Foreign key → `purchases.purchase_id` (the order being reviewed). |
| `rating` | integer | 1–5 stars. |
| `title` | text | Review headline. |
| `review_text` | text | Full review body. |
| `review_date` | date | When the review was posted. |

---

## 2. Computed columns (added as Excel formulas)

Every table below is a **native Excel Table** with the original columns
from the CSV plus extra columns appended on the right, each one a live
formula referencing other tables. Nothing here is a "snapshot" — open the
workbook, edit a row in `Data_Purchases`, and everything downstream
recalculates.

### `tbl_products` (sheet `Data_Products`)

| Column | Formula logic |
|---|---|
| `units_sold` | `SUMIFS` of `quantity` from `tbl_purchases` for this product |
| `revenue` | `SUMIFS` of `total_amount` from `tbl_purchases` for this product |
| `orders_count` | `COUNTIFS` of line items in `tbl_purchases` for this product |
| `total_views` | `COUNTIFS` of `tbl_interactions` where `interaction_type = "view"` |
| `total_add_to_cart` | `COUNTIFS` of `tbl_interactions` where `interaction_type = "add_to_cart"` |
| `view_to_cart_rate` | `total_add_to_cart / total_views` |
| `cart_to_purchase_rate` | `units_sold / total_add_to_cart` |
| `view_to_purchase_rate` | `units_sold / total_views` |
| `review_count_actual` | `COUNTIFS` of `tbl_reviews` for this product (recomputed, not the CSV's `review_count`) |
| `avg_review_rating` | `AVERAGEIFS` of `tbl_reviews[rating]` for this product |
| `revenue_rank` | All-time rank by `revenue`, ties broken by row order (`RANK` + running `COUNTIF`) |
| `period_revenue` / `period_units` / `period_orders` | Same as `revenue`/`units_sold`/`orders_count`, but filtered to the **Period** and **Country** selected on the Product & Revenue dashboard |
| `period_revenue_for_rank` | `period_revenue`, zeroed out unless the row also matches the **Category**/**Subcategory** filters — used so the Top-N tables re-rank correctly under every filter combination |
| `period_revenue_rank` | Rank of `period_revenue_for_rank`, used by the Top 15 Products table |

### `tbl_users` (sheet `Data_Users`)

| Column | Formula logic |
|---|---|
| `age_group` | Buckets `age` into `18-24` / `25-34` / `35-44` / `45-54` / `55+` |
| `signup_year` | `YEAR(signup_date)` |
| `signup_month` | First-of-month date from `signup_date` |
| `tenure_days` | `AsOfDate - signup_date` (days since signup) |
| `is_customer` | `"Yes"` if the user has at least one row in `tbl_purchases`, else `"No"` |

### `tbl_sessions` (sheet `Data_Sessions`)

| Column | Formula logic |
|---|---|
| `session_year` | `YEAR(start_time)` |
| `session_quarter` | `"YYYY-Qn"` text, e.g. `"2024-Q3"` |
| `session_month` | First-of-month date from `start_time` |
| `country` | `XLOOKUP` into `tbl_users` by `user_id` |

### `tbl_purchases` (sheet `Data_Purchases`)

| Column | Formula logic |
|---|---|
| `category`, `subcategory`, `brand` | `XLOOKUP` into `tbl_products` by `product_id` |
| `country` | `XLOOKUP` into `tbl_users` by `user_id` |
| `order_year` | `YEAR(order_date)` |
| `order_quarter` | `"YYYY-Qn"` text |
| `order_month` | First-of-month date from `order_date` |

### `tbl_reviews` (sheet `Data_Reviews`)

| Column | Formula logic |
|---|---|
| `sentiment` | `Negative` (1–2★) / `Neutral` (3★) / `Positive` (4–5★) |
| `review_year`, `review_quarter`, `review_month` | Same date-part pattern as above |
| `review_word_count` | Word count of `review_text` (space count + 1) |
| `category` | `XLOOKUP` into `tbl_products` by `product_id` |

---

## 3. Derived fact & summary tables (Calc layer)

These don't come from a CSV directly — they're built entirely from the
tables above and live on the `Calc_*` sheets.

### `tbl_orders` (sheet `Calc_Orders`) — 1,440 rows, one per `order_id`

Rolls the 1,737 purchase line items up to the order grain. Columns:
`order_id`, `order_date` (earliest line-item date for that order),
`order_year`, `order_month`, `order_quarter`, `order_total` (sum of
`total_amount`), `total_units`, `user_id`, plus `country`, `loyalty_tier`,
`income_level`, `gender`, `age`, `age_group`, `signup_date` (all looked up
from `tbl_users`), and three behavioral columns:

- **`order_seq`** — this customer's running order number (1 = first order,
  2 = second, etc.), via a running `COUNTIFS` on `user_id` + `order_date`.
- **`is_repeat_order`** — `1` if `order_seq > 1`, else `0`.
- **`customer_type`** — looked up from `tbl_cust_summary`: `"New"` if this
  is the customer's only order ever, `"Returning"` otherwise. This is an
  **all-time, lifetime classification** — it doesn't change based on which
  Period is selected.

### `tbl_cust_summary` (sheet `Calc_Customers`) — one row per paying customer (1,287 rows)

Customer-level rollup: `total_orders`, `total_revenue`, `total_units`,
`avg_order_value`, `first_order_date`, `last_order_date`,
`customer_lifespan_days`, `customer_type` (`New`/`Returning`, same
all-time logic as above), `sessions_count`, `revenue_rank` (all-time), and
`period_revenue` / `period_orders` / `period_revenue_rank` — the
Period+Country+CustomerType-filtered versions used by the Top 10 Customers
table on Customer Analytics.

### `tbl_exec_funnel` (sheet `Calc_Executive`) — 4 rows

Fixed-order funnel: `Sessions` → `Product Views` → `Add to Cart` →
`Purchases`, each with a `count` and `pct_of_sessions`. All-time by design
— see [methodology.md](methodology.md) for why this one doesn't filter.

### `Calc_Filters` sheet

Not a fact table — a small lookup/classification block, one row per
dashboard, that turns each dashboard's `Period` dropdown (e.g. `"Mar-2025"`,
`"2024-Q2"`, `"2023"`, or `"All Time"`) into four values: `PeriodType`
(`All`/`Year`/`Quarter`/`Month`), `PeriodYear`, `PeriodQuarter`, and
`PeriodMonth`. Every period-aware formula in the workbook reads from this
sheet rather than re-parsing the dropdown text itself. Full details in
[architecture.md](architecture.md).

---

## 4. Entity relationship summary

```
users (10,000) ──┬─< sessions (19,315) ──< interactions (100,000)
                  │                              │
                  ├─< purchases (1,737) ─────────┘ (via interaction_id)
                  │        │
                  │        └─> products (1,000)
                  │
                  └─< reviews (1,253) ──> products
                  
purchases.order_id  ──> tbl_orders (1,440 distinct orders)
tbl_orders.user_id  ──> tbl_cust_summary (1,287 paying customers)
```

- One user can have many sessions, many purchase line items (across many
  orders), and many reviews.
- One product can appear in many interactions, many purchase line items,
  and many reviews.
- One order (`order_id`) groups one or more purchase line items —
  `purchases.csv` is at line-item grain, `tbl_orders` is at order grain.
- `interaction_id` links a purchase line item back to the specific
  "add to cart" (or similar) event that led to it, although this link
  isn't used directly by any current KPI.

---

## 5. Dropdown / filter lists (Config sheet)

All filter dropdowns pull from named ranges on the `Config` sheet so the
lists stay consistent across all four dashboards:

| Named range | Contents |
|---|---|
| `PeriodList` | `All Time`, then 4 years (2023–2026), then 14 quarters (2023-Q1–2026-Q2), then 41 months (Jan-2023–May-2026) |
| `CategoryList` | `All` + 10 product categories, ordered by all-time revenue (highest first) |
| `SubcategoryList` | `All` + all 53 subcategories, ordered by all-time revenue |
| `CountryList` | `All` + all 20 countries, ordered by all-time revenue |
| `LoyaltyList` | `Bronze`, `Silver`, `Gold`, `Platinum` |
| `CustomerTypeList` | `All`, `New`, `Returning` |
| `SentimentList` | `All`, `Positive`, `Neutral`, `Negative` |
| `TrendViewList` | `Year`, `Quarter`, `Month` |
| `AsOfDate` | Single cell, `2026-06-01` — the reference date for all "tenure"/"days since" calculations |

The category and country orderings are computed once in Python from
all-time revenue (highest first), so the dropdowns and the static chart
row-orders (e.g. "Revenue by Category") line up — the bars don't reshuffle
just because someone picks a different filter.

# Methodology & Assumptions

This document explains *how* every number on the dashboard is calculated,
which filters affect which metrics, and the assumptions/thresholds I used
along the way. If you're trying to reconcile a number on screen with the
raw CSVs, this is the place to start.

---

## 1. Reference date

All "tenure," "days since," and "recency" calculations use a fixed
as-of date of **June 1, 2026** (stored in `Config!B4`, named range
`AsOfDate`). I picked a date just after the last order in the dataset
(the latest order is in May 2026) so that tenure figures are meaningful
and don't drift every time someone opens the file on a different day.

---

## 2. Order grain vs. line-item grain

`purchases.csv` is recorded at the **line-item level** — 1,737 rows, where
a single order with three different products produces three rows sharing
the same `order_id`. Almost every "order"-level KPI (Total Orders, AOV,
Repeat Purchase Rate, New vs. Returning) is computed from `tbl_orders`
(`Calc_Orders`), which rolls those 1,737 line items up to **1,440 distinct
orders**.

Two exceptions, both intentional:
- **Product & Revenue's "Order Lines" KPI** is deliberately at the
  line-item grain — it's answering "how many product-level transactions
  happened," which is a different (and useful) question from "how many
  orders."
- Revenue itself is the same whether you sum `total_amount` from
  `tbl_purchases` or `order_total` from `tbl_orders` — it's the grouping
  that changes, not the dollar figure.

---

## 3. The Period filter

Every dashboard has a single **Period** dropdown with one flat list
(`PeriodList`, 60 entries):

```
All Time
2023, 2024, 2025, 2026                     (4 years)
2023-Q1 ... 2026-Q2                        (14 quarters)
Jan-2023 ... May-2026                      (41 months)
```

I considered cascading Year → Quarter → Month dropdowns (pick a year,
then the quarter dropdown updates to show only that year's quarters), but
that requires either VBA or a much more elaborate dynamic-validation
setup. A single flat list with a consistent format is something every
formula can parse the same way, and it's one click instead of two or
three — for a dashboard, I think that's the better trade-off.

### How a Period value becomes a filter

The `Calc_Filters` sheet has one row per dashboard. For each dashboard's
raw `Period` value, it derives:

| Output | How |
|---|---|
| `PeriodType` | `"All"` if the value is `"All Time"`, `"Year"` if it's 4 characters long, `"Quarter"` if it's 7 characters (`"2024-Q2"`), otherwise `"Month"` |
| `PeriodYear` | The value as a number, if it parses (0 otherwise) |
| `PeriodQuarter` | The raw value again (used for direct text comparison against `order_quarter`) |
| `PeriodMonth` | The value parsed into an actual date (first of that month), for month-level matching |

That last one is the fiddly one. `DATEVALUE("01-" & "Mar-2025")` is the
obvious approach, but `DATEVALUE`'s month-name parsing depends on the
Excel installation's *language*, not the text itself — so a workbook
built with English month abbreviations can come back `#VALUE!` on a
non-English Excel. I avoid that entirely with:

```
=IFERROR(
  DATE(VALUE(RIGHT(Period,4)),
       MATCH(LEFT(Period,3),
             {"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"},0),
       1),
  DATE(1900,1,1))
```

`MATCH` against an explicit array of English abbreviations always finds
the right month number regardless of the workbook's locale, because it's
comparing text to text, not asking Excel to *interpret* a date string.

### How the filter actually gets applied

Every period-aware total in the workbook is a `SUMPRODUCT` (or
`SUMIFS`/`COUNTIFS` for the simple cases) multiplied by a "date match"
array:

```
date_match =
    (PeriodType="All")
  + (PeriodType="Year")    * (order_year    = PeriodYear)
  + (PeriodType="Quarter") * (order_quarter = PeriodQuarter)
  + (PeriodType="Month")   * (order_month   = PeriodMonth)
```

Only one of the four terms can ever be non-zero for a given row (the
`PeriodType` checks are mutually exclusive), so this collapses to "1 if
the row matches the selected period, 0 otherwise" — and the whole
expression becomes a 0/1 array that gets multiplied into the
`SUMPRODUCT`.

I wrote it as a sum of products rather than a nested `IF`, on purpose.
Excel has a quirk where `IF(condition, table[column] = x, ...)` gets
silently rewritten on load to `IF(condition, table[@column] = x, ...)` —
the `@` ("implicit intersection") operator, which collapses a whole-column
array reference down to a single cell. That's fine inside a normal
formula, but it's fatal inside `SUMPRODUCT`, where the whole point is that
`table[column]` stays an array. The additive form above never puts a
table-column reference inside an `IF()`, so Excel leaves it alone.

### Dimension filters (Category, Country, Subcategory, Customer Type, Sentiment)

These follow a simpler, well-worn pattern:

```
dim_match = (column = Filter) + (Filter = "All")
```

If the filter is `"All"`, every row matches (`+1`). Otherwise only rows
where the column equals the filter value match. Combine multiple
dimension filters by multiplying their `dim_match` arrays together, then
multiply by `date_match`, then by the value column, then wrap in
`SUMPRODUCT`.

---

## 4. The Trend View selector

Independent of the Period filter, each dashboard has a **Trend View**
dropdown (Year / Quarter / Month) that controls the granularity of that
page's trend chart(s) — and *only* the trend charts. Changing Period to
`"Mar-2025"` doesn't make the trend chart show only March 2025; trend
charts always span the full date range. Trend View just changes whether
that full range is shown as 4 yearly bars, 14 quarterly points, or 41
monthly points.

Each trend block is built from **three source tables** (Yearly, Quarterly,
Monthly — pre-computed for every metric on that chart) plus one **Active**
table sized to the largest of the three (41 rows, the monthly spine).
Every cell in the Active table is:

```
=IF(TrendView="Year",   INDEX(Yearly_range,   i),
 IF(TrendView="Quarter",INDEX(Quarterly_range,i),
                         INDEX(Monthly_range,  i)))
```

For rows beyond a shorter table's length (e.g. row 15 has no 15th quarter
— there are only 14), the Year/Quarter branches return `NA()`. Charts
referencing the Active table's value columns are configured to skip `NA()`
points, so a Year-view chart simply shows 4 bars instead of 41 padded
ones. The label column uses `""` instead of `NA()` for the same out-of-range
rows, since chart category labels don't handle `NA()` the same way.

### The month-label fix

The monthly label for the Active table is built as:

```
=TEXT(month_date,"mmm") & "-" & YEAR(month_date)
```

rather than formatting a date cell as `"mmm-yyyy"` or using
`TEXT(date,"mmm-yyyy")`. Both of those produce the literal text `"yyyy"`
in front of the year on the Excel build I used for development — the
`"yyyy"` format token simply isn't substituted, while `"mmm"` is. This
turned out to affect not just the worksheet display but the chart
category-axis labels too, even when the cell-level number format alone
looked fine in the grid. Concatenating `TEXT(date,"mmm")` (a translated
month abbreviation, which *does* work) with the plain numeric `YEAR(date)`
sidesteps the bug completely, because the result is a plain string with no
date-format codes left for Excel to mis-render — `"Jan-2023"`,
`"Feb-2023"`, etc., render correctly everywhere.

---

## 5. KPI definitions

| KPI | Definition | Filters that apply |
|---|---|---|
| **Total Revenue** | `SUM(total_amount)` over matching purchase line items | Period, Category, Country (+ Subcategory on Product & Revenue) |
| **Total Orders** | `COUNT` of distinct `order_id`s in `tbl_orders` matching the filters | Period, Country |
| **Paying Customers** | `COUNT` of distinct `user_id`s with ≥1 matching order | Period, Country |
| **AOV (Average Order Value)** | Total Revenue ÷ Total Orders | Period, Category, Country |
| **Conversion Rate** | `COUNT(is_converted=TRUE)` ÷ `COUNT(sessions)`, both filtered | Period, Country (not Category — sessions aren't tied to a single product) |
| **Repeat Purchase Rate** | % of paying customers with `total_orders > 1` | **All-Time only** — see §6 |
| **New vs. Returning** | `customer_type` = `"New"` if `total_orders = 1` lifetime, else `"Returning"` | All-time classification; the *Customer Type* filter then isolates one group within any Period/Country selection |
| **Units Sold / Items per Order** | `SUM(quantity)` / (Units Sold ÷ Total Orders) | Period, Category, Country |
| **Order Lines** (Product & Revenue) | Count of `tbl_purchases` rows (line-item grain) matching filters | Period, Category, Subcategory, Country |
| **% of Total Revenue** (Product & Revenue) | Filtered revenue ÷ all-time total revenue | Period, Category, Subcategory, Country |
| **View-to-Cart / Cart-to-Purchase / View-to-Purchase Rate** | Funnel ratios from `tbl_products` (`total_views`, `total_add_to_cart`, `units_sold`) | **All-Time only** — see §6 |
| **Missed Opportunity** | Products with `total_views >= 15` and `units_sold = 0` | **All-Time only** |
| **Review Sentiment** | 1–2★ = Negative, 3★ = Neutral, 4–5★ = Positive | Period, Category; the *Sentiment* filter isolates one class |
| **Reviews per Order** | `COUNT(reviews)` ÷ `COUNT(orders)`, both filtered | Period |
| **Avg Review Length** | Average `review_word_count` | **All-Time only** |

---

## 6. The "(All-Time)" labeling convention

Not every card and chart responds to the Period filter, and I think
hiding that would be misleading. A few metrics are either lifetime
classifications by definition, or sourced from the 100K-row interaction
log where re-aggregating per filter combination wasn't worth the
performance cost relative to the analytical value. Anything in this
category is explicitly labeled **"(All-Time)"** in its card subtitle or
chart title, so it's clear at a glance that it won't move when you change
Period, Category, or Country.

**Always All-Time:**
- Repeat Purchase Rate, Purchase Frequency Distribution — both are lifetime
  classifications (you either have ever placed >1 order or you haven't;
  there's no meaningful "Repeat Purchase Rate for March 2025").
- View-to-Cart / Cart-to-Purchase / View-to-Purchase rates, the Conversion
  Funnel, Missed Opportunity, Top-Viewed Products — all sourced from
  `tbl_interactions` (100,000 rows). Re-deriving these per filter
  combination would mean either adding formula columns to a 100K-row
  table (a real performance cost) or building a separate filtered
  aggregation pipeline for a handful of cards. I judged that the
  all-time view of "where does the funnel leak" and "what's the
  long-tail catalog doing" is the more actionable lens anyway —
  these are merchandising/catalog questions, not period-over-period ones.
- Average Review Length by Rating — a distributional view (how review
  length varies by star rating), not naturally period-sliced.
- The catalog-level secondary KPI cards (Total Products, Registered Users,
  Active Users, etc.) — descriptive facts about the dataset as a whole.

**Everything else** — revenue, orders, customers, AOV, conversion,
segmentation breakdowns, ratings, sentiment, and the Top-N tables —
responds to Period and the page's dimension filters.

---

## 7. Other thresholds and assumptions

- **Currency**: every monetary value is treated as USD and formatted
  `$#,##0` / `$#,##0.00`. The source data doesn't include a currency
  field, so this is an assumption stated up front rather than left
  implicit.
- **Missed Opportunity threshold**: ≥15 product-page views *and* 0 units
  sold. 15 was chosen as a level that filters out "barely seen" products
  (where zero sales isn't surprising) while still surfacing products that
  clearly got real traffic and converted nobody — 104 of 1,000 products
  meet this bar.
- **Top/Bottom Rated threshold**: minimum 3 reviews. With only 1,253
  reviews spread across 1,000 products, plenty of products have 0–2
  reviews; ranking those by average rating would be mostly noise (a
  single 5★ or 1★ review swings the average completely). 93 of 1,000
  products clear the 3-review bar.
- **Age groups**: `18-24`, `25-34`, `35-44`, `45-54`, `55+` — standard
  10-year marketing demographic bands.
- **Category/Country/Subcategory row ordering**: computed once from
  all-time revenue (highest first) in the Python build script, then held
  fixed. Changing a filter updates the *values* in these tables/charts but
  doesn't reshuffle the *order* of the rows — I wanted the visual position
  of "Electronics" or "United States" to stay put as you filter, so
  changes in size are easy to track at a glance rather than the whole
  chart re-sorting itself.

# Project Summary

**One-page overview — what this is, what it answers, and what I found.**

---

## What it is

A 19-sheet, fully interactive Excel workbook built from a six-table
e-commerce dataset (~132,000 rows total: users, products, sessions,
on-site interactions, purchases, and reviews). It's organized as four
dashboards — Executive Overview, Customer Analytics, Product & Revenue,
and Reviews & Sentiment — each with its own filter panel (Period,
category/country/segment filters, and a Year/Quarter/Month trend view)
and 5–7 charts plus supporting tables.

Everything is a native Excel formula: `XLOOKUP`, `SUMIFS`/`COUNTIFS`/
`AVERAGEIFS`, `SUMPRODUCT`, `RANK`, and dynamic arrays (`FILTER`/`SORT`/
`UNIQUE`). No Power Query, no pivot tables, no VBA/macros. Open it, change
a filter, and every KPI card, chart, and ranked table recalculates live.

## The business problem

A mid-sized online retailer needs one place to answer four recurring
questions: how is the business performing (revenue/orders/conversion,
sliced by time), who are the customers and which segments matter most,
which products and categories actually drive revenue (and which get
traffic but never sell), and what do customers think of what they bought.

## Headline numbers (all-time, Jan 2023 – May 2026)

- **$129,510.85** total revenue across **1,440 orders** (1,737 line
  items), AOV **$89.94**
- **1,287** paying customers out of 10,000 registered users; **repeat
  purchase rate ~11.3%**
- **Conversion rate ~7.5%** of 19,315 sessions, essentially flat across
  device types
- **104 of 1,000 products (10.4%)** are "missed opportunity" SKUs — ≥15
  page views, zero units sold
- **Average review rating 4.07/5** across 1,253 reviews, 74.3% positive
  (4–5★)

## What I'd point to first

1. **Electronics carries the business** — ~31% of revenue, more than 2x
   the next category. The top 5 products alone are ~22% of total revenue —
   a long-tail catalog of 1,000 SKUs where a handful of hero products do
   most of the work.
2. **Acquisition-heavy, retention-light** — only 146 of 1,287 paying
   customers have placed more than one order. That's the single biggest
   lever I'd flag to a stakeholder: a loyalty/retention program targeting
   first-time buyers from the largest segments (bronze tier, 35–44 age
   band) could move the repeat-purchase number meaningfully.
3. **The funnel leaks at the top, not the bottom** — of 50,463 product
   views, only 23.5% become an add-to-cart, but of *those*, cart-to-
   purchase is a healthy ~19.7%. The opportunity is earlier in the funnel
   (product pages, merchandising, pricing) — and the 104-product "missed
   opportunity" list is the concrete, actionable version of that finding.
4. **Sentiment is good but uneven** — 4.07/5 overall, but Clothing &
   Accessories is both the lowest-rated category (3.96) and the
   highest-volume one (210 reviews) — worth a closer look at sizing/fit
   or quality issues specifically in that category.

## How it's built

`src/build_dashboard.py` (~3,650 lines of Python) reads the 6 CSVs with
pandas, computes a handful of static orderings (category/country revenue
ranking, dropdown lists, the month/quarter/year "trend spine"), and then
writes the entire 19-sheet workbook with `openpyxl` — every Data, Calc,
and Presentation sheet, every Excel Table, named range, dropdown,
conditional KPI card, and chart. Three small post-save XML patches handle
gaps in how openpyxl serializes newer Excel functions and chart category
axes (details in `architecture.md`). Two validation scripts
(`verify_workbook.py`, `verify_formulas.py`) catch structural/formula
errors before the file ever gets opened.

## Where to go next

- **`README.md`** — full walkthrough with screenshots, KPI catalog, and
  dashboard-by-dashboard description.
- **`docs/data_dictionary.md`** — every source column and every computed
  column, plus the entity-relationship model.
- **`docs/methodology.md`** — how each KPI is calculated, how the Period
  and Trend View filters work, and the "(All-Time)" labeling convention.
- **`docs/architecture.md`** — the sheet layers, filter system, trend-view
  mechanism, and build pipeline.
- **`docs/interview_talking_points.md`** — the problem/solution/trade-off
  framing I'd use to walk through this project out loud.

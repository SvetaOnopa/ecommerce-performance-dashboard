# Architecture

How the workbook is put together — sheet layout, the filter system, the
trend-view mechanism, and the build pipeline that generates the `.xlsx`
file from Python. If `methodology.md` is about *what* each number means,
this doc is about *how the spreadsheet is wired* to produce it.

---

## 1. Three-layer sheet structure

The workbook has 19 sheets, organized in three layers:

```
┌─────────────────────────────────────────────────────────┐
│ PRESENTATION                                             │
│ Cover · Executive Overview · Customer Analytics ·        │
│ Product & Revenue · Reviews & Sentiment · Data Dictionary │
└───────────────────────┬───────────────────────────────────┘
                         │ reads from
┌────────────────────────▼───────────────────────────────────┐
│ CALC                                                       │
│ Calc_Orders · Calc_Customers · Calc_Executive ·            │
│ Calc_Products · Calc_Reviews · Calc_Filters                │
└───────────────────────┬───────────────────────────────────┘
                         │ reads from
┌────────────────────────▼───────────────────────────────────┐
│ DATA                                                       │
│ Data_Products · Data_Users · Data_Sessions ·               │
│ Data_Purchases · Data_Reviews · Data_Interactions          │
│ + Config (dropdown lists, AsOfDate)                        │
└─────────────────────────────────────────────────────────────┘
```

- **Data layer** — the 6 source tables as native Excel Tables
  (`tbl_users`, `tbl_products`, etc.), each with the original CSV columns
  plus formula-driven helper columns (date parts, lookups, sentiment,
  age groups — see `data_dictionary.md`). `Data_Interactions` is the one
  exception with no helper columns, kept lean because of its 100K-row size.
- **Calc layer** — aggregation/staging sheets. Nothing here is meant to be
  read directly by an end user; it's the "work" between raw data and
  dashboard cards. `Calc_Orders` and `Calc_Customers` build order- and
  customer-grain fact tables; `Calc_Executive`, `Calc_Products`,
  `Calc_Reviews` build the per-dashboard summary tables, Top-N rankings,
  and Year/Quarter/Month trend tables; `Calc_Filters` is the small
  classification sheet described in §2.
- **Presentation layer** — the actual dashboards. Every cell here is
  either a styled label/header or a formula pointing at the Calc layer —
  there is no business logic duplicated in the presentation sheets.

This separation means the dashboards can be restyled or rearranged
without touching any calculation, and a calculation can be fixed in one
place (the Calc sheet) and it's correct everywhere it's referenced.

---

## 2. Filter architecture

### 2.1 Per-dashboard filter panels

Each of the 4 dashboards has its own **filter panel** — a visually
distinct colored bar (rendered by the `filter_panel()` helper) directly
below the page banner, with one Data-Validation dropdown per filter:

| Dashboard | Filters | Cells |
|---|---|---|
| Executive Overview | Period, Category, Country, Trend View | `B5`, `D5`, `F5`, `H5` |
| Customer Analytics | Period, Customer Type, Country, Trend View | `B5`, `D5`, `F5`, `H5` |
| Product & Revenue | Period, Category, Subcategory, Country, Trend View | `B5`, `D5`, `F5`, `H5`, `J5` |
| Reviews & Sentiment | Period, Category, Sentiment, Trend View | `B5`, `D5`, `F5`, `H5` |

Each dropdown's `formula1` points at one of the `Config` sheet's named
lists (`PeriodList`, `CategoryList`, `CountryList`, etc.) — see
`data_dictionary.md` §5 for the full list of named ranges.

### 2.2 Calc_Filters: turning raw filter cells into named ranges

The raw filter cells above (`'Executive Overview'!$B$5`, etc.) are plain
worksheet cells — formulas elsewhere in the workbook shouldn't hardcode a
sheet name and cell address every time they need "the current Period for
Executive Overview." Instead, `Calc_Filters` re-exposes every filter cell
as a **named range**, and additionally derives the Period classification
columns:

```
Calc_Filters layout (one row per dashboard):

  Dashboard | Period (raw) | PeriodType | PeriodYear | PeriodQuarter | PeriodMonth
  ----------+--------------+------------+------------+----------------+-------------
  Executive |  =EX_Period  |  ...       |  ...       |  ...           |  ...
  Customer  |  =CA_Period  |  ...       |  ...       |  ...           |  ...
  Product   |  =PR_Period  |  ...       |  ...       |  ...           |  ...
  Reviews   |  =RV_Period  |  ...       |  ...       |  ...           |  ...
```

33 named ranges total, in four families:

- **`EX_*`** (Executive Overview): `EX_Period`, `EX_Category`,
  `EX_Country`, `EX_TrendView`, plus `EX_PeriodType`/`EX_PeriodYear`/
  `EX_PeriodQuarter`/`EX_PeriodMonth` (pointing at `Calc_Filters` row 4).
- **`CA_*`** (Customer Analytics): `CA_Period`, `CA_CustomerType`,
  `CA_Country`, `CA_TrendView`, + the 4 period-classification ranges
  (row 5).
- **`PR_*`** (Product & Revenue): `PR_Period`, `PR_Category`,
  `PR_Subcategory`, `PR_Country`, `PR_TrendView`, + 4 period ranges (row 6).
- **`RV_*`** (Reviews & Sentiment): `RV_Period`, `RV_Category`,
  `RV_Sentiment`, `RV_TrendView`, + 4 period ranges (row 7).

Every `SUMPRODUCT`/`SUMIFS` formula in the Calc layer references these
named ranges (`EX_PeriodType`, `PR_Category`, etc.) rather than cell
addresses — so a formula reads as `IF(PR_PeriodType="Year", ...)`, which
is both self-documenting and immune to row/column shifts if the layout
changes.

### 2.3 The match-expression pattern

Two small Python helper functions generate the filter-matching fragments
used throughout the Calc layer:

- **`date_match_expr(...)`** returns the additive
  `(PeriodType="All") + (PeriodType="Year")*(...) + ...` expression
  described in `methodology.md` §3.
- **`dim_match_expr(filter_name, col)`** returns
  `(col = filter_name) + (filter_name = "All")`.

These get multiplied together (and by the value column) inside a single
`SUMPRODUCT`. For example, Product & Revenue's `period_revenue` column on
`tbl_products` is:

```
=SUMPRODUCT(
   (date_match) * (country_match) *
   (tbl_purchases[product_id] = [@product_id]) *
   tbl_purchases[total_amount]
)
```

Composing filters this way means adding a new filter to a dashboard is
"add one more `dim_match_expr(...)` term to the product," not "rewrite the
formula."

---

## 3. Year / Quarter / Month trend system

`build_trend_block()` is a single function (used 4 times — once per
dashboard with a trend chart, with Product & Revenue also using it for its
revenue/units trend) that builds, for a given set of metrics:

1. **Yearly** table — one row per year (4 rows for the main dashboards, 5
   for Reviews & Sentiment which has an extra year of review history).
2. **Quarterly** table — one row per quarter (14 or 18 rows).
3. **Monthly** table — one row per month (41 rows, Jan-2023–May-2026 — the
   "spine" every other table is sized against).
4. **Active** table — 41 rows (sized to the longest of the three), whose
   label and value cells are:

   ```
   =IF(TrendView="Year",    INDEX(Yearly_range,    row),
    IF(TrendView="Quarter", INDEX(Quarterly_range, row),
                             INDEX(Monthly_range,   row)))
   ```

   For rows beyond a shorter table (e.g. row 15 when there are only 14
   quarters), the Year/Quarter branches resolve to `NA()` for values and
   `""` for labels — so a chart in "Year" view only plots 4 points, not 41
   padded ones.

Each chart on a dashboard's trend section references the **Active**
table's fixed range. Changing the dashboard's `TrendView` dropdown
re-points every cell in that range via the `IF`/`INDEX` chain above — the
chart itself never changes its `Reference()`, only the values underneath
it change.

This is also where the **month-label fix** lives (see `methodology.md`
§4) — `TEXT(month_date,"mmm") & "-" & YEAR(month_date)` instead of any
format code containing `"yyyy"`.

---

## 4. Chart wiring

All 23 charts are built with `openpyxl.chart` (`BarChart`, `LineChart`,
`PieChart`/`DoughnutChart`, `AreaChart`) and reference `Reference()` ranges
on the Calc sheets — never hardcoded values. A few shared style helpers
keep them visually consistent:

- **`style_chart()`** — applies the title (via `chart_title()`, which
  builds a two-line rich-text title + subtitle), sizes the chart, and
  toggles gridlines.
- **`style_axis()`** — consistent axis text size/color and optional label
  rotation (used for the 41-point monthly trend labels, which need to be
  rotated to fit).
- **`data_labels()`** — consistent data-label formatting (number format,
  position, percentage display).
- **`line_marker()`** — consistent marker styling for line/area charts.

Top-N tables and charts (Top 10 Customers, Top 15 Products, Top 10
Subcategories, etc.) are built with `RANK()` + a running `COUNTIF()`
tie-breaker, so ties resolve deterministically by row order rather than
both rows showing rank "1." Category/Country/Subcategory chart row order
is fixed at build time from all-time revenue (see `methodology.md` §7) —
filtering changes bar *lengths*, not bar *order*.

---

## 5. Build pipeline (`src/build_dashboard.py`)

The script is one linear pass, roughly:

1. **Load CSVs** from `data/` with pandas (`users`, `products`, `sessions`,
   `interactions`, `purchases`, `reviews`).
2. **Compute static dimension orderings** in Python (category/country/
   subcategory revenue ranking, age/loyalty/income orderings, the
   `PeriodList`/month spine, etc.) — anything that's "compute once, bake
   into the workbook as a fixed order" rather than a live formula.
3. **Build the `Config` sheet** — `AsOfDate` + every dropdown list, each
   registered as a named range.
4. **Build the Data layer** — `build_data_sheet()` writes each CSV as an
   Excel Table plus its formula columns, resolving `[@column]`
   "this-row" references to plain cell addresses as it writes (see the
   `_resolve_at_refs` note in the source — Excel rewrites bare `[@col]`
   references written via openpyxl into `#REF!` errors on load, so the
   script resolves them itself before they're ever written).
5. **Build the Calc layer** — `Calc_Orders`, `Calc_Filters`,
   `Calc_Customers`, `Calc_Executive`, `Calc_Products`, `Calc_Reviews`, in
   that order (later sheets reference earlier ones, e.g. `tbl_orders`
   depends on `tbl_cust_summary` for `customer_type`, and
   `tbl_cust_summary` depends on `tbl_orders` for `order_seq` — both
   exist because Excel formulas are evaluated by dependency graph, not
   sheet order, so the two-way reference resolves fine at calc time even
   though one sheet is "built" before the other).
6. **Build the Presentation layer** — banner, filter panel, KPI cards,
   charts, and tables for each of the 4 dashboards, then `Cover` and
   `Data Dictionary` last (since `Data Dictionary` documents named ranges
   and tables that need to already exist).
7. **Save and post-process** — `wb.save(OUT_PATH)`, then three XML
   patches (§6) applied directly to the saved `.xlsx`'s zip contents.

### Helper functions worth knowing about

- **`build_data_sheet()`** — writes a DataFrame as a styled Excel Table
  with optional extra formula columns.
- **`write_calc_table()`** — the Calc-layer equivalent: a static key
  column (e.g. a list of `order_id`s) plus formula columns, written as an
  Excel Table.
- **`build_trend_block()`** — the Year/Quarter/Month system (§3).
- **`dashboard_banner()` / `filter_panel()` / `kpi_card()`** — the
  presentation-layer building blocks: the navy title banner, the
  colored filter strip with its Data-Validation dropdowns, and the
  3-or-4-row KPI card (label + big value + optional "(All-Time)"
  subtitle).
- **`chart_title()` / `style_chart()` / `style_axis()` / `data_labels()` /
  `line_marker()`** — shared chart styling.

---

## 6. Post-save XML patches

openpyxl writes a structurally valid `.xlsx`, but three things need a
direct patch to the saved zip's XML afterward — these aren't bugs in the
*formulas*, they're gaps in how openpyxl serializes certain features that
Excel itself expects to see written a particular way.

### `apply_xlfn_prefixes()`

Functions introduced after Excel 2007 (`XLOOKUP`, `MAXIFS`, `MINIFS`,
`FILTER`, `SORT`, `UNIQUE`) are stored in the `.xlsx` XML with an
`_xlfn.` prefix (`_xlfn._xlws.` for the dynamic-array functions) — that's
how Excel's file format keeps newer functions from breaking older
versions that don't recognize them. openpyxl writes the formula text
verbatim (`=XLOOKUP(...)`), so without this patch Excel shows `#NAME?` for
every one of these formulas. The patch regex-scans every `<f>...</f>` in
every worksheet XML and adds the correct prefix. In the current build,
this patches **52,463 formulas**.

### `fix_chart_dlbls_numfmt()`

When a chart data label has a custom number format, openpyxl writes
`<dLbls><numFmt formatCode="..."/>` without `sourceLinked="0"`. Without
that attribute, Excel treats the custom format as a suggestion and falls
back to the source cell's general format. The patch adds
`sourceLinked="0"` to every chart data-label `numFmt` — **17** in the
current build.

### `fix_chart_cat_strref()`

openpyxl's `set_categories()` always writes `<c:cat><c:numRef>`, even when
the category axis is text (product names, country codes, period labels,
etc.). Without a cached `numCache`/`strCache`, Excel can render these
labels blank until a manual full recalculation. The patch retags every
`<cat><numRef>` as `<cat><strRef>` — the representation Excel expects for
a text category axis regardless of whether the values *look* numeric
(e.g. `"2023"`, `"2024"`). **27** category references patched in the
current build.

---

## 7. Validation

Two scripts back up every rebuild:

- **`src/verify_workbook.py`** — scans all ~216K formula cells across the
  19 sheets and checks that every `tbl_x[col]` structured reference,
  every `EX_*`/`CA_*`/`PR_*`/`RV_*`/`Period*`/`*List` named-range
  reference, and every cross-sheet (`'Sheet Name'!A1`) reference resolves
  to something that actually exists in the workbook. It won't catch every
  possible runtime error (`#SPILL!`, circular references, off-by-one row
  offsets), but it catches the typo-class errors that are the most common
  failure mode when ~3,600 lines of Python are generating formula text.
- **`src/verify_formulas.py`** — a small standalone workbook that exercises
  the same formula *patterns* (XLOOKUP, the `order_seq` running-`COUNTIFS`
  trick, `RANK` + tiebreak, `FILTER`/`SORT`/`UNIQUE`, the "All"-aware
  dimension filter) against hand-computed expected values on a tiny
  dataset — a sanity check on the underlying logic, independent of the
  full 19-sheet build.

After every change, the workflow is: rebuild → `verify_workbook.py`
(expect "No structural issues found") → scan the saved `.xlsx` for any
`t="e"` (error-type) cells (expect 0) → open in Excel and confirm it
loads without a "we found a problem with some content" repair prompt.

# Interview Talking Points

Notes to myself for walking through this project out loud — the "tell me
about a project you built" version, plus answers to the follow-up
questions I'd expect.

---

## The 60-second version

"I built a 19-sheet Excel dashboard from a six-table e-commerce dataset —
users, products, sessions, on-site interactions, purchases, and reviews,
about 132K rows total. It's split into four dashboards — executive
overview, customer analytics, product & revenue, and reviews/sentiment —
each with its own filter panel and a Year/Quarter/Month trend view.
Everything is live native Excel formulas, no Power Query or VBA, so a
non-technical stakeholder can open it, change a dropdown, and watch every
KPI, chart, and ranked table update in real time. The interesting part
wasn't really the charts — it was designing a filter architecture that
lets ~30 KPIs across four pages all respond consistently to Period,
category, country, and segment filters without 30 separate one-off
formulas."

---

## The business problem I solved

A retailer's stakeholders ask the same handful of questions on repeat:
*how are we doing this quarter, who are our best customers, what's
actually selling, and what do people think of it.* Normally that means
either a recurring manual report or a BI tool with its own infrastructure.
I wanted to show that a well-structured Excel workbook can answer all
four — with full interactivity — using nothing but formulas. That's a
realistic deliverable for a lot of small/mid-size companies that don't
have (or don't want) a BI stack, and it's something a Data Analyst gets
asked to build or maintain constantly.

---

## Technical challenges (and how I solved them)

### 1. One filter system, four dashboards, ~30 KPIs

The naive approach is: every KPI gets its own `IF`/`SUMIFS` tailored to
whatever filters happen to be on that page. That doesn't scale — and it's
exactly the kind of spreadsheet that becomes unmaintainable after a few
months.

Instead, I built a small `Calc_Filters` sheet that takes each dashboard's
raw "Period" dropdown value (which can be `"All Time"`, a year, a quarter
like `"2024-Q2"`, or a month like `"Mar-2025"`) and classifies it into
`PeriodType` + `PeriodYear`/`PeriodQuarter`/`PeriodMonth`. Every KPI then
multiplies a generic "date match" array by a generic "dimension match"
array inside `SUMPRODUCT`. Adding a new filter to a page is "add one more
match term," not "rewrite the formula." That's the piece I'd point to if
asked about scalable spreadsheet design.

### 2. A nasty Excel formula-rewriting bug

Early on, every `IF(condition, table[column] = value, ...)` formula I
wrote inside a `SUMPRODUCT` was silently getting rewritten by Excel on
load into `IF(condition, table[@column] = value, ...)` — Excel's
"implicit intersection" `@` operator, which collapses a whole-column array
down to a single cell. The formula still *looked* fine in the formula bar,
but it returned wrong totals, because the array math it depended on had
been quietly destroyed.

The fix was to never put a table-column reference as an operand inside
`IF()` — instead, express everything as a sum of products
(`(cond1)*(expr1) + (cond2)*(expr2) + ...`), where each `exprN` is a
direct array operand of `*`/`+`. Excel doesn't rewrite those. This is the
kind of bug that's invisible until you specifically check a calculated
total against a manual count — which is exactly why I built
`verify_workbook.py` and a separate `verify_formulas.py` sanity-check
workbook.

### 3. Generating ~3,600 lines of formulas programmatically, and having
   them survive Excel's file format

openpyxl writes a structurally valid `.xlsx`, but three things needed a
direct patch to the saved file's XML:

- Newer functions (`XLOOKUP`, `MAXIFS`/`MINIFS`, and the dynamic-array
  `FILTER`/`SORT`/`UNIQUE`) need an `_xlfn.`/`_xlfn._xlws.` prefix in the
  raw XML or Excel shows `#NAME?` — openpyxl doesn't add this. I patch
  ~52,000 formulas after save.
- Chart data-label custom number formats need `sourceLinked="0"` or Excel
  ignores them.
- Chart category axes need `<strRef>` not `<numRef>` when the categories
  are text (product names, period labels, "2023" etc.) or labels can
  render blank until a manual recalc.

None of these show up as an error when you *write* the file — they show
up as `#NAME?`, missing labels, or "Excel found a problem with some
content and repaired it" when you *open* it. My validation loop became:
rebuild → structural check → scan the saved XML for error-type cells →
actually open it in Excel and confirm there's no repair prompt. Skipping
that last step cost me real time early on.

### 4. A locale-dependent date-formatting bug (the most recent fix)

The Year/Quarter/Month trend charts originally built their monthly labels
either via a date cell formatted `"mmm-yyyy"`, or `TEXT(date,"mmm-yyyy")`.
Both rendered the literal text `"yyyy"` — `"Jan-yyyy"` instead of
`"Jan-2023"` — on the Excel build I was testing with. `"mmm"` translated
correctly; `"yyyy"` just wasn't substituted, in the cell grid for `TEXT()`
output and *also* in the chart's category-axis labels (which I initially
assumed were just a stale chart cache, until I confirmed the cell-level
fix didn't fix the chart). The fix: build the label as
`TEXT(date,"mmm") & "-" & YEAR(date)` — pure string concatenation, no
format codes left for anything to mis-render. It's a good example of
"the bug is in the rendering layer, not the data," and of not assuming a
fix that works in one place (the cell) automatically works in another
(the chart).

---

## Design decisions I'd defend

- **One flat Period dropdown (60 entries) instead of cascading
  Year→Quarter→Month dropdowns.** Cascading dropdowns need either VBA or a
  more elaborate dynamic-validation setup, and every formula would need to
  handle "dropdown 2 depends on dropdown 1" state. A flat list is one
  click, and every formula parses it the same way regardless of which
  "kind" of period was picked.
- **A separate Trend View selector, independent of the Period filter.**
  Trend charts answer "how has this moved over time" — they're supposed to
  show the whole range. If Period also controlled the trend chart, picking
  "March 2025" would leave you with a one-point trend chart, which isn't
  useful. Decoupling them means Period drives the KPI cards/tables, and
  Trend View drives only the shape of the trend chart.
- **Explicit "(All-Time)" labeling rather than making everything
  filter-reactive.** A few metrics (repeat purchase rate, the conversion
  funnel, missed-opportunity products, review-length distribution) are
  either lifetime classifications by definition or sourced from the
  100K-row interaction log. I could have added filter-aware versions of
  all of these, but (a) some of them don't have a meaningful "for this
  month" interpretation, and (b) re-aggregating the interaction log per
  filter combination has a real performance cost for a handful of cards
  that are arguably more useful as all-time, catalog-level views anyway.
  I'd rather label a metric's scope clearly than make every card look
  interactive when some aren't.
- **Fixed row order for category/country/subcategory breakdowns,
  computed once from all-time revenue.** Filtering changes the *values*,
  not the *order* — "Electronics" stays in the same visual position on the
  chart whether you're looking at all-time or just Q2 2024. I think
  re-sorting a bar chart every time someone changes a filter makes a
  dashboard harder to read, not easier — the eye has to re-find every
  category each time.

---

## Key analytical findings (and what I'd do with them)

- **Repeat purchase rate is ~11.3%.** This is the number I'd lead with in
  a stakeholder conversation — it suggests the business is still mostly
  acquisition-driven, and a retention/loyalty initiative aimed at
  first-time buyers (especially in the bronze tier and the 35-44 age
  band, which together represent the largest segments) is probably the
  highest-leverage thing to test next.
- **The funnel's biggest leak is view→cart (23.5%), not cart→purchase
  (~19.7%).** That reframes "improve conversion" from a checkout/payment
  problem to a product-page/merchandising problem — different team,
  different fix.
- **104 missed-opportunity products** is a ready-made list for a
  merchandising or pricing review — products getting real traffic
  (≥15 views) with zero sales ever. I'd hand this directly to whoever owns
  catalog/pricing decisions.
- **Clothing & Accessories is simultaneously the highest-volume and
  lowest-rated review category.** Worth investigating — sizing/fit issues
  are a common cause of this pattern in apparel specifically, and it's a
  cheap thing to check before assuming it's a broader quality problem.

---

## What I'd improve with more time

- **Cascading category → subcategory filters** so picking a category
  automatically narrows the subcategory list to only that category's
  subcategories, instead of showing all 53 regardless.
- **A filter-aware version of the conversion funnel.** Right now it's
  all-time by design (performance trade-off against the 100K-row
  interaction table), but if this were a real production workbook with
  an actual data refresh process, I'd look at pre-aggregating the
  interaction log by month so the funnel could be period-aware without
  recalculating 100K rows live.
- **A "what changed" view** — e.g., this month vs. last month, or this
  quarter vs. same quarter last year — for the headline KPIs. Right now
  you can manually flip the Period dropdown between two values and
  compare, but a side-by-side delta view would be a natural next feature.
- **Cohort-based retention analysis** — group customers by signup month
  and track repeat-purchase rate by cohort over time, rather than a single
  all-time repeat-purchase percentage.
- **Data validation / outlier flags** — e.g., highlighting products with
  unusually high `dwell_time_ms` relative to conversion, or sessions with
  suspiciously short durations, as a starting point for a data-quality
  pass on a real (non-synthetic) dataset.

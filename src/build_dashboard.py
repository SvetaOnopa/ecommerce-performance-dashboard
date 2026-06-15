"""
Build a portfolio-grade Excel analytics workbook for the e-commerce dataset.

All KPI / aggregation logic lives in native Excel formulas (SUMIFS, COUNTIFS,
AVERAGEIFS, XLOOKUP, dynamic arrays, etc.) referencing Excel Tables built from
the source CSVs. Python/pandas is used only to load the raw data and to derive
small static dimension lists (e.g. month spine, country/category ordering).
"""

import datetime as dt
import os
import re
import zipfile
import pandas as pd
from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.chart import BarChart, LineChart, PieChart, DoughnutChart, AreaChart, Reference, Series
from openpyxl.chart.series import DataPoint, SeriesLabel
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import Marker
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.legend import Legend
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import RichTextProperties, Paragraph, ParagraphProperties, CharacterProperties
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule
from openpyxl.utils.dataframe import dataframe_to_rows

# ----------------------------------------------------------------------------
# Paths (resolved relative to the repo root, regardless of cwd)
# ----------------------------------------------------------------------------
REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(REPO_ROOT, "data")
OUTPUT_DIR = os.path.join(REPO_ROOT, "output")
OUT_PATH = os.path.join(OUTPUT_DIR, "Ecommerce_Performance_Dashboard.xlsx")

# ----------------------------------------------------------------------------
# Color palette - professional navy / teal / gold
# ----------------------------------------------------------------------------
NAVY = "1F3A5F"
NAVY_DARK = "13283F"
TEAL = "2EC4B6"
GOLD = "F2A541"
CORAL = "E76F51"
PURPLE = "6A4C93"
GREEN = "2A9D8F"
BLUE = "457B9D"
SLATE = "8D99AE"
PINK = "F4A6B7"
SAND = "C9CBA3"
RED = "E63946"
GRAY_BG = "F4F6F8"
GRAY_MID = "D9DEE4"
GRAY_TXT = "6B7280"
TEXT_DARK = "1F2933"
WHITE = "FFFFFF"

CAT_COLORS = [NAVY, TEAL, GOLD, CORAL, PURPLE, GREEN, BLUE, SLATE, PINK, SAND]

# ----------------------------------------------------------------------------
# Reference date for tenure / "as of" calculations (just after last data point)
# ----------------------------------------------------------------------------
AS_OF_DATE = dt.datetime(2026, 6, 1)

# ----------------------------------------------------------------------------
# Load source data
# ----------------------------------------------------------------------------
print("Loading CSV data...")
users = pd.read_csv(f"{DATA_DIR}/users.csv")
products = pd.read_csv(f"{DATA_DIR}/products.csv")
sessions = pd.read_csv(f"{DATA_DIR}/sessions.csv")
interactions = pd.read_csv(f"{DATA_DIR}/interactions.csv")
purchases = pd.read_csv(f"{DATA_DIR}/purchases.csv")
reviews = pd.read_csv(f"{DATA_DIR}/reviews.csv")

# Drop the long free-text product description (not used in any KPI / chart)
products = products.drop(columns=["product_description"])

# Parse dates
users["signup_date"] = pd.to_datetime(users["signup_date"])
products["date_added"] = pd.to_datetime(products["date_added"])
sessions["start_time"] = pd.to_datetime(sessions["start_time"])
interactions["timestamp"] = pd.to_datetime(interactions["timestamp"])
purchases["order_date"] = pd.to_datetime(purchases["order_date"])
reviews["review_date"] = pd.to_datetime(reviews["review_date"])

print(f"  users: {len(users):,}  products: {len(products):,}  sessions: {len(sessions):,}")
print(f"  interactions: {len(interactions):,}  purchases: {len(purchases):,}  reviews: {len(reviews):,}")

# ----------------------------------------------------------------------------
# Static dimension lists (orderings derived from the data, not "calculations")
# ----------------------------------------------------------------------------
CATEGORY_ORDER = (
    purchases.merge(products[["product_id", "category"]], on="product_id")
    .groupby("category")["total_amount"].sum()
    .sort_values(ascending=False)
    .index.tolist()
)
# Make sure every product category is represented even if it has zero sales
ALL_CATEGORIES = products["category"].unique().tolist()
for c in ALL_CATEGORIES:
    if c not in CATEGORY_ORDER:
        CATEGORY_ORDER.append(c)

COUNTRY_ORDER = (
    purchases.merge(users[["user_id", "country"]], on="user_id")
    .groupby("country")["total_amount"].sum()
    .sort_values(ascending=False)
    .index.tolist()
)
ALL_COUNTRIES = users["country"].unique().tolist()
for c in ALL_COUNTRIES:
    if c not in COUNTRY_ORDER:
        COUNTRY_ORDER.append(c)

LOYALTY_ORDER = ["Bronze", "Silver", "Gold", "Platinum"]
INCOME_ORDER = ["low", "medium", "high", "very_high"]
AGE_GROUP_ORDER = ["18-24", "25-34", "35-44", "45-54", "55+"]
GENDER_ORDER = users["gender"].value_counts().index.tolist()
DEVICE_ORDER = [d.title() for d in sessions["device_type"].value_counts().index.tolist()]
REFERRER_ORDER = sessions["referrer_source"].value_counts().index.tolist()

# Subcategories by revenue (53 total subcategories)
SUBCAT_ORDER = (
    purchases.merge(products[["product_id", "subcategory"]], on="product_id")
    .groupby("subcategory")["total_amount"].sum()
    .sort_values(ascending=False)
    .index.tolist()
)
# Make sure every product subcategory is represented even if it has zero sales
ALL_SUBCATEGORIES = products["subcategory"].unique().tolist()
for s in ALL_SUBCATEGORIES:
    if s not in SUBCAT_ORDER:
        SUBCAT_ORDER.append(s)

# Month spine for trend charts (executive / customer / product / reviews): Jan-2023 .. May-2026
MONTH_SPINE = pd.date_range("2023-01-01", "2026-05-01", freq="MS").to_pydatetime().tolist()


def _quarter_list(start_year, start_q, end_year, end_q):
    out, y, q = [], start_year, start_q
    while (y, q) <= (end_year, end_q):
        out.append(f"{y}-Q{q}")
        q += 1
        if q > 4:
            q, y = 1, y + 1
    return out


# Year / quarter spines used by the Year/Quarter/Month trend-view system
YEARS_4 = [2023, 2024, 2025, 2026]
QUARTERS_14 = _quarter_list(2023, 1, 2026, 2)         # 14 quarters, 2023-Q1 .. 2026-Q2
REVIEW_YEARS_5 = [2022, 2023, 2024, 2025, 2026]
REVIEW_QUARTERS_18 = _quarter_list(2022, 1, 2026, 2)  # 18 quarters, 2022-Q1 .. 2026-Q2

# Combined "Period" filter list: All Time + 4 years + 14 quarters + 41 months
PERIOD_MONTHS_TEXT = [d.strftime("%b-%Y") for d in MONTH_SPINE]
PERIOD_LIST = ["All Time"] + YEARS_4 + QUARTERS_14 + PERIOD_MONTHS_TEXT

# Other new dropdown lists
CUSTOMER_TYPE_LIST = ["All", "New", "Returning"]
SENTIMENT_LIST = ["All", "Positive", "Neutral", "Negative"]
TREND_VIEW_LIST = ["Year", "Quarter", "Month"]

print("Static dimension lists prepared.")
print("Category order:", CATEGORY_ORDER)
print("Country order (top 8):", COUNTRY_ORDER[:8])
print(f"Subcategories (all {len(SUBCAT_ORDER)}):", SUBCAT_ORDER[:10], "...")
print(f"Period list: {len(PERIOD_LIST)} entries")

# ----------------------------------------------------------------------------
# Workbook + shared styles
# ----------------------------------------------------------------------------
wb = Workbook()
wb.remove(wb.active)

THIN = Side(style="thin", color=GRAY_MID)
BORDER_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_BOTTOM = Border(bottom=Side(style="medium", color=NAVY))

FONT_TITLE = Font(name="Calibri", size=22, bold=True, color=WHITE)
FONT_SUBTITLE = Font(name="Calibri", size=12, color=WHITE)
FONT_SECTION = Font(name="Calibri", size=14, bold=True, color=NAVY)
FONT_TABLE_HEADER = Font(name="Calibri", size=10, bold=True, color=WHITE)
FONT_KPI_LABEL = Font(name="Calibri", size=10, bold=True, color=GRAY_TXT)
FONT_KPI_VALUE = Font(name="Calibri", size=20, bold=True, color=NAVY)
FONT_KPI_SUB = Font(name="Calibri", size=8, italic=True, color=GRAY_TXT)
FONT_BODY = Font(name="Calibri", size=10, color=TEXT_DARK)
FONT_BODY_BOLD = Font(name="Calibri", size=10, bold=True, color=TEXT_DARK)
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color=GRAY_TXT)

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_NAVY_DARK = PatternFill("solid", fgColor=NAVY_DARK)
FILL_TEAL = PatternFill("solid", fgColor=TEAL)
FILL_GOLD = PatternFill("solid", fgColor=GOLD)
FILL_CARD = PatternFill("solid", fgColor=WHITE)
FILL_GRAY_BG = PatternFill("solid", fgColor=GRAY_BG)
FILL_HEADER = PatternFill("solid", fgColor=NAVY)

ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_LEFT_TOP = Alignment(horizontal="left", vertical="top", wrap_text=True)
ALIGN_CENTER_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)

TABLE_STYLE = TableStyleInfo(
    name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
    showRowStripes=True, showColumnStripes=False,
)


def set_tab_color(ws, color):
    ws.sheet_properties.tabColor = color


def kill_gridlines(ws):
    ws.sheet_view.showGridLines = False


print("Workbook initialised. Color palette and styles ready.")

# ----------------------------------------------------------------------------
# Table name constants
# ----------------------------------------------------------------------------
TBL_USERS = "tbl_users"
TBL_PRODUCTS = "tbl_products"
TBL_SESSIONS = "tbl_sessions"
TBL_INTERACTIONS = "tbl_interactions"
TBL_PURCHASES = "tbl_purchases"
TBL_REVIEWS = "tbl_reviews"
TBL_ORDERS = "tbl_orders"
TBL_CUST = "tbl_cust_summary"

from openpyxl.workbook.defined_name import DefinedName

# ----------------------------------------------------------------------------
# Config sheet: as-of date + dropdown source lists (named ranges)
# ----------------------------------------------------------------------------
ws_cfg = wb.create_sheet("Config")
kill_gridlines(ws_cfg)
set_tab_color(ws_cfg, GRAY_MID)

ws_cfg["A1"] = "Workbook configuration & filter lists"
ws_cfg["A1"].font = FONT_SECTION
ws_cfg["A2"] = "Used internally by dashboard formulas and slicers. Not intended for manual editing."
ws_cfg["A2"].font = FONT_NOTE

ws_cfg["A4"] = "As-of date (used for tenure / recency calculations)"
ws_cfg["A4"].font = FONT_BODY_BOLD
ws_cfg["B4"] = AS_OF_DATE
ws_cfg["B4"].number_format = "yyyy-mm-dd"
wb.defined_names.add(DefinedName("AsOfDate", attr_text="Config!$B$4"))

def write_list(col_letter, header, values, name):
    ws_cfg[f"{col_letter}6"] = header
    ws_cfg[f"{col_letter}6"].font = FONT_BODY_BOLD
    for i, v in enumerate(values, start=7):
        ws_cfg[f"{col_letter}{i}"] = v
    rng = f"Config!${col_letter}$7:${col_letter}${6+len(values)}"
    wb.defined_names.add(DefinedName(name, attr_text=rng))
    return rng

write_list("A", "Period filter (Year / Quarter / Month)", PERIOD_LIST, "PeriodList")
write_list("B", "Category filter", ["All"] + CATEGORY_ORDER, "CategoryList")
write_list("C", "Loyalty tier filter", ["All"] + LOYALTY_ORDER, "LoyaltyList")
write_list("D", "Country filter (all 20)", ["All"] + COUNTRY_ORDER, "CountryList")
write_list("E", "Subcategory filter (all)", ["All"] + SUBCAT_ORDER, "SubcategoryList")
write_list("F", "Customer type filter", CUSTOMER_TYPE_LIST, "CustomerTypeList")
write_list("G", "Sentiment filter", SENTIMENT_LIST, "SentimentList")
write_list("H", "Trend view selector", TREND_VIEW_LIST, "TrendViewList")

for col in "ABCDEFGH":
    ws_cfg.column_dimensions[col].width = 22

print("Config sheet created with named ranges: AsOfDate, PeriodList, CategoryList, LoyaltyList, "
      "CountryList, SubcategoryList, CustomerTypeList, SentimentList, TrendViewList")

# ----------------------------------------------------------------------------
# Structured "this row" reference resolver
# ----------------------------------------------------------------------------
# Formula templates below are written using Excel's structured-reference
# "this row" syntax, e.g. "=YEAR([@order_date])". openpyxl writes this text
# verbatim into <f> elements, but Excel does not accept a bare [@col]
# reference written this way - on load it silently rewrites the formula to
# "=YEAR(#REF!)" (a real #REF! error, t="e"), which then cascades into every
# downstream SUMIFS/COUNTIFS/XLOOKUP that reads that column. To avoid this,
# every [@colname] is resolved here to a plain relative cell reference
# (e.g. "J5") for the row currently being written, which is the
# "this row, this column" equivalent and loads cleanly in Excel.
AT_REF_RE = re.compile(r"\[@\[?([A-Za-z0-9_]+)\]?\]")


def _resolve_at_refs(formula_text, col_letter_map, row):
    def repl(m):
        return f"{col_letter_map[m.group(1)]}{row}"
    return AT_REF_RE.sub(repl, formula_text)


# ----------------------------------------------------------------------------
# Filter-match formula fragments (Period / dimension), used inside SUMPRODUCT
# ----------------------------------------------------------------------------
# `period_type_name` etc. are named ranges from Calc_Filters (e.g. EX_PeriodType,
# EX_PeriodYear, EX_PeriodQuarter, EX_PeriodMonth). `year_col`/`quarter_col`/
# `month_col` are the matching tbl_x[order_year]/[order_quarter]/[order_month]
# style column references for the table being summed.
def date_match_expr(period_type_name, period_year_name, period_quarter_name,
                     period_month_name, year_col, quarter_col, month_col):
    # NOTE: deliberately avoids IF() with a table-column reference as a branch -
    # Excel silently rewrites e.g. `IF(cond, tbl[col]=x, ...)` to
    # `IF(cond, tbl[@col]=x, ...)` on load (the "implicit intersection" @
    # operator), which collapses the whole-column array to a single cell and
    # breaks the Year/Quarter/Month period filters. The additive form below
    # uses table-column references only as direct operands of */+, which
    # Excel leaves untouched.
    return (f'(({period_type_name}="All")'
            f'+(({period_type_name}="Year")*({year_col}={period_year_name}))'
            f'+(({period_type_name}="Quarter")*({quarter_col}={period_quarter_name}))'
            f'+(({period_type_name}="Month")*({month_col}={period_month_name})))')


# "All"-aware dimension match: 1 when the filter is "All" or the row's
# dimension column equals the filter value, else 0.
def dim_match_expr(filter_name, col):
    return f'(({col}={filter_name})+({filter_name}="All"))'


# ----------------------------------------------------------------------------
# Generic data-sheet builder
# ----------------------------------------------------------------------------

def build_data_sheet(name, df, table_name, formula_cols=None, col_formats=None,
                      col_widths=None, header_height=32, tab_color=None):
    """Write `df` plus any formula-derived columns as a styled Excel Table.

    formula_cols: list of dicts {name, formula: f(excel_row)->str, format, width}
    col_formats: {column_name: number_format} for original df columns
    col_widths:  {column_name: width} for any column (original or formula)
    """
    ws = wb.create_sheet(name)
    kill_gridlines(ws)
    if tab_color:
        set_tab_color(ws, tab_color)

    formula_cols = formula_cols or []
    headers = list(df.columns) + [f["name"] for f in formula_cols]
    col_letter_map = {h: get_column_letter(j) for j, h in enumerate(headers, start=1)}

    for j, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=j, value=h)
        c.font = FONT_TABLE_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER_WRAP
        c.border = BORDER_ALL
    ws.row_dimensions[1].height = header_height

    n = len(df)
    df_clean = df.where(pd.notnull(df), None)
    for i, row in enumerate(df_clean.itertuples(index=False, name=None), start=2):
        full_row = list(row)
        for f in formula_cols:
            full_row.append(_resolve_at_refs(f["formula"](i), col_letter_map, i))
        ws.append(full_row)

    col_formats = col_formats or {}
    for j, colname in enumerate(df.columns, start=1):
        fmt = col_formats.get(colname)
        if fmt:
            for r in range(2, n + 2):
                ws.cell(row=r, column=j).number_format = fmt

    base = len(df.columns)
    for j, f in enumerate(formula_cols, start=base + 1):
        fmt = f.get("format")
        if fmt:
            for r in range(2, n + 2):
                ws.cell(row=r, column=j).number_format = fmt

    last_col = get_column_letter(len(headers))
    tbl = Table(displayName=table_name, ref=f"A1:{last_col}{n + 1}")
    tbl.tableStyleInfo = TABLE_STYLE
    ws.add_table(tbl)

    col_widths = col_widths or {}
    for j, colname in enumerate(headers, start=1):
        ws.column_dimensions[get_column_letter(j)].width = col_widths.get(colname, 13)

    ws.freeze_panes = "A2"
    return ws


print("Generic data-sheet builder ready.")

# ----------------------------------------------------------------------------
# Data_Products
# ----------------------------------------------------------------------------
n_products = len(products)
last_prod_row = n_products + 1
REV_COL = get_column_letter(len(products.columns) + 2)  # "revenue" column letter

# Period+Country match fragments for tbl_purchases, driven by the Product &
# Revenue dashboard's filters (named ranges defined on Calc_Filters)
_pr_date_match = date_match_expr(
    "PR_PeriodType", "PR_PeriodYear", "PR_PeriodQuarter", "PR_PeriodMonth",
    "tbl_purchases[order_year]", "tbl_purchases[order_quarter]", "tbl_purchases[order_month]")
_pr_country_match = dim_match_expr("PR_Country", "tbl_purchases[country]")

products_formula_cols = [
    {"name": "units_sold", "format": "#,##0",
     "formula": lambda r: f"=SUMIFS(tbl_purchases[quantity],tbl_purchases[product_id],[@product_id])"},
    {"name": "revenue", "format": "$#,##0.00",
     "formula": lambda r: f"=SUMIFS(tbl_purchases[total_amount],tbl_purchases[product_id],[@product_id])"},
    {"name": "orders_count", "format": "#,##0",
     "formula": lambda r: f"=COUNTIFS(tbl_purchases[product_id],[@product_id])"},
    {"name": "total_views", "format": "#,##0",
     "formula": lambda r: f'=COUNTIFS(tbl_interactions[product_id],[@product_id],tbl_interactions[interaction_type],"view")'},
    {"name": "total_add_to_cart", "format": "#,##0",
     "formula": lambda r: f'=COUNTIFS(tbl_interactions[product_id],[@product_id],tbl_interactions[interaction_type],"add_to_cart")'},
    {"name": "view_to_cart_rate", "format": "0.0%",
     "formula": lambda r: f"=IFERROR([@total_add_to_cart]/[@total_views],0)"},
    {"name": "cart_to_purchase_rate", "format": "0.0%",
     "formula": lambda r: f"=IFERROR([@units_sold]/[@total_add_to_cart],0)"},
    {"name": "view_to_purchase_rate", "format": "0.0%",
     "formula": lambda r: f"=IFERROR([@units_sold]/[@total_views],0)"},
    {"name": "review_count_actual", "format": "#,##0",
     "formula": lambda r: f"=COUNTIFS(tbl_reviews[product_id],[@product_id])"},
    {"name": "avg_review_rating", "format": "0.00",
     "formula": lambda r: f'=IFERROR(AVERAGEIFS(tbl_reviews[rating],tbl_reviews[product_id],[@product_id]),"")'},
    {"name": "revenue_rank", "format": "#,##0",
     "formula": lambda r: f"=RANK({REV_COL}{r},${REV_COL}$2:${REV_COL}${last_prod_row},0)+COUNTIF(${REV_COL}$2:{REV_COL}{r},{REV_COL}{r})-1"},
    {"name": "period_revenue", "format": "$#,##0.00",
     "formula": lambda r: (f"=SUMPRODUCT(({_pr_date_match})*{_pr_country_match}"
                            f"*(tbl_purchases[product_id]=[@product_id])*tbl_purchases[total_amount])")},
    {"name": "period_units", "format": "#,##0",
     "formula": lambda r: (f"=SUMPRODUCT(({_pr_date_match})*{_pr_country_match}"
                            f"*(tbl_purchases[product_id]=[@product_id])*tbl_purchases[quantity])")},
    {"name": "period_orders", "format": "#,##0",
     "formula": lambda r: (f"=SUMPRODUCT(({_pr_date_match})*{_pr_country_match}"
                            f"*(tbl_purchases[product_id]=[@product_id]))")},
    {"name": "period_revenue_for_rank", "format": "$#,##0.00",
     "formula": lambda r: (f"=[@period_revenue]*{dim_match_expr('PR_Category', '[@category]')}"
                            f"*{dim_match_expr('PR_Subcategory', '[@subcategory]')}")},
    {"name": "period_revenue_rank", "format": "0",
     "formula": lambda r: ("=RANK(Y{0},$Y$2:$Y${1},0)+COUNTIF($Y$2:Y{0},Y{0})-1"
                            .format(r, last_prod_row))},
]

ws_products = build_data_sheet(
    "Data_Products", products, TBL_PRODUCTS,
    formula_cols=products_formula_cols,
    col_formats={"price": "$#,##0.00", "rating_avg": "0.00", "date_added": "yyyy-mm-dd"},
    col_widths={"product_id": 12, "product_name": 34, "category": 18, "subcategory": 16,
                 "brand": 14, "price": 10, "rating_avg": 10, "review_count": 10,
                 "stock_quantity": 10, "date_added": 12, "period_revenue": 14,
                 "period_units": 12, "period_orders": 12, "period_revenue_for_rank": 16,
                 "period_revenue_rank": 14},
)
print(f"Data_Products written: {n_products} rows")

# ----------------------------------------------------------------------------
# Data_Users
# ----------------------------------------------------------------------------
n_users = len(users)

users_formula_cols = [
    {"name": "age_group", "format": None,
     "formula": lambda r: '=IF([@age]<25,"18-24",IF([@age]<35,"25-34",IF([@age]<45,"35-44",IF([@age]<55,"45-54","55+"))))'},
    {"name": "signup_year", "format": "0",
     "formula": lambda r: "=YEAR([@signup_date])"},
    {"name": "signup_month", "format": "mmm-yyyy",
     "formula": lambda r: "=DATE(YEAR([@signup_date]),MONTH([@signup_date]),1)"},
    {"name": "tenure_days", "format": "#,##0",
     "formula": lambda r: "=AsOfDate-[@signup_date]"},
    {"name": "is_customer", "format": None,
     "formula": lambda r: '=IF(COUNTIF(tbl_purchases[user_id],[@user_id])>0,"Yes","No")'},
]

ws_users = build_data_sheet(
    "Data_Users", users, TBL_USERS,
    formula_cols=users_formula_cols,
    col_formats={"signup_date": "yyyy-mm-dd"},
    col_widths={"user_id": 12, "age": 8, "gender": 16, "country": 10, "city": 18,
                 "signup_date": 12, "income_level": 12, "preferred_category": 20,
                 "loyalty_tier": 12, "age_group": 10, "tenure_days": 11, "is_customer": 11},
)
print(f"Data_Users written: {n_users} rows")

# ----------------------------------------------------------------------------
# Data_Sessions
# ----------------------------------------------------------------------------
n_sessions = len(sessions)

sessions_formula_cols = [
    {"name": "session_year", "format": "0", "formula": lambda r: "=YEAR([@start_time])"},
    {"name": "session_quarter", "format": None,
     "formula": lambda r: '=YEAR([@start_time])&"-Q"&ROUNDUP(MONTH([@start_time])/3,0)'},
    {"name": "session_month", "format": "mmm-yyyy",
     "formula": lambda r: "=DATE(YEAR([@start_time]),MONTH([@start_time]),1)"},
    {"name": "country", "format": None,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[country])"},
]

ws_sessions = build_data_sheet(
    "Data_Sessions", sessions, TBL_SESSIONS,
    formula_cols=sessions_formula_cols,
    col_formats={"start_time": "yyyy-mm-dd hh:mm:ss"},
    col_widths={"session_id": 12, "user_id": 12, "start_time": 19, "device_type": 12,
                 "referrer_source": 16, "is_converted": 12, "session_quarter": 11,
                 "country": 10},
)
print(f"Data_Sessions written: {n_sessions} rows")

# ----------------------------------------------------------------------------
# Data_Purchases
# ----------------------------------------------------------------------------
n_purchases = len(purchases)

purchases_formula_cols = [
    {"name": "category", "format": None,
     "formula": lambda r: "=XLOOKUP([@product_id],tbl_products[product_id],tbl_products[category])"},
    {"name": "subcategory", "format": None,
     "formula": lambda r: "=XLOOKUP([@product_id],tbl_products[product_id],tbl_products[subcategory])"},
    {"name": "brand", "format": None,
     "formula": lambda r: "=XLOOKUP([@product_id],tbl_products[product_id],tbl_products[brand])"},
    {"name": "country", "format": None,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[country])"},
    {"name": "order_year", "format": "0", "formula": lambda r: "=YEAR([@order_date])"},
    {"name": "order_quarter", "format": None,
     "formula": lambda r: '=YEAR([@order_date])&"-Q"&ROUNDUP(MONTH([@order_date])/3,0)'},
    {"name": "order_month", "format": "mmm-yyyy",
     "formula": lambda r: "=DATE(YEAR([@order_date]),MONTH([@order_date]),1)"},
]

ws_purchases = build_data_sheet(
    "Data_Purchases", purchases, TBL_PURCHASES,
    formula_cols=purchases_formula_cols,
    col_formats={"order_date": "yyyy-mm-dd hh:mm:ss", "unit_price": "$#,##0.00",
                  "total_amount": "$#,##0.00"},
    col_widths={"purchase_id": 12, "order_id": 12, "user_id": 12, "product_id": 12,
                 "session_id": 12, "interaction_id": 12, "quantity": 9, "unit_price": 11,
                 "total_amount": 12, "order_date": 19, "category": 18, "subcategory": 16,
                 "brand": 14, "country": 10, "order_quarter": 11},
)
print(f"Data_Purchases written: {n_purchases} rows")

# ----------------------------------------------------------------------------
# Data_Reviews
# ----------------------------------------------------------------------------
n_reviews = len(reviews)

reviews_formula_cols = [
    {"name": "sentiment", "format": None,
     "formula": lambda r: '=IF([@rating]<=2,"Negative",IF([@rating]=3,"Neutral","Positive"))'},
    {"name": "review_year", "format": "0", "formula": lambda r: "=YEAR([@review_date])"},
    {"name": "review_quarter", "format": None,
     "formula": lambda r: '=YEAR([@review_date])&"-Q"&ROUNDUP(MONTH([@review_date])/3,0)'},
    {"name": "review_month", "format": "mmm-yyyy",
     "formula": lambda r: "=DATE(YEAR([@review_date]),MONTH([@review_date]),1)"},
    {"name": "review_word_count", "format": "#,##0",
     "formula": lambda r: ('=IF(TRIM([@review_text])="",0,LEN(TRIM([@review_text]))'
                            '-LEN(SUBSTITUTE(TRIM([@review_text])," ",""))+1)')},
    {"name": "category", "format": None,
     "formula": lambda r: "=XLOOKUP([@product_id],tbl_products[product_id],tbl_products[category])"},
]

ws_reviews = build_data_sheet(
    "Data_Reviews", reviews, TBL_REVIEWS,
    formula_cols=reviews_formula_cols,
    col_formats={"review_date": "yyyy-mm-dd"},
    col_widths={"review_id": 12, "user_id": 12, "product_id": 12, "purchase_id": 12,
                 "rating": 8, "title": 28, "review_text": 60, "review_date": 12,
                 "sentiment": 11, "category": 18, "review_quarter": 11},
)
print(f"Data_Reviews written: {n_reviews} rows")

# ----------------------------------------------------------------------------
# Data_Interactions  (largest table - 100k rows, no formula columns)
# ----------------------------------------------------------------------------
n_interactions = len(interactions)

ws_interactions = build_data_sheet(
    "Data_Interactions", interactions, TBL_INTERACTIONS,
    formula_cols=None,
    col_formats={"timestamp": "yyyy-mm-dd hh:mm:ss"},
    col_widths={"interaction_id": 12, "user_id": 12, "product_id": 12, "session_id": 12,
                 "interaction_type": 16, "timestamp": 19, "dwell_time_ms": 13},
)
print(f"Data_Interactions written: {n_interactions} rows")

for ws in (ws_products, ws_users, ws_sessions, ws_purchases, ws_reviews, ws_interactions):
    set_tab_color(ws, GRAY_MID)

print("All Data_ sheets written.")


# ----------------------------------------------------------------------------
# Generic helper: write a small "calc" table (static key column + Excel formula
# columns) and register it as an Excel Table.
# ----------------------------------------------------------------------------
def write_calc_table(ws, start_row, start_col, table_name, n_rows, columns):
    """columns: list of dicts with 'name' and either 'values' (static list,
    length n_rows) or 'formula' (callable(excel_row)->str). Optional 'format'
    and 'width' keys."""
    header_row = start_row
    first_data_row = start_row + 1
    last_data_row = start_row + n_rows
    col_letter_map = {col["name"]: get_column_letter(start_col + j) for j, col in enumerate(columns)}
    for j, col in enumerate(columns):
        c = ws.cell(row=header_row, column=start_col + j, value=col["name"])
        c.font = FONT_TABLE_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER_WRAP
        c.border = BORDER_ALL
    for i in range(n_rows):
        r = first_data_row + i
        for j, col in enumerate(columns):
            if "values" in col:
                val = col["values"][i]
            else:
                val = _resolve_at_refs(col["formula"](r), col_letter_map, r)
            cell = ws.cell(row=r, column=start_col + j, value=val)
            if col.get("format"):
                cell.number_format = col["format"]
    first_col_letter = get_column_letter(start_col)
    last_col_letter = get_column_letter(start_col + len(columns) - 1)
    ref = f"{first_col_letter}{header_row}:{last_col_letter}{last_data_row}"
    tbl = Table(displayName=table_name, ref=ref)
    tbl.tableStyleInfo = TABLE_STYLE
    ws.add_table(tbl)
    for j, col in enumerate(columns):
        ws.column_dimensions[get_column_letter(start_col + j)].width = col.get("width", 13)
    return {"header_row": header_row, "first_data_row": first_data_row,
            "last_data_row": last_data_row, "first_col": start_col,
            "last_col": start_col + len(columns) - 1, "ref": ref}


def section_title(ws, cell, text, subtitle=None):
    c = ws[cell]
    c.value = text
    c.font = FONT_SECTION
    if subtitle:
        row, col = c.row, c.column
        c2 = ws.cell(row=row + 1, column=col, value=subtitle)
        c2.font = FONT_NOTE


# ----------------------------------------------------------------------------
# Year / Quarter / Month switchable trend block
# ----------------------------------------------------------------------------
def build_trend_block(ws, anchor_row, anchor_col, title, subtitle, metrics, trendview_name,
                       years=YEARS_4, quarters=QUARTERS_14, months=MONTH_SPINE):
    """Builds a Year/Quarter/Month trend system at (anchor_row, anchor_col).

    `metrics` is a list of dicts: {name, format, year_fn(year)->str,
    quarter_fn(quarter_text)->str, month_fn(month_date)->str}, each fn
    returning a complete "=..." formula for that period's value.

    Writes three source tables (Yearly / Quarterly / Monthly, to the right)
    and one fixed-width "Active" table (label + one column per metric, sized
    to `months`) whose cells switch between the source tables via
    `trendview_name` ("Year"/"Quarter"/"Month"), NA()-padding any rows beyond
    a source table's length so charts referencing the Active table skip them.

    Returns the Active table's bounds for building chart Reference()s:
    {header_row, first_row, last_row, label_col, first_val_col, last_val_col}.
    """
    n_metrics = len(metrics)
    n_months = len(months)
    section_title(ws, ws.cell(row=anchor_row, column=anchor_col).coordinate, title, subtitle)

    active_header_row = anchor_row + 2
    active_first_row = active_header_row + 1
    active_last_row = active_first_row + n_months - 1
    active_label_col = anchor_col
    active_first_val_col = anchor_col + 1

    src_col = anchor_col + n_metrics + 2
    yearly_header_row = active_header_row
    yearly_first_row = yearly_header_row + 1
    yearly_last_row = yearly_first_row + len(years) - 1

    quarterly_header_row = yearly_last_row + 2
    quarterly_first_row = quarterly_header_row + 1
    quarterly_last_row = quarterly_first_row + len(quarters) - 1

    monthly_header_row = quarterly_last_row + 2
    monthly_first_row = monthly_header_row + 1
    monthly_last_row = monthly_first_row + n_months - 1

    headers = ["Period"] + [m["name"] for m in metrics]
    for hr, lbl, col0 in [
        (active_header_row, "Active (driven by TrendView)", active_label_col),
        (yearly_header_row, "Yearly", src_col),
        (quarterly_header_row, "Quarterly", src_col),
        (monthly_header_row, "Monthly", src_col),
    ]:
        ws.cell(row=hr - 1, column=col0, value=lbl).font = FONT_NOTE
        for j, h in enumerate(headers):
            c = ws.cell(row=hr, column=col0 + j, value=h)
            c.font = FONT_TABLE_HEADER
            c.fill = FILL_HEADER
            c.alignment = ALIGN_CENTER_WRAP
            c.border = BORDER_ALL

    def _write_source_row(r, label_val, label_fmt, fn_key):
        lc = ws.cell(row=r, column=src_col, value=label_val)
        if label_fmt:
            lc.number_format = label_fmt
        lc.border = BORDER_ALL
        for j, m in enumerate(metrics):
            cell = ws.cell(row=r, column=src_col + 1 + j, value=m[fn_key](label_val))
            cell.number_format = m["format"]
            cell.border = BORDER_ALL

    for i, year in enumerate(years):
        _write_source_row(yearly_first_row + i, year, "0", "year_fn")
    for i, q in enumerate(quarters):
        _write_source_row(quarterly_first_row + i, q, None, "quarter_fn")
    for i, month in enumerate(months):
        _write_source_row(monthly_first_row + i, month, "mmm-yyyy", "month_fn")

    sc = get_column_letter(src_col)
    for i in range(n_months):
        r = active_first_row + i
        year_label = (f'TEXT(INDEX(${sc}${yearly_first_row}:${sc}${yearly_last_row},{i + 1}),"0")'
                      if i < len(years) else '""')
        quarter_label = (f'INDEX(${sc}${quarterly_first_row}:${sc}${quarterly_last_row},{i + 1})'
                         if i < len(quarters) else '""')
        # NOTE: do not build this label with a "...yyyy..." number-format
        # code (either via TEXT(date,"mmm-yyyy") or a date cell formatted
        # "mmm-yyyy") -- on some Excel locales the "yyyy" token isn't
        # substituted and renders literally (e.g. "нояб-yyyy"), both in
        # TEXT() and in chart category-axis labels. Concatenating
        # TEXT(date,"mmm") (locale-translated month, works fine) with the
        # numeric YEAR() avoids any "yyyy" token and renders correctly
        # everywhere, e.g. "Jan-2023" / "янв-2023".
        month_date = f'INDEX(${sc}${monthly_first_row}:${sc}${monthly_last_row},{i + 1})'
        month_label = f'TEXT({month_date},"mmm")&"-"&YEAR({month_date})'
        label_formula = (f'=IF({trendview_name}="Year",{year_label},'
                         f'IF({trendview_name}="Quarter",{quarter_label},{month_label}))')
        lc = ws.cell(row=r, column=active_label_col, value=label_formula)
        lc.border = BORDER_ALL

        for j, m in enumerate(metrics):
            vc = get_column_letter(src_col + 1 + j)
            year_val = (f'INDEX(${vc}${yearly_first_row}:${vc}${yearly_last_row},{i + 1})'
                       if i < len(years) else "NA()")
            quarter_val = (f'INDEX(${vc}${quarterly_first_row}:${vc}${quarterly_last_row},{i + 1})'
                           if i < len(quarters) else "NA()")
            month_val = f'INDEX(${vc}${monthly_first_row}:${vc}${monthly_last_row},{i + 1})'
            val_formula = (f'=IF({trendview_name}="Year",{year_val},'
                           f'IF({trendview_name}="Quarter",{quarter_val},{month_val}))')
            cell = ws.cell(row=r, column=active_first_val_col + j, value=val_formula)
            cell.number_format = m["format"]
            cell.border = BORDER_ALL

    return {
        "header_row": active_header_row,
        "first_row": active_first_row,
        "last_row": active_last_row,
        "label_col": active_label_col,
        "first_val_col": active_first_val_col,
        "last_val_col": active_first_val_col + n_metrics - 1,
    }


# ============================================================================
# CALC_ORDERS  -- order-level fact table (one row per unique order_id)
# ============================================================================
order_ids_sorted = (
    purchases.groupby("order_id")["order_date"].min().sort_values().index.tolist()
)
n_orders = len(order_ids_sorted)
last_order_row = 1 + n_orders  # header is row 1

ws_orders = wb.create_sheet("Calc_Orders")
kill_gridlines(ws_orders)
set_tab_color(ws_orders, SLATE)

section_title(ws_orders, "A1", "Calc – Orders (order-level fact table)",
              "One row per order_id. All metrics are live Excel formulas referencing the Data_ tables.")

# Column letters (1-indexed positions within the table, starting at column A)
#  1 order_id  2 order_date  3 order_year  4 order_month  5 order_quarter
#  6 order_total  7 total_units  8 user_id  9 country  10 loyalty_tier
#  11 income_level  12 gender  13 age  14 age_group  15 signup_date
#  16 order_seq  17 is_repeat_order  18 customer_type
ORD_USERID_COL = "H"
ORD_DATE_COL = "B"

orders_columns = [
    {"name": "order_id", "values": order_ids_sorted, "width": 13},
    {"name": "order_date", "format": "yyyy-mm-dd hh:mm:ss", "width": 19,
     "formula": lambda r: "=MINIFS(tbl_purchases[order_date],tbl_purchases[order_id],[@order_id])"},
    {"name": "order_year", "format": "0", "width": 10,
     "formula": lambda r: "=YEAR([@order_date])"},
    {"name": "order_month", "format": "mmm-yyyy", "width": 11,
     "formula": lambda r: "=DATE(YEAR([@order_date]),MONTH([@order_date]),1)"},
    {"name": "order_quarter", "width": 11,
     "formula": lambda r: '=YEAR([@order_date])&"-Q"&ROUNDUP(MONTH([@order_date])/3,0)'},
    {"name": "order_total", "format": "$#,##0.00", "width": 12,
     "formula": lambda r: "=SUMIFS(tbl_purchases[total_amount],tbl_purchases[order_id],[@order_id])"},
    {"name": "total_units", "format": "#,##0", "width": 11,
     "formula": lambda r: "=SUMIFS(tbl_purchases[quantity],tbl_purchases[order_id],[@order_id])"},
    {"name": "user_id", "width": 13,
     "formula": lambda r: "=XLOOKUP([@order_id],tbl_purchases[order_id],tbl_purchases[user_id])"},
    {"name": "country", "width": 10,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[country])"},
    {"name": "loyalty_tier", "width": 12,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[loyalty_tier])"},
    {"name": "income_level", "width": 12,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[income_level])"},
    {"name": "gender", "width": 16,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[gender])"},
    {"name": "age", "format": "0", "width": 8,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[age])"},
    {"name": "age_group", "width": 10,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[age_group])"},
    {"name": "signup_date", "format": "yyyy-mm-dd", "width": 12,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[signup_date])"},
    {"name": "order_seq", "format": "0", "width": 10,
     "formula": lambda r: (f"=COUNTIFS(${ORD_USERID_COL}$2:${ORD_USERID_COL}{r},{ORD_USERID_COL}{r},"
                            f"${ORD_DATE_COL}$2:${ORD_DATE_COL}{r},\"<=\"&{ORD_DATE_COL}{r})")},
    {"name": "is_repeat_order", "format": "0", "width": 12,
     "formula": lambda r: "=IF([@order_seq]>1,1,0)"},
    {"name": "customer_type", "width": 12,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_cust_summary[user_id],tbl_cust_summary[customer_type])"},
]

orders_meta = write_calc_table(ws_orders, 3, 1, TBL_ORDERS, n_orders, orders_columns)
ws_orders.freeze_panes = "A4"
print(f"Calc_Orders written: {n_orders} unique orders")

# ----------------------------------------------------------------------------
# CALC_FILTERS -- period classification + forward-declared dashboard filter
# named ranges (EX_*, CA_*, PR_*, RV_*)
# ----------------------------------------------------------------------------
ws_filters = wb.create_sheet("Calc_Filters")
kill_gridlines(ws_filters)
set_tab_color(ws_filters, SLATE)

section_title(ws_filters, "A1", "Calc - Filters (period classification)",
              "Classifies each dashboard's Period dropdown into Year / Quarter / Month "
              "for use in SUMPRODUCT date-match formulas. Do not edit directly.")

filter_header_row = 3
filter_first_row = 4
FILTER_DASHBOARDS = [
    ("EX", "Executive Overview"),
    ("CA", "Customer Analytics"),
    ("PR", "Product & Revenue"),
    ("RV", "Reviews & Sentiment"),
]
filters_headers = ["Dashboard", "Period (raw)", "PeriodType", "PeriodYear", "PeriodQuarter", "PeriodMonth"]
for j, h in enumerate(filters_headers):
    c = ws_filters.cell(row=filter_header_row, column=1 + j, value=h)
    c.font = FONT_TABLE_HEADER
    c.fill = FILL_HEADER
    c.alignment = ALIGN_CENTER_WRAP
    c.border = BORDER_ALL

for i, (pfx, sheet_name) in enumerate(FILTER_DASHBOARDS):
    r = filter_first_row + i
    ws_filters.cell(row=r, column=1, value=sheet_name).border = BORDER_ALL
    cells = {
        "B": (f"={pfx}_Period", None),
        "C": (f'=IF({pfx}_Period="All Time","All",IF(LEN({pfx}_Period)=4,"Year",'
              f'IF(LEN({pfx}_Period)=7,"Quarter","Month")))', None),
        "D": (f"=IFERROR(VALUE({pfx}_Period),0)", "0"),
        "E": (f"={pfx}_Period", None),
        # Locale-independent month parsing: DATEVALUE("01-"&Period) (e.g. "01-May-2024")
        # fails under non-English Excel locales because DATEVALUE's month-name
        # recognition depends on the regional language, not the text itself.
        # MATCH against an explicit English abbreviation list avoids that.
        "F": (f'=IFERROR(DATE(VALUE(RIGHT({pfx}_Period,4)),'
              f'MATCH(LEFT({pfx}_Period,3),'
              f'{{"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"}},0),1),'
              f'DATE(1900,1,1))', "yyyy-mm-dd"),
    }
    for col, (formula, fmt) in cells.items():
        cell = ws_filters[f"{col}{r}"]
        cell.value = formula
        cell.border = BORDER_ALL
        if fmt:
            cell.number_format = fmt

for col, w in zip("ABCDEF", (20, 14, 12, 12, 14, 14)):
    ws_filters.column_dimensions[col].width = w
ws_filters.freeze_panes = "A4"

# Raw filter cells live on each dashboard's filter panel (built later in this
# script); Calc_Filters!C:F above derive the Period classification from them.
FILTER_NAMED_RANGES = {
    # Executive Overview
    "EX_Period":        "'Executive Overview'!$B$5",
    "EX_Category":      "'Executive Overview'!$D$5",
    "EX_Country":       "'Executive Overview'!$F$5",
    "EX_TrendView":     "'Executive Overview'!$H$5",
    "EX_PeriodType":    "Calc_Filters!$C$4",
    "EX_PeriodYear":    "Calc_Filters!$D$4",
    "EX_PeriodQuarter": "Calc_Filters!$E$4",
    "EX_PeriodMonth":   "Calc_Filters!$F$4",
    # Customer Analytics
    "CA_Period":        "'Customer Analytics'!$B$5",
    "CA_CustomerType":  "'Customer Analytics'!$D$5",
    "CA_Country":       "'Customer Analytics'!$F$5",
    "CA_TrendView":     "'Customer Analytics'!$H$5",
    "CA_PeriodType":    "Calc_Filters!$C$5",
    "CA_PeriodYear":    "Calc_Filters!$D$5",
    "CA_PeriodQuarter": "Calc_Filters!$E$5",
    "CA_PeriodMonth":   "Calc_Filters!$F$5",
    # Product & Revenue
    "PR_Period":        "'Product & Revenue'!$B$5",
    "PR_Category":      "'Product & Revenue'!$D$5",
    "PR_Subcategory":   "'Product & Revenue'!$F$5",
    "PR_Country":       "'Product & Revenue'!$H$5",
    "PR_TrendView":     "'Product & Revenue'!$J$5",
    "PR_PeriodType":    "Calc_Filters!$C$6",
    "PR_PeriodYear":    "Calc_Filters!$D$6",
    "PR_PeriodQuarter": "Calc_Filters!$E$6",
    "PR_PeriodMonth":   "Calc_Filters!$F$6",
    # Reviews & Sentiment
    "RV_Period":        "'Reviews & Sentiment'!$B$5",
    "RV_Category":      "'Reviews & Sentiment'!$D$5",
    "RV_Sentiment":     "'Reviews & Sentiment'!$F$5",
    "RV_TrendView":     "'Reviews & Sentiment'!$H$5",
    "RV_PeriodType":    "Calc_Filters!$C$7",
    "RV_PeriodYear":    "Calc_Filters!$D$7",
    "RV_PeriodQuarter": "Calc_Filters!$E$7",
    "RV_PeriodMonth":   "Calc_Filters!$F$7",
}
for _name, _ref in FILTER_NAMED_RANGES.items():
    wb.defined_names.add(DefinedName(_name, attr_text=_ref))

print(f"Calc_Filters sheet + {len(FILTER_NAMED_RANGES)} filter named ranges declared.")

# ============================================================================
# CALC_CUSTOMERS -- customer-level summary table + segmentation analyses
# ============================================================================
customer_ids_sorted = (
    purchases.groupby("user_id")["order_date"].min().sort_values().index.tolist()
)
n_cust = len(customer_ids_sorted)

ws_cust = wb.create_sheet("Calc_Customers")
kill_gridlines(ws_cust)
set_tab_color(ws_cust, SLATE)

section_title(ws_cust, "A1", "Calc – Customers (customer-level summary & segmentation)",
              "One row per purchasing customer (user_id), plus segmentation roll-ups used by the Customer Analytics dashboard.")

cust_header_row = 3
cust_first_row = 4
cust_last_row = cust_first_row + n_cust - 1
TOTREV_COL = "J"  # total_revenue column letter within tbl_cust_summary

# Period+Country+CustomerType match fragments for tbl_orders, driven by the
# Customer Analytics dashboard's filters (named ranges defined on Calc_Filters)
_ca_date_match = date_match_expr(
    "CA_PeriodType", "CA_PeriodYear", "CA_PeriodQuarter", "CA_PeriodMonth",
    "tbl_orders[order_year]", "tbl_orders[order_quarter]", "tbl_orders[order_month]")
_ca_country_match = dim_match_expr("CA_Country", "tbl_orders[country]")
_ca_customertype_match = dim_match_expr("CA_CustomerType", "tbl_orders[customer_type]")

cust_columns = [
    {"name": "user_id", "values": customer_ids_sorted, "width": 13},
    {"name": "country", "width": 10,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[country])"},
    {"name": "loyalty_tier", "width": 12,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[loyalty_tier])"},
    {"name": "income_level", "width": 12,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[income_level])"},
    {"name": "gender", "width": 16,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[gender])"},
    {"name": "age_group", "width": 10,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[age_group])"},
    {"name": "signup_date", "format": "yyyy-mm-dd", "width": 12,
     "formula": lambda r: "=XLOOKUP([@user_id],tbl_users[user_id],tbl_users[signup_date])"},
    {"name": "signup_year", "format": "0", "width": 10,
     "formula": lambda r: "=YEAR([@signup_date])"},
    {"name": "total_orders", "format": "#,##0", "width": 11,
     "formula": lambda r: "=COUNTIFS(tbl_orders[user_id],[@user_id])"},
    {"name": "total_revenue", "format": "$#,##0.00", "width": 13,
     "formula": lambda r: "=SUMIFS(tbl_orders[order_total],tbl_orders[user_id],[@user_id])"},
    {"name": "total_units", "format": "#,##0", "width": 11,
     "formula": lambda r: "=SUMIFS(tbl_orders[total_units],tbl_orders[user_id],[@user_id])"},
    {"name": "avg_order_value", "format": "$#,##0.00", "width": 13,
     "formula": lambda r: "=IFERROR([@total_revenue]/[@total_orders],0)"},
    {"name": "first_order_date", "format": "yyyy-mm-dd", "width": 14,
     "formula": lambda r: "=MINIFS(tbl_orders[order_date],tbl_orders[user_id],[@user_id])"},
    {"name": "last_order_date", "format": "yyyy-mm-dd", "width": 14,
     "formula": lambda r: "=MAXIFS(tbl_orders[order_date],tbl_orders[user_id],[@user_id])"},
    {"name": "customer_lifespan_days", "format": "#,##0", "width": 12,
     "formula": lambda r: "=[@last_order_date]-[@first_order_date]"},
    {"name": "customer_type", "width": 12,
     "formula": lambda r: '=IF([@total_orders]>1,"Returning","New")'},
    {"name": "sessions_count", "format": "#,##0", "width": 12,
     "formula": lambda r: "=COUNTIFS(tbl_sessions[user_id],[@user_id])"},
    {"name": "revenue_rank", "format": "0", "width": 12,
     "formula": lambda r: (f"=RANK({TOTREV_COL}{r},${TOTREV_COL}${cust_first_row}:${TOTREV_COL}${cust_last_row},0)"
                            f"+COUNTIF(${TOTREV_COL}${cust_first_row}:{TOTREV_COL}{r},{TOTREV_COL}{r})-1")},
    {"name": "period_revenue", "format": "$#,##0.00", "width": 14,
     "formula": lambda r: (f"=SUMPRODUCT(({_ca_date_match})*{_ca_country_match}*{_ca_customertype_match}"
                            f"*(tbl_orders[user_id]=[@user_id])*tbl_orders[order_total])")},
    {"name": "period_orders", "format": "#,##0", "width": 12,
     "formula": lambda r: (f"=SUMPRODUCT(({_ca_date_match})*{_ca_country_match}*{_ca_customertype_match}"
                            f"*(tbl_orders[user_id]=[@user_id]))")},
    {"name": "period_revenue_rank", "format": "0", "width": 16,
     "formula": lambda r: (f"=RANK(S{r},$S${cust_first_row}:$S${cust_last_row},0)"
                            f"+COUNTIF($S${cust_first_row}:S{r},S{r})-1")},
]

cust_meta = write_calc_table(ws_cust, cust_header_row, 1, TBL_CUST, n_cust, cust_columns)
ws_cust.freeze_panes = "A4"
print(f"Calc_Customers: tbl_cust_summary written ({n_cust} customers)")

# ----------------------------------------------------------------------------
# Segmentation roll-ups (placed to the right of tbl_cust_summary)
# Period + Country + Customer Type aware, sourced from tbl_orders (order-grain)
# ----------------------------------------------------------------------------
_ca_date_match_sessions = date_match_expr(
    "CA_PeriodType", "CA_PeriodYear", "CA_PeriodQuarter", "CA_PeriodMonth",
    "tbl_sessions[session_year]", "tbl_sessions[session_quarter]", "tbl_sessions[session_month]")
_ca_country_match_sessions = dim_match_expr("CA_Country", "tbl_sessions[country]")


def _ca_segment_columns(dim_col, values, dim_width, table_name):
    """Period+Country+CustomerType-aware revenue/orders breakdown by `dim_col` (tbl_orders)."""
    return [
        {"name": dim_col, "values": values, "width": dim_width},
        {"name": "customers", "format": "#,##0", "width": 11,
         "formula": lambda r: (f"=IFERROR(COUNTA(UNIQUE(FILTER(tbl_orders[user_id],"
                                f"({_ca_date_match})*{_ca_country_match}*{_ca_customertype_match}"
                                f"*(tbl_orders[{dim_col}]=[@{dim_col}])>0))),0)")},
        {"name": "revenue", "format": "$#,##0.00", "width": 13,
         "formula": lambda r: (f"=SUMPRODUCT(({_ca_date_match})*{_ca_country_match}*{_ca_customertype_match}"
                                f"*(tbl_orders[{dim_col}]=[@{dim_col}])*tbl_orders[order_total])")},
        {"name": "orders", "format": "#,##0", "width": 10,
         "formula": lambda r: (f"=SUMPRODUCT(({_ca_date_match})*{_ca_country_match}*{_ca_customertype_match}"
                                f"*(tbl_orders[{dim_col}]=[@{dim_col}]))")},
        {"name": "aov", "format": "$#,##0.00", "width": 11,
         "formula": lambda r: "=IFERROR([@revenue]/[@orders],0)"},
        {"name": "pct_revenue", "format": "0.0%", "width": 12,
         "formula": lambda r: f"=IFERROR([@revenue]/SUM({table_name}[revenue]),0)"},
    ]


_CA_SUBTITLE = "Period + Country + Customer Type aware (filters on Customer Analytics)."

# -- Block @ column W (23): Loyalty / Income / Age / Gender revenue summaries --
section_title(ws_cust, "W1", "Revenue by Loyalty Tier", _CA_SUBTITLE)
write_calc_table(ws_cust, 3, 23, "tbl_cust_loyalty", len(LOYALTY_ORDER),
                 _ca_segment_columns("loyalty_tier", LOYALTY_ORDER, 12, "tbl_cust_loyalty"))

section_title(ws_cust, "W9", "Revenue by Income Level", _CA_SUBTITLE)
write_calc_table(ws_cust, 11, 23, "tbl_cust_income", len(INCOME_ORDER),
                 _ca_segment_columns("income_level", INCOME_ORDER, 12, "tbl_cust_income"))

section_title(ws_cust, "W17", "Revenue by Age Group", _CA_SUBTITLE)
write_calc_table(ws_cust, 19, 23, "tbl_cust_age", len(AGE_GROUP_ORDER),
                 _ca_segment_columns("age_group", AGE_GROUP_ORDER, 12, "tbl_cust_age"))

section_title(ws_cust, "W25", "Revenue by Gender", _CA_SUBTITLE)
write_calc_table(ws_cust, 27, 23, "tbl_cust_gender", len(GENDER_ORDER),
                 _ca_segment_columns("gender", GENDER_ORDER, 16, "tbl_cust_gender"))

# -- Block @ column AD (30): New vs Returning, Purchase Frequency, Device & Referrer engagement --
nvr_columns = [
    {"name": "customer_type", "values": ["New", "Returning"], "width": 14},
    {"name": "customers", "format": "#,##0", "width": 11,
     "formula": lambda r: (f"=IFERROR(COUNTA(UNIQUE(FILTER(tbl_orders[user_id],"
                            f"({_ca_date_match})*{_ca_country_match}"
                            f"*(tbl_orders[customer_type]=[@customer_type])>0))),0)")},
    {"name": "revenue", "format": "$#,##0.00", "width": 13,
     "formula": lambda r: (f"=SUMPRODUCT(({_ca_date_match})*{_ca_country_match}"
                            f"*(tbl_orders[customer_type]=[@customer_type])*tbl_orders[order_total])")},
    {"name": "pct_customers", "format": "0.0%", "width": 13,
     "formula": lambda r: "=IFERROR([@customers]/SUM(tbl_new_vs_returning[customers]),0)"},
    {"name": "pct_revenue", "format": "0.0%", "width": 12,
     "formula": lambda r: "=IFERROR([@revenue]/SUM(tbl_new_vs_returning[revenue]),0)"},
    {"name": "avg_revenue_per_customer", "format": "$#,##0.00", "width": 18,
     "formula": lambda r: "=IFERROR([@revenue]/[@customers],0)"},
]
section_title(ws_cust, "AD1", "New vs Returning Customers",
              "Period + Country aware. Customer Type classification is lifetime "
              "(all-time), independent of the CustomerType filter.")
write_calc_table(ws_cust, 3, 30, "tbl_new_vs_returning", 2, nvr_columns)

freq_columns = [
    {"name": "segment", "values": ["1 Order", "2 Orders", "3 Orders", "4+ Orders"], "width": 12},
    {"name": "criteria", "values": [1, 2, 3, ">=4"], "width": 10},
    {"name": "customers", "format": "#,##0", "width": 11,
     "formula": lambda r: "=COUNTIFS(tbl_cust_summary[total_orders],[@criteria])"},
    {"name": "pct_customers", "format": "0.0%", "width": 13,
     "formula": lambda r: "=[@customers]/COUNTA(tbl_cust_summary[user_id])"},
    {"name": "revenue", "format": "$#,##0.00", "width": 13,
     "formula": lambda r: "=SUMIFS(tbl_cust_summary[total_revenue],tbl_cust_summary[total_orders],[@criteria])"},
]
section_title(ws_cust, "AD7", "Purchase Frequency Distribution (All-Time)",
              "Lifetime order-count classification; not affected by the Period/Country/"
              "Customer Type filters.")
write_calc_table(ws_cust, 9, 30, "tbl_purchase_freq", 4, freq_columns)

device_columns = [
    {"name": "device_type", "values": DEVICE_ORDER, "width": 12},
    {"name": "sessions", "format": "#,##0", "width": 11,
     "formula": lambda r: (f"=SUMPRODUCT(({_ca_date_match_sessions})*{_ca_country_match_sessions}"
                            f"*(tbl_sessions[device_type]=[@device_type]))")},
    {"name": "converted_sessions", "format": "#,##0", "width": 16,
     "formula": lambda r: (f"=SUMPRODUCT(({_ca_date_match_sessions})*{_ca_country_match_sessions}"
                            f"*(tbl_sessions[device_type]=[@device_type])*tbl_sessions[is_converted])")},
    {"name": "conversion_rate", "format": "0.0%", "width": 14,
     "formula": lambda r: "=IFERROR([@converted_sessions]/[@sessions],0)"},
    {"name": "pct_sessions", "format": "0.0%", "width": 12,
     "formula": lambda r: "=IFERROR([@sessions]/SUM(tbl_device_engagement[sessions]),0)"},
]
section_title(ws_cust, "AD15", "Engagement & Conversion by Device",
              "Period + Country aware (Customer Type not applicable to session data).")
write_calc_table(ws_cust, 17, 30, "tbl_device_engagement", len(DEVICE_ORDER), device_columns)

referrer_columns = [
    {"name": "referrer_source", "values": REFERRER_ORDER, "width": 14},
    {"name": "sessions", "format": "#,##0", "width": 11,
     "formula": lambda r: (f"=SUMPRODUCT(({_ca_date_match_sessions})*{_ca_country_match_sessions}"
                            f"*(tbl_sessions[referrer_source]=[@referrer_source]))")},
    {"name": "converted_sessions", "format": "#,##0", "width": 16,
     "formula": lambda r: (f"=SUMPRODUCT(({_ca_date_match_sessions})*{_ca_country_match_sessions}"
                            f"*(tbl_sessions[referrer_source]=[@referrer_source])*tbl_sessions[is_converted])")},
    {"name": "conversion_rate", "format": "0.0%", "width": 14,
     "formula": lambda r: "=IFERROR([@converted_sessions]/[@sessions],0)"},
    {"name": "pct_sessions", "format": "0.0%", "width": 12,
     "formula": lambda r: "=IFERROR([@sessions]/SUM(tbl_referrer_engagement[sessions]),0)"},
]
section_title(ws_cust, "AD22", "Engagement & Conversion by Referrer Source",
              "Period + Country aware (Customer Type not applicable to session data).")
write_calc_table(ws_cust, 24, 30, "tbl_referrer_engagement", len(REFERRER_ORDER), referrer_columns)

# -- Block @ column AK (37): Geography (20 countries) + Top 10 Customers --
section_title(ws_cust, "AK1", "Revenue by Country (all 20)",
              "Period + Customer Type aware. Row order is fixed (all-time revenue desc).")
write_calc_table(ws_cust, 3, 37, "tbl_cust_geo", len(COUNTRY_ORDER),
                 _ca_segment_columns("country", COUNTRY_ORDER, 10, "tbl_cust_geo"))

top_cust_columns = [
    {"name": "rank", "values": list(range(1, 11)), "format": "0", "width": 8},
    {"name": "match_row", "format": "0", "width": 11,
     "formula": lambda r: "=MATCH([@rank],tbl_cust_summary[period_revenue_rank],0)"},
    {"name": "user_id", "width": 13,
     "formula": lambda r: "=INDEX(tbl_cust_summary[user_id],[@match_row])"},
    {"name": "country", "width": 10,
     "formula": lambda r: "=INDEX(tbl_cust_summary[country],[@match_row])"},
    {"name": "loyalty_tier", "width": 12,
     "formula": lambda r: "=INDEX(tbl_cust_summary[loyalty_tier],[@match_row])"},
    {"name": "customer_type", "width": 13,
     "formula": lambda r: "=INDEX(tbl_cust_summary[customer_type],[@match_row])"},
    {"name": "period_orders", "format": "#,##0", "width": 12,
     "formula": lambda r: "=INDEX(tbl_cust_summary[period_orders],[@match_row])"},
    {"name": "period_revenue", "format": "$#,##0.00", "width": 13,
     "formula": lambda r: "=INDEX(tbl_cust_summary[period_revenue],[@match_row])"},
    {"name": "avg_order_value", "format": "$#,##0.00", "width": 14,
     "formula": lambda r: "=IFERROR([@period_revenue]/[@period_orders],0)"},
]
section_title(ws_cust, "AK24", "Top 10 Customers by Revenue",
              "Re-ranks live as the Period/Country/Customer Type filters change.")
write_calc_table(ws_cust, 26, 37, "tbl_top_customers", 10, top_cust_columns)

# -- Block @ column AU (47): New vs Returning trend (Year/Quarter/Month, switchable) --
CUST_TREND = build_trend_block(
    ws_cust, 1, 47, "New vs Returning: Revenue & Customers Trend",
    "Switchable via the TrendView selector on Customer Analytics. Country filter "
    "applies; Period and Customer Type do not (this chart's purpose is the "
    "New/Returning split over all time).",
    metrics=[
        {"name": "new_revenue", "format": "$#,##0.00",
         "year_fn": lambda y: (f"=SUMPRODUCT((tbl_orders[order_year]={y})*{_ca_country_match}"
                                f"*(tbl_orders[order_seq]=1)*tbl_orders[order_total])"),
         "quarter_fn": lambda q: (f'=SUMPRODUCT((tbl_orders[order_quarter]="{q}")*{_ca_country_match}'
                                   f'*(tbl_orders[order_seq]=1)*tbl_orders[order_total])'),
         "month_fn": lambda d: (f"=SUMPRODUCT((tbl_orders[order_month]=DATE({d.year},{d.month},1))"
                                 f"*{_ca_country_match}*(tbl_orders[order_seq]=1)*tbl_orders[order_total])")},
        {"name": "returning_revenue", "format": "$#,##0.00",
         "year_fn": lambda y: (f"=SUMPRODUCT((tbl_orders[order_year]={y})*{_ca_country_match}"
                                f"*tbl_orders[is_repeat_order]*tbl_orders[order_total])"),
         "quarter_fn": lambda q: (f'=SUMPRODUCT((tbl_orders[order_quarter]="{q}")*{_ca_country_match}'
                                   f'*tbl_orders[is_repeat_order]*tbl_orders[order_total])'),
         "month_fn": lambda d: (f"=SUMPRODUCT((tbl_orders[order_month]=DATE({d.year},{d.month},1))"
                                 f"*{_ca_country_match}*tbl_orders[is_repeat_order]*tbl_orders[order_total])")},
        {"name": "new_customers", "format": "#,##0",
         "year_fn": lambda y: f"=SUMPRODUCT((tbl_orders[order_year]={y})*{_ca_country_match}*(tbl_orders[order_seq]=1))",
         "quarter_fn": lambda q: (f'=SUMPRODUCT((tbl_orders[order_quarter]="{q}")*{_ca_country_match}'
                                   f'*(tbl_orders[order_seq]=1))'),
         "month_fn": lambda d: (f"=SUMPRODUCT((tbl_orders[order_month]=DATE({d.year},{d.month},1))"
                                 f"*{_ca_country_match}*(tbl_orders[order_seq]=1))")},
        {"name": "returning_customers", "format": "#,##0",
         "year_fn": lambda y: f"=SUMPRODUCT((tbl_orders[order_year]={y})*{_ca_country_match}*tbl_orders[is_repeat_order])",
         "quarter_fn": lambda q: (f'=SUMPRODUCT((tbl_orders[order_quarter]="{q}")*{_ca_country_match}'
                                   f'*tbl_orders[is_repeat_order])'),
         "month_fn": lambda d: (f"=SUMPRODUCT((tbl_orders[order_month]=DATE({d.year},{d.month},1))"
                                 f"*{_ca_country_match}*tbl_orders[is_repeat_order])")},
    ],
    trendview_name="CA_TrendView",
)

print("Calc_Customers: segmentation tables written (loyalty, income, age, gender, "
      "new-vs-returning, purchase frequency, device, referrer, geography, top customers, "
      "Year/Quarter/Month trend)")

# ============================================================================
# CALC_EXECUTIVE -- top-line KPIs + executive trend/breakdown tables
# ============================================================================
ws_exec = wb.create_sheet("Calc_Executive")
kill_gridlines(ws_exec)
set_tab_color(ws_exec, SLATE)

section_title(ws_exec, "A1", "Calc – Executive KPIs & Trends",
              "Revenue/Units/Conversion respond to the Period + Category + Country filters "
              "(Executive Overview). Orders/Customers/AOV/Items-per-Order/Conversion are "
              "Period+Country (Category-independent, order-grain). Catalog KPIs are all-time.")

# Period+dimension match fragments for the Executive Overview filters
_ex_date_match_purch = date_match_expr(
    "EX_PeriodType", "EX_PeriodYear", "EX_PeriodQuarter", "EX_PeriodMonth",
    "tbl_purchases[order_year]", "tbl_purchases[order_quarter]", "tbl_purchases[order_month]")
_ex_date_match_orders = date_match_expr(
    "EX_PeriodType", "EX_PeriodYear", "EX_PeriodQuarter", "EX_PeriodMonth",
    "tbl_orders[order_year]", "tbl_orders[order_quarter]", "tbl_orders[order_month]")
_ex_date_match_sessions = date_match_expr(
    "EX_PeriodType", "EX_PeriodYear", "EX_PeriodQuarter", "EX_PeriodMonth",
    "tbl_sessions[session_year]", "tbl_sessions[session_quarter]", "tbl_sessions[session_month]")
_ex_category_match = dim_match_expr("EX_Category", "tbl_purchases[category]")
_ex_country_match_purch = dim_match_expr("EX_Country", "tbl_purchases[country]")
_ex_country_match_orders = dim_match_expr("EX_Country", "tbl_orders[country]")
_ex_country_match_sessions = dim_match_expr("EX_Country", "tbl_sessions[country]")

# -- KPI block (label/value pairs, A3:B15) -----------------------------------
KPI_HEADER_ROW = 3
for col, hdr in [(1, "Metric"), (2, "Value")]:
    c = ws_exec.cell(row=KPI_HEADER_ROW, column=col, value=hdr)
    c.font = FONT_TABLE_HEADER
    c.fill = FILL_HEADER
    c.alignment = ALIGN_CENTER_WRAP
    c.border = BORDER_ALL

row_revenue = 4
row_orders = 5
row_customers = 6
row_units = 7
row_aov = 8
row_items_per_order = 9
row_conv = 10
row_repeat = 11
row_reg_users = 12
row_active_users = 13
row_total_products = 14
row_products_sold = 15

kpi_rows = [
    (row_revenue, "Total Revenue",
     f'=SUMPRODUCT(({_ex_date_match_purch})*{_ex_category_match}*{_ex_country_match_purch}'
     f'*tbl_purchases[total_amount])',
     "$#,##0"),
    (row_orders, "Total Orders",
     f'=SUMPRODUCT(({_ex_date_match_orders})*{_ex_country_match_orders})',
     "#,##0"),
    (row_customers, "Paying Customers",
     f'=IFERROR(COUNTA(UNIQUE(FILTER(tbl_orders[user_id],'
     f'({_ex_date_match_orders})*{_ex_country_match_orders}>0))),0)',
     "#,##0"),
    (row_units, "Total Units Sold",
     f'=SUMPRODUCT(({_ex_date_match_purch})*{_ex_category_match}*{_ex_country_match_purch}'
     f'*tbl_purchases[quantity])',
     "#,##0"),
    (row_aov, "Average Order Value",
     f'=IFERROR(SUMPRODUCT(({_ex_date_match_purch})*{_ex_country_match_purch}*tbl_purchases[total_amount])'
     f'/B{row_orders},0)',
     "$#,##0.00"),
    (row_items_per_order, "Avg Items per Order",
     f'=IFERROR(SUMPRODUCT(({_ex_date_match_purch})*{_ex_country_match_purch}*tbl_purchases[quantity])'
     f'/B{row_orders},0)',
     "0.00"),
    (row_conv, "Conversion Rate",
     f'=IFERROR(SUMPRODUCT(({_ex_date_match_sessions})*{_ex_country_match_sessions}*tbl_sessions[is_converted])'
     f'/SUMPRODUCT(({_ex_date_match_sessions})*{_ex_country_match_sessions}),0)',
     "0.0%"),
    (row_repeat, "Repeat Purchase Rate (All-Time)",
     '=COUNTIFS(tbl_cust_summary[total_orders],">1")/COUNTA(tbl_cust_summary[user_id])',
     "0.0%"),
    (row_reg_users, "Registered Users (All-Time)",
     '=COUNTA(tbl_users[user_id])',
     "#,##0"),
    (row_active_users, "Active Users with Sessions (All-Time)",
     '=COUNTA(UNIQUE(tbl_sessions[user_id]))',
     "#,##0"),
    (row_total_products, "Total Products in Catalog (All-Time)",
     '=COUNTA(tbl_products[product_id])',
     "#,##0"),
    (row_products_sold, "Products with at Least One Sale (All-Time)",
     '=COUNTIFS(tbl_products[units_sold],">0")',
     "#,##0"),
]

for r, label, formula, fmt in kpi_rows:
    c1 = ws_exec.cell(row=r, column=1, value=label)
    c1.font = FONT_BODY
    c1.border = BORDER_ALL
    c2 = ws_exec.cell(row=r, column=2, value=formula)
    c2.font = FONT_BODY_BOLD
    c2.number_format = fmt
    c2.alignment = ALIGN_CENTER
    c2.border = BORDER_ALL

ws_exec.column_dimensions["A"].width = 38
ws_exec.column_dimensions["B"].width = 16

# Named cells so dashboard sheets can reference KPIs by name
for nm, r in [
    ("KPI_Revenue", row_revenue), ("KPI_Orders", row_orders), ("KPI_Customers", row_customers),
    ("KPI_Units", row_units), ("KPI_AOV", row_aov), ("KPI_ItemsPerOrder", row_items_per_order),
    ("KPI_ConversionRate", row_conv), ("KPI_RepeatRate", row_repeat),
    ("KPI_RegisteredUsers", row_reg_users), ("KPI_ActiveUsers", row_active_users),
    ("KPI_TotalProducts", row_total_products), ("KPI_ProductsSold", row_products_sold),
]:
    wb.defined_names.add(DefinedName(nm, attr_text=f"Calc_Executive!$B${r}"))

# -- Revenue by Category (H1, 10 rows; Period+Country aware) ------------------
cat_columns = [
    {"name": "category", "values": CATEGORY_ORDER, "width": 22},
    {"name": "revenue", "format": "$#,##0.00", "width": 13,
     "formula": lambda r: (f"=SUMPRODUCT(({_ex_date_match_purch})*{_ex_country_match_purch}"
                            f"*(tbl_purchases[category]=[@category])*tbl_purchases[total_amount])")},
    {"name": "order_lines", "format": "#,##0", "width": 12,
     "formula": lambda r: (f"=SUMPRODUCT(({_ex_date_match_purch})*{_ex_country_match_purch}"
                            f"*(tbl_purchases[category]=[@category]))")},
    {"name": "units", "format": "#,##0", "width": 10,
     "formula": lambda r: (f"=SUMPRODUCT(({_ex_date_match_purch})*{_ex_country_match_purch}"
                            f"*(tbl_purchases[category]=[@category])*tbl_purchases[quantity])")},
    {"name": "pct_of_total", "format": "0.0%", "width": 12,
     "formula": lambda r: (f"=IFERROR([@revenue]/SUMPRODUCT(({_ex_date_match_purch})*{_ex_country_match_purch}"
                            f"*tbl_purchases[total_amount]),0)")},
]
section_title(ws_exec, "H1", "Revenue by Category",
              "Period + Country aware. Row order is fixed (all-time revenue desc).")
write_calc_table(ws_exec, 3, 8, "tbl_exec_category", len(CATEGORY_ORDER), cat_columns)

# -- Revenue by Country (N1, top 10; Period+Category aware) -------------------
country_exec_columns = [
    {"name": "country", "values": COUNTRY_ORDER[:10], "width": 10},
    {"name": "revenue", "format": "$#,##0.00", "width": 13,
     "formula": lambda r: (f"=SUMPRODUCT(({_ex_date_match_purch})*{_ex_category_match}"
                            f"*(tbl_purchases[country]=[@country])*tbl_purchases[total_amount])")},
    {"name": "customers", "format": "#,##0", "width": 11,
     "formula": lambda r: (f"=IFERROR(COUNTA(UNIQUE(FILTER(tbl_purchases[user_id],"
                            f"({_ex_date_match_purch})*{_ex_category_match}"
                            f"*(tbl_purchases[country]=[@country])>0))),0)")},
    {"name": "order_lines", "format": "#,##0", "width": 12,
     "formula": lambda r: (f"=SUMPRODUCT(({_ex_date_match_purch})*{_ex_category_match}"
                            f"*(tbl_purchases[country]=[@country]))")},
    {"name": "pct_of_total", "format": "0.0%", "width": 12,
     "formula": lambda r: (f"=IFERROR([@revenue]/SUMPRODUCT(({_ex_date_match_purch})*{_ex_category_match}"
                            f"*tbl_purchases[total_amount]),0)")},
]
section_title(ws_exec, "N1", "Revenue by Country (Top 10)",
              "Period + Category aware. Row order is fixed (all-time revenue desc).")
write_calc_table(ws_exec, 3, 14, "tbl_exec_country", 10, country_exec_columns)

# -- Conversion Funnel (T1, 4 fixed-order stages, all-time) --------------------
FUNNEL_VAL_COL = "U"
FUNNEL_FIRST_ROW = 4

_FUNNEL_COUNT_FORMULAS = [
    "=COUNTA(tbl_sessions[session_id])",
    "=SUM(tbl_products[total_views])",
    "=SUM(tbl_products[total_add_to_cart])",
    "=COUNTA(tbl_orders[order_id])",
]


def _funnel_count_formula(r):
    return _FUNNEL_COUNT_FORMULAS[r - FUNNEL_FIRST_ROW]


funnel_columns = [
    {"name": "stage", "values": ["Sessions", "Product Views", "Add to Cart", "Purchases"], "width": 16},
    {"name": "count", "format": "#,##0", "width": 14, "formula": _funnel_count_formula},
    {"name": "pct_of_sessions", "format": "0.0%", "width": 16,
     "formula": lambda r: f"=[@count]/${FUNNEL_VAL_COL}${FUNNEL_FIRST_ROW}"},
]
section_title(ws_exec, "T1", "Conversion Funnel (All-Time)",
              "Sessions -> Product Views -> Add to Cart -> Purchases (process order, not "
              "sorted by value). All-time; not affected by Period/Category/Country filters.")
write_calc_table(ws_exec, 3, 20, "tbl_exec_funnel", 4, funnel_columns)

# -- Year/Quarter/Month Trend (A17) -------------------------------------------
EXEC_TREND = build_trend_block(
    ws_exec, 17, 1, "Revenue, Orders, New Customers & Sessions Trend",
    "Switchable via the TrendView selector on Executive Overview. Category and Country "
    "filters apply; the Period filter does not (trends always span all time).",
    metrics=[
        {"name": "revenue", "format": "$#,##0.00",
         "year_fn": lambda y: (f"=SUMPRODUCT((tbl_purchases[order_year]={y})*{_ex_category_match}"
                                f"*{_ex_country_match_purch}*tbl_purchases[total_amount])"),
         "quarter_fn": lambda q: (f'=SUMPRODUCT((tbl_purchases[order_quarter]="{q}")*{_ex_category_match}'
                                   f'*{_ex_country_match_purch}*tbl_purchases[total_amount])'),
         "month_fn": lambda d: (f"=SUMPRODUCT((tbl_purchases[order_month]=DATE({d.year},{d.month},1))"
                                 f"*{_ex_category_match}*{_ex_country_match_purch}*tbl_purchases[total_amount])")},
        {"name": "orders", "format": "#,##0",
         "year_fn": lambda y: f"=SUMPRODUCT((tbl_orders[order_year]={y})*{_ex_country_match_orders})",
         "quarter_fn": lambda q: f'=SUMPRODUCT((tbl_orders[order_quarter]="{q}")*{_ex_country_match_orders})',
         "month_fn": lambda d: (f"=SUMPRODUCT((tbl_orders[order_month]=DATE({d.year},{d.month},1))"
                                 f"*{_ex_country_match_orders})")},
        {"name": "new_customers", "format": "#,##0",
         "year_fn": lambda y: (f"=SUMPRODUCT((tbl_orders[order_year]={y})*{_ex_country_match_orders}"
                                f"*(tbl_orders[order_seq]=1))"),
         "quarter_fn": lambda q: (f'=SUMPRODUCT((tbl_orders[order_quarter]="{q}")*{_ex_country_match_orders}'
                                   f'*(tbl_orders[order_seq]=1))'),
         "month_fn": lambda d: (f"=SUMPRODUCT((tbl_orders[order_month]=DATE({d.year},{d.month},1))"
                                 f"*{_ex_country_match_orders}*(tbl_orders[order_seq]=1))")},
        {"name": "sessions", "format": "#,##0",
         "year_fn": lambda y: f"=SUMPRODUCT((tbl_sessions[session_year]={y})*{_ex_country_match_sessions})",
         "quarter_fn": lambda q: f'=SUMPRODUCT((tbl_sessions[session_quarter]="{q}")*{_ex_country_match_sessions})',
         "month_fn": lambda d: (f"=SUMPRODUCT((tbl_sessions[session_month]=DATE({d.year},{d.month},1))"
                                 f"*{_ex_country_match_sessions})")},
        {"name": "conversion_rate", "format": "0.0%",
         "year_fn": lambda y: (f"=IFERROR(SUMPRODUCT((tbl_sessions[session_year]={y})*{_ex_country_match_sessions}"
                                f"*tbl_sessions[is_converted])/SUMPRODUCT((tbl_sessions[session_year]={y})"
                                f"*{_ex_country_match_sessions}),0)"),
         "quarter_fn": lambda q: (f'=IFERROR(SUMPRODUCT((tbl_sessions[session_quarter]="{q}")'
                                   f'*{_ex_country_match_sessions}*tbl_sessions[is_converted])'
                                   f'/SUMPRODUCT((tbl_sessions[session_quarter]="{q}")*{_ex_country_match_sessions}),0)'),
         "month_fn": lambda d: (f"=IFERROR(SUMPRODUCT((tbl_sessions[session_month]=DATE({d.year},{d.month},1))"
                                 f"*{_ex_country_match_sessions}*tbl_sessions[is_converted])"
                                 f"/SUMPRODUCT((tbl_sessions[session_month]=DATE({d.year},{d.month},1))"
                                 f"*{_ex_country_match_sessions}),0)")},
    ],
    trendview_name="EX_TrendView",
)

print("Calc_Executive: KPI block, category/country/funnel tables, and Year/Quarter/Month trend written")

# ============================================================================
# CALC_PRODUCTS -- category/subcategory roll-ups, Top-N, missed opportunity
# ============================================================================
ws_prod = wb.create_sheet("Calc_Products")
kill_gridlines(ws_prod)
set_tab_color(ws_prod, SLATE)

section_title(ws_prod, "A1", "Calc – Products & Revenue",
              "Category Performance revenue/units/orders are Period + Country aware (Category/"
              "Subcategory apply to the Top-15/Deep-Dive tables below). Views, Add-to-Cart, "
              "funnel rates, and Avg Rating are All-Time.")

# Category/Subcategory dimension matches for the Product & Revenue filters
_pr_category_match = dim_match_expr("PR_Category", "tbl_purchases[category]")
_pr_subcategory_match = dim_match_expr("PR_Subcategory", "tbl_purchases[subcategory]")

# -- Category Performance Summary (A3, 10 rows) ------------------------------
catperf_columns = [
    {"name": "category", "values": CATEGORY_ORDER, "width": 22},
    {"name": "products_count", "format": "#,##0", "width": 13,
     "formula": lambda r: "=COUNTIFS(tbl_products[category],[@category])"},
    {"name": "revenue", "format": "$#,##0.00", "width": 13,
     "formula": lambda r: "=SUMIFS(tbl_products[period_revenue],tbl_products[category],[@category])"},
    {"name": "units_sold", "format": "#,##0", "width": 11,
     "formula": lambda r: "=SUMIFS(tbl_products[period_units],tbl_products[category],[@category])"},
    {"name": "orders_count", "format": "#,##0", "width": 12,
     "formula": lambda r: "=SUMIFS(tbl_products[period_orders],tbl_products[category],[@category])"},
    {"name": "total_views", "format": "#,##0", "width": 12,
     "formula": lambda r: "=SUMIFS(tbl_products[total_views],tbl_products[category],[@category])"},
    {"name": "total_add_to_cart", "format": "#,##0", "width": 16,
     "formula": lambda r: "=SUMIFS(tbl_products[total_add_to_cart],tbl_products[category],[@category])"},
    {"name": "view_to_cart_rate", "format": "0.0%", "width": 15,
     "formula": lambda r: "=IFERROR([@total_add_to_cart]/[@total_views],0)"},
    {"name": "cart_to_purchase_rate", "format": "0.0%", "width": 18,
     "formula": lambda r: ('=IFERROR(SUMIFS(tbl_products[orders_count],tbl_products[category],[@category])'
                            '/[@total_add_to_cart],0)')},
    {"name": "view_to_purchase_rate", "format": "0.0%", "width": 18,
     "formula": lambda r: ('=IFERROR(SUMIFS(tbl_products[orders_count],tbl_products[category],[@category])'
                            '/[@total_views],0)')},
    {"name": "avg_rating", "format": "0.00", "width": 11,
     "formula": lambda r: "=AVERAGEIFS(tbl_products[rating_avg],tbl_products[category],[@category])"},
    {"name": "pct_of_total_revenue", "format": "0.0%", "width": 16,
     "formula": lambda r: "=IFERROR([@revenue]/SUM(tbl_category_perf[revenue]),0)"},
]
write_calc_table(ws_prod, 3, 1, "tbl_category_perf", len(CATEGORY_ORDER), catperf_columns)

# -- Top 10 Subcategories (N1, 10 rows) ---------------------------------------
subcat_columns = [
    {"name": "subcategory", "values": SUBCAT_ORDER[:10], "width": 18},
    {"name": "category", "width": 18,
     "formula": lambda r: "=XLOOKUP([@subcategory],tbl_products[subcategory],tbl_products[category])"},
    {"name": "revenue", "format": "$#,##0.00", "width": 13,
     "formula": lambda r: "=SUMIFS(tbl_products[period_revenue],tbl_products[subcategory],[@subcategory])"},
    {"name": "units_sold", "format": "#,##0", "width": 11,
     "formula": lambda r: "=SUMIFS(tbl_products[period_units],tbl_products[subcategory],[@subcategory])"},
    {"name": "orders_count", "format": "#,##0", "width": 12,
     "formula": lambda r: "=SUMIFS(tbl_products[period_orders],tbl_products[subcategory],[@subcategory])"},
    {"name": "products_count", "format": "#,##0", "width": 13,
     "formula": lambda r: "=COUNTIFS(tbl_products[subcategory],[@subcategory])"},
    {"name": "pct_of_total_revenue", "format": "0.0%", "width": 16,
     "formula": lambda r: "=IFERROR([@revenue]/SUM(tbl_subcat[revenue]),0)"},
]
section_title(ws_prod, "N1", "Top 10 Subcategories by Revenue",
              "Period + Country aware. Row order is fixed (all-time revenue desc).")
write_calc_table(ws_prod, 3, 14, "tbl_subcat", 10, subcat_columns)

# -- Top 15 Products (U1, 15 rows, via period_revenue_rank) -------------------
top_prod_columns = [
    {"name": "rank", "values": list(range(1, 16)), "format": "0", "width": 8},
    {"name": "match_row", "format": "0", "width": 11,
     "formula": lambda r: "=MATCH([@rank],tbl_products[period_revenue_rank],0)"},
    {"name": "product_name", "width": 32,
     "formula": lambda r: "=INDEX(tbl_products[product_name],[@match_row])"},
    {"name": "category", "width": 20,
     "formula": lambda r: "=INDEX(tbl_products[category],[@match_row])"},
    {"name": "subcategory", "width": 18,
     "formula": lambda r: "=INDEX(tbl_products[subcategory],[@match_row])"},
    {"name": "brand", "width": 14,
     "formula": lambda r: "=INDEX(tbl_products[brand],[@match_row])"},
    {"name": "price", "format": "$#,##0.00", "width": 10,
     "formula": lambda r: "=INDEX(tbl_products[price],[@match_row])"},
    {"name": "units_sold", "format": "#,##0", "width": 11,
     "formula": lambda r: "=INDEX(tbl_products[period_units],[@match_row])"},
    {"name": "revenue", "format": "$#,##0.00", "width": 13,
     "formula": lambda r: "=INDEX(tbl_products[period_revenue],[@match_row])"},
    {"name": "orders_count", "format": "#,##0", "width": 12,
     "formula": lambda r: "=INDEX(tbl_products[period_orders],[@match_row])"},
    {"name": "rating_avg", "format": "0.00", "width": 11,
     "formula": lambda r: "=INDEX(tbl_products[rating_avg],[@match_row])"},
    {"name": "review_count", "format": "#,##0", "width": 13,
     "formula": lambda r: "=INDEX(tbl_products[review_count_actual],[@match_row])"},
]
section_title(ws_prod, "U1", "Top 15 Products by Revenue",
              "Period + Country + Category + Subcategory aware. Price/Rating/Review Count "
              "are All-Time product attributes.")
write_calc_table(ws_prod, 3, 21, "tbl_top_products", 15, top_prod_columns)

# -- Missed Opportunity Products (AH1, 10 rows: views>=15 & zero sales) -------
MISSED_FIRST_ROW = 4


def _missed_formula(col_idx):
    def f(r):
        row_n = r - MISSED_FIRST_ROW + 1
        return (f'=INDEX(SORT(FILTER(CHOOSE({{1,2,3,4,5,6}},'
                f'tbl_products[product_name],tbl_products[category],tbl_products[subcategory],'
                f'tbl_products[total_views],tbl_products[total_add_to_cart],tbl_products[price]),'
                f'(tbl_products[units_sold]=0)*(tbl_products[total_views]>=15)),4,-1),{row_n},{col_idx})')
    return f


missed_columns = [
    {"name": "rank", "values": list(range(1, 11)), "format": "0", "width": 8},
    {"name": "product_name", "width": 32, "formula": _missed_formula(1)},
    {"name": "category", "width": 20, "formula": _missed_formula(2)},
    {"name": "subcategory", "width": 18, "formula": _missed_formula(3)},
    {"name": "total_views", "format": "#,##0", "width": 12, "formula": _missed_formula(4)},
    {"name": "total_add_to_cart", "format": "#,##0", "width": 16, "formula": _missed_formula(5)},
    {"name": "price", "format": "$#,##0.00", "width": 10, "formula": _missed_formula(6)},
]
section_title(ws_prod, "AH1", "Missed Opportunity: High Traffic, Zero Sales (All-Time)",
              "Products with 0 units sold and >=15 product-page views, sorted by views (desc).")
write_calc_table(ws_prod, 3, 34, "tbl_missed_opportunity", 10, missed_columns)

# -- Category Deep-Dive: Top 10 products in current selection (AP1) -----------
DEEPDIVE_FIRST_ROW = 4


def _deepdive_formula(col_idx):
    def f(r):
        row_n = r - DEEPDIVE_FIRST_ROW + 1
        return (f'=IFERROR(INDEX(SORT(FILTER(CHOOSE({{1,2,3,4}},'
                f'tbl_products[product_name],tbl_products[period_units],tbl_products[period_revenue],'
                f'tbl_products[rating_avg]),'
                f'{_pr_category_match.replace("tbl_purchases[category]", "tbl_products[category]")}'
                f'*{_pr_subcategory_match.replace("tbl_purchases[subcategory]", "tbl_products[subcategory]")}'
                f'>0),3,-1),{row_n},{col_idx}),"")')
    return f


deepdive_columns = [
    {"name": "rank", "values": list(range(1, 11)), "format": "0", "width": 8},
    {"name": "product_name", "width": 32, "formula": _deepdive_formula(1)},
    {"name": "units_sold", "format": "#,##0", "width": 11, "formula": _deepdive_formula(2)},
    {"name": "revenue", "format": "$#,##0.00", "width": 13, "formula": _deepdive_formula(3)},
    {"name": "rating_avg", "format": "0.00", "width": 11, "formula": _deepdive_formula(4)},
]
section_title(ws_prod, "AP1", "Category Deep-Dive: Top 10 Products in Selection",
              "Period + Country + Category + Subcategory aware (driven by the Product & "
              "Revenue filter panel).")
write_calc_table(ws_prod, 3, 42, "tbl_category_deepdive", 10, deepdive_columns)

# -- Top 10 Most-Viewed Products (AV1, 10 rows, sorted by total_views desc) ---
TOPVIEWED_FIRST_ROW = 4


def _topviewed_formula(col_idx):
    def f(r):
        row_n = r - TOPVIEWED_FIRST_ROW + 1
        return (f'=INDEX(SORT(FILTER(CHOOSE({{1,2,3,4,5}},'
                f'tbl_products[product_name],tbl_products[category],'
                f'tbl_products[total_views],tbl_products[total_add_to_cart],tbl_products[units_sold]),'
                f'tbl_products[total_views]>=0),3,-1),{row_n},{col_idx})')
    return f


topviewed_columns = [
    {"name": "rank", "values": list(range(1, 11)), "format": "0", "width": 8},
    {"name": "product_name", "width": 32, "formula": _topviewed_formula(1)},
    {"name": "category", "width": 20, "formula": _topviewed_formula(2)},
    {"name": "total_views", "format": "#,##0", "width": 12, "formula": _topviewed_formula(3)},
    {"name": "total_add_to_cart", "format": "#,##0", "width": 16, "formula": _topviewed_formula(4)},
    {"name": "units_sold", "format": "#,##0", "width": 11, "formula": _topviewed_formula(5)},
]
section_title(ws_prod, "AV1", "Top 10 Most-Viewed Products (All-Time)")
write_calc_table(ws_prod, 3, 48, "tbl_top_viewed", 10, topviewed_columns)

# -- Revenue & Units Trend (A16, Year/Quarter/Month, switchable) --------------
PROD_TREND = build_trend_block(
    ws_prod, 16, 1, "Revenue & Units Trend",
    "Switchable via the TrendView selector on Product & Revenue. Category, Subcategory, "
    "and Country filters apply; the Period filter does not (trends always span all time).",
    metrics=[
        {"name": "revenue", "format": "$#,##0.00",
         "year_fn": lambda y: (f"=SUMPRODUCT((tbl_purchases[order_year]={y})*{_pr_category_match}"
                                f"*{_pr_subcategory_match}*{_pr_country_match}*tbl_purchases[total_amount])"),
         "quarter_fn": lambda q: (f'=SUMPRODUCT((tbl_purchases[order_quarter]="{q}")*{_pr_category_match}'
                                   f'*{_pr_subcategory_match}*{_pr_country_match}*tbl_purchases[total_amount])'),
         "month_fn": lambda d: (f"=SUMPRODUCT((tbl_purchases[order_month]=DATE({d.year},{d.month},1))"
                                 f"*{_pr_category_match}*{_pr_subcategory_match}*{_pr_country_match}"
                                 f"*tbl_purchases[total_amount])")},
        {"name": "units", "format": "#,##0",
         "year_fn": lambda y: (f"=SUMPRODUCT((tbl_purchases[order_year]={y})*{_pr_category_match}"
                                f"*{_pr_subcategory_match}*{_pr_country_match}*tbl_purchases[quantity])"),
         "quarter_fn": lambda q: (f'=SUMPRODUCT((tbl_purchases[order_quarter]="{q}")*{_pr_category_match}'
                                   f'*{_pr_subcategory_match}*{_pr_country_match}*tbl_purchases[quantity])'),
         "month_fn": lambda d: (f"=SUMPRODUCT((tbl_purchases[order_month]=DATE({d.year},{d.month},1))"
                                 f"*{_pr_category_match}*{_pr_subcategory_match}*{_pr_country_match}"
                                 f"*tbl_purchases[quantity])")},
    ],
    trendview_name="PR_TrendView",
)

print("Calc_Products: category/subcategory roll-ups, Top-15, missed opportunity, "
      "category deep-dive, most-viewed products, and Year/Quarter/Month trend written")

# ============================================================================
# CALC_REVIEWS -- ratings, sentiment, trends, top/bottom rated products
# ============================================================================
ws_rev = wb.create_sheet("Calc_Reviews")
kill_gridlines(ws_rev)
set_tab_color(ws_rev, SLATE)

section_title(ws_rev, "A1", "Calc – Reviews & Sentiment",
              "KPI cards: Total Reviews / Average Rating / Avg Review Length are Period + Category + "
              "Sentiment aware; % Positive / % Negative are Period + Category aware (sentiment mix, "
              "independent of the Sentiment filter); Reviews per Order is Period-only. Each table below "
              "notes its own filter scope; Review Length vs Rating and Top/Bottom Rated Products are "
              "All-Time.")

# Period+dimension match fragments for the Reviews & Sentiment filters
_rv_date_match = date_match_expr(
    "RV_PeriodType", "RV_PeriodYear", "RV_PeriodQuarter", "RV_PeriodMonth",
    "tbl_reviews[review_year]", "tbl_reviews[review_quarter]", "tbl_reviews[review_month]")
_rv_date_match_orders = date_match_expr(
    "RV_PeriodType", "RV_PeriodYear", "RV_PeriodQuarter", "RV_PeriodMonth",
    "tbl_orders[order_year]", "tbl_orders[order_quarter]", "tbl_orders[order_month]")
_rv_category_match = dim_match_expr("RV_Category", "tbl_reviews[category]")
_rv_sentiment_match = dim_match_expr("RV_Sentiment", "tbl_reviews[sentiment]")

# -- KPI block (A3:B9) --------------------------------------------------------
REV_KPI_HEADER_ROW = 3
for col, hdr in [(1, "Metric"), (2, "Value")]:
    c = ws_rev.cell(row=REV_KPI_HEADER_ROW, column=col, value=hdr)
    c.font = FONT_TABLE_HEADER
    c.fill = FILL_HEADER
    c.alignment = ALIGN_CENTER_WRAP
    c.border = BORDER_ALL

rev_kpi_rows = [
    ("Total Reviews",
     f"=SUMPRODUCT(({_rv_date_match})*{_rv_category_match}*{_rv_sentiment_match})",
     "#,##0", "KPI_TotalReviews"),
    ("Average Rating",
     f"=IFERROR(SUMPRODUCT(({_rv_date_match})*{_rv_category_match}*{_rv_sentiment_match}*tbl_reviews[rating])"
     f"/SUMPRODUCT(({_rv_date_match})*{_rv_category_match}*{_rv_sentiment_match}),0)",
     "0.00", "KPI_AvgRating"),
    ("% Positive Reviews (rating 4-5)",
     f'=IFERROR(SUMPRODUCT(({_rv_date_match})*{_rv_category_match}*(tbl_reviews[sentiment]="Positive"))'
     f"/SUMPRODUCT(({_rv_date_match})*{_rv_category_match}),0)",
     "0.0%", "KPI_PctPositive"),
    ("% Negative Reviews (rating 1-2)",
     f'=IFERROR(SUMPRODUCT(({_rv_date_match})*{_rv_category_match}*(tbl_reviews[sentiment]="Negative"))'
     f"/SUMPRODUCT(({_rv_date_match})*{_rv_category_match}),0)",
     "0.0%", "KPI_PctNegative"),
    ("Reviews per Order",
     f"=IFERROR(SUMPRODUCT(({_rv_date_match})*(tbl_reviews[rating]>0))"
     f'/SUMPRODUCT(({_rv_date_match_orders})*(tbl_orders[order_id]<>"")),0)',
     "0.00", "KPI_ReviewsPerOrder"),
    ("Avg Review Length (words)",
     f"=IFERROR(SUMPRODUCT(({_rv_date_match})*{_rv_category_match}*{_rv_sentiment_match}*tbl_reviews[review_word_count])"
     f"/SUMPRODUCT(({_rv_date_match})*{_rv_category_match}*{_rv_sentiment_match}),0)",
     "0.0", "KPI_AvgReviewLength"),
]

for i, (label, formula, fmt, name) in enumerate(rev_kpi_rows):
    r = REV_KPI_HEADER_ROW + 1 + i
    c1 = ws_rev.cell(row=r, column=1, value=label)
    c1.font = FONT_BODY
    c1.border = BORDER_ALL
    c2 = ws_rev.cell(row=r, column=2, value=formula)
    c2.font = FONT_BODY_BOLD
    c2.number_format = fmt
    c2.alignment = ALIGN_CENTER
    c2.border = BORDER_ALL
    wb.defined_names.add(DefinedName(name, attr_text=f"Calc_Reviews!$B${r}"))

ws_rev.column_dimensions["A"].width = 32
ws_rev.column_dimensions["B"].width = 14

# -- Rating Distribution (D1, 5 rows) -----------------------------------------
rating_dist_columns = [
    {"name": "rating", "values": [1, 2, 3, 4, 5], "format": "0", "width": 8},
    {"name": "review_count", "format": "#,##0", "width": 13,
     "formula": lambda r: (f"=SUMPRODUCT(({_rv_date_match})*{_rv_category_match}*{_rv_sentiment_match}"
                            f"*(tbl_reviews[rating]=[@rating]))")},
    {"name": "pct_of_total", "format": "0.0%", "width": 13,
     "formula": lambda r: "=IFERROR([@review_count]/SUM(tbl_rating_dist[review_count]),0)"},
]
section_title(ws_rev, "D1", "Rating Distribution", "Period + Category + Sentiment aware.")
write_calc_table(ws_rev, 3, 4, "tbl_rating_dist", 5, rating_dist_columns)

# -- Sentiment Breakdown (H1, 3 rows) -----------------------------------------
sentiment_columns = [
    {"name": "sentiment", "values": ["Negative", "Neutral", "Positive"], "width": 12},
    {"name": "review_count", "format": "#,##0", "width": 13,
     "formula": lambda r: (f"=SUMPRODUCT(({_rv_date_match})*{_rv_category_match}"
                            f"*(tbl_reviews[sentiment]=[@sentiment]))")},
    {"name": "pct_of_total", "format": "0.0%", "width": 13,
     "formula": lambda r: "=IFERROR([@review_count]/SUM(tbl_sentiment[review_count]),0)"},
    {"name": "avg_rating", "format": "0.00", "width": 11,
     "formula": lambda r: (f"=IFERROR(SUMPRODUCT(({_rv_date_match})*{_rv_category_match}"
                            f"*(tbl_reviews[sentiment]=[@sentiment])*tbl_reviews[rating])/[@review_count],0)")},
]
section_title(ws_rev, "H1", "Sentiment Breakdown",
               "Period + Category aware. Row order is fixed (all sentiments); not Sentiment-filtered.")
write_calc_table(ws_rev, 3, 8, "tbl_sentiment", 3, sentiment_columns)

# -- Review Length vs Rating (M1, 5 rows) -------------------------------------
length_columns = [
    {"name": "rating", "values": [1, 2, 3, 4, 5], "format": "0", "width": 8},
    {"name": "avg_word_count", "format": "0.0", "width": 15,
     "formula": lambda r: "=AVERAGEIFS(tbl_reviews[review_word_count],tbl_reviews[rating],[@rating])"},
    {"name": "review_count", "format": "#,##0", "width": 13,
     "formula": lambda r: "=COUNTIFS(tbl_reviews[rating],[@rating])"},
]
section_title(ws_rev, "M1", "Review Length vs Rating (All-Time)",
               "Distributional, not period-dependent.")
write_calc_table(ws_rev, 3, 13, "tbl_review_length", 5, length_columns)

# -- Category Sentiment (Q1, 10 rows) -----------------------------------------
cat_sentiment_columns = [
    {"name": "category", "values": CATEGORY_ORDER, "width": 22},
    {"name": "review_count", "format": "#,##0", "width": 13,
     "formula": lambda r: (f"=SUMPRODUCT(({_rv_date_match})*{_rv_sentiment_match}"
                            f"*(tbl_reviews[category]=[@category]))")},
    {"name": "avg_rating", "format": "0.00", "width": 11,
     "formula": lambda r: (f"=IFERROR(SUMPRODUCT(({_rv_date_match})*{_rv_sentiment_match}"
                            f"*(tbl_reviews[category]=[@category])*tbl_reviews[rating])/[@review_count],0)")},
    {"name": "pct_positive", "format": "0.0%", "width": 13,
     "formula": lambda r: (f'=IFERROR(SUMPRODUCT(({_rv_date_match})*(tbl_reviews[category]=[@category])'
                            f'*(tbl_reviews[sentiment]="Positive"))'
                            f"/SUMPRODUCT(({_rv_date_match})*(tbl_reviews[category]=[@category])),0)")},
    {"name": "pct_negative", "format": "0.0%", "width": 13,
     "formula": lambda r: (f'=IFERROR(SUMPRODUCT(({_rv_date_match})*(tbl_reviews[category]=[@category])'
                            f'*(tbl_reviews[sentiment]="Negative"))'
                            f"/SUMPRODUCT(({_rv_date_match})*(tbl_reviews[category]=[@category])),0)")},
]
section_title(ws_rev, "Q1", "Avg Rating & Sentiment by Category",
               "Review Count / Avg Rating: Period + Sentiment aware (row order is fixed: all categories; "
               "not Category-filtered). % Positive / % Negative: Period only (category sentiment mix, "
               "independent of the Category and Sentiment filters).")
write_calc_table(ws_rev, 3, 17, "tbl_category_sentiment", len(CATEGORY_ORDER), cat_sentiment_columns)

# -- Top 5 / Bottom 5 Rated Products (W1 / W9, products with >=3 reviews) -----
TOP5_FIRST_ROW = 4
BOTTOM5_FIRST_ROW = 12


def _top5_formula(col_idx):
    def f(r):
        row_n = r - TOP5_FIRST_ROW + 1
        return (f'=INDEX(SORT(FILTER(CHOOSE({{1,2,3,4}},'
                f'tbl_products[product_name],tbl_products[category],tbl_products[avg_review_rating],'
                f'tbl_products[review_count_actual]),'
                f'tbl_products[review_count_actual]>=3),3,-1),{row_n},{col_idx})')
    return f


def _bottom5_formula(col_idx):
    def f(r):
        row_n = r - BOTTOM5_FIRST_ROW + 1
        return (f'=INDEX(SORT(FILTER(CHOOSE({{1,2,3,4}},'
                f'tbl_products[product_name],tbl_products[category],tbl_products[avg_review_rating],'
                f'tbl_products[review_count_actual]),'
                f'tbl_products[review_count_actual]>=3),3,1),{row_n},{col_idx})')
    return f


top5_columns = [
    {"name": "rank", "values": list(range(1, 6)), "format": "0", "width": 8},
    {"name": "product_name", "width": 32, "formula": _top5_formula(1)},
    {"name": "category", "width": 20, "formula": _top5_formula(2)},
    {"name": "avg_rating", "format": "0.00", "width": 11, "formula": _top5_formula(3)},
    {"name": "review_count", "format": "#,##0", "width": 13, "formula": _top5_formula(4)},
]
section_title(ws_rev, "W1", "Top 5 Rated Products (All-Time, >=3 reviews)")
write_calc_table(ws_rev, 3, 23, "tbl_top_rated", 5, top5_columns)

bottom5_columns = [
    {"name": "rank", "values": list(range(1, 6)), "format": "0", "width": 8},
    {"name": "product_name", "width": 32, "formula": _bottom5_formula(1)},
    {"name": "category", "width": 20, "formula": _bottom5_formula(2)},
    {"name": "avg_rating", "format": "0.00", "width": 11, "formula": _bottom5_formula(3)},
    {"name": "review_count", "format": "#,##0", "width": 13, "formula": _bottom5_formula(4)},
]
section_title(ws_rev, "W9", "Bottom 5 Rated Products (All-Time, >=3 reviews)")
write_calc_table(ws_rev, 11, 23, "tbl_bottom_rated", 5, bottom5_columns)

# -- Review Volume & Average Rating Trend (A11, Year/Quarter/Month, switchable) ----
REV_TREND = build_trend_block(
    ws_rev, 11, 1, "Review Volume & Average Rating Trend",
    "Switchable via the TrendView selector on Reviews & Sentiment. Category and Sentiment filters "
    "apply; the Period filter does not (trends always span all time).",
    metrics=[
        {"name": "review_count", "format": "#,##0",
         "year_fn": lambda y: (f"=SUMPRODUCT((tbl_reviews[review_year]={y})*{_rv_category_match}"
                                f"*{_rv_sentiment_match})"),
         "quarter_fn": lambda q: (f'=SUMPRODUCT((tbl_reviews[review_quarter]="{q}")*{_rv_category_match}'
                                   f"*{_rv_sentiment_match})"),
         "month_fn": lambda d: (f"=SUMPRODUCT((tbl_reviews[review_month]=DATE({d.year},{d.month},1))"
                                 f"*{_rv_category_match}*{_rv_sentiment_match})")},
        {"name": "avg_rating", "format": "0.00",
         "year_fn": lambda y: (f"=IFERROR(SUMPRODUCT((tbl_reviews[review_year]={y})*{_rv_category_match}"
                                f"*{_rv_sentiment_match}*tbl_reviews[rating])"
                                f"/SUMPRODUCT((tbl_reviews[review_year]={y})*{_rv_category_match}"
                                f'*{_rv_sentiment_match}),"")'),
         "quarter_fn": lambda q: (f'=IFERROR(SUMPRODUCT((tbl_reviews[review_quarter]="{q}")*{_rv_category_match}'
                                   f"*{_rv_sentiment_match}*tbl_reviews[rating])"
                                   f'/SUMPRODUCT((tbl_reviews[review_quarter]="{q}")*{_rv_category_match}'
                                   f'*{_rv_sentiment_match}),"")'),
         "month_fn": lambda d: (f"=IFERROR(SUMPRODUCT((tbl_reviews[review_month]=DATE({d.year},{d.month},1))"
                                 f"*{_rv_category_match}*{_rv_sentiment_match}*tbl_reviews[rating])"
                                 f"/SUMPRODUCT((tbl_reviews[review_month]=DATE({d.year},{d.month},1))"
                                 f'*{_rv_category_match}*{_rv_sentiment_match}),"")')},
    ],
    trendview_name="RV_TrendView",
)

print("Calc_Reviews: KPI block, distributions, sentiment, category sentiment, top/bottom-rated products, "
      "and Year/Quarter/Month trend written")

# ============================================================================
# DASHBOARD HELPERS
# ============================================================================
FONT_CARD_LABEL = Font(name="Calibri", size=10, bold=True, color=WHITE)

# -- Filter panel styling: a visually distinct band, set apart from the
# white/gray dashboard body, that hosts each sheet's Period/dimension/
# TrendView dropdowns (2 rows: mini-labels above, dropdown cells below).
FILL_FILTER_BG = PatternFill("solid", fgColor="FBEEDD")
FONT_FILTER_TITLE = Font(name="Calibri", size=11, bold=True, color=NAVY)
FONT_FILTER_LABEL = Font(name="Calibri", size=9, bold=True, color=GRAY_TXT)
BORDER_FILTER_BOTTOM = Border(bottom=Side(style="medium", color=GOLD))


def dashboard_banner(ws, n_cols, title_text, subtitle_text):
    for rr in range(1, 4):
        for cc in range(1, n_cols + 1):
            ws.cell(row=rr, column=cc).fill = FILL_NAVY
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
    t = ws.cell(row=1, column=1, value=title_text)
    t.font = FONT_TITLE
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)
    s = ws.cell(row=2, column=1, value=subtitle_text)
    s.font = FONT_SUBTITLE
    s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 8


def filter_panel(ws, n_cols, filters, row=4, note=None):
    """Draws a visually distinct 2-row filter panel starting at `row`.

    `filters` is a list of dicts: {label, cell (e.g. "B5"), list_name,
    default}. Row `row` holds upper-case mini-labels; row `row + 1` holds the
    Data-Validation dropdown cells at the exact addresses referenced by the
    EX_*/CA_*/PR_*/RV_* named ranges (e.g. EX_Period -> $B$5). Columns without
    a filter (the spacers between dropdowns) are left as panel-colored gaps.
    If `note` is given, it is written into the remaining columns of the
    dropdown row (after the last filter), describing what each filter drives.

    Returns the row number of the dropdown row.
    """
    label_row, value_row = row, row + 1
    for rr in (label_row, value_row):
        for cc in range(1, n_cols + 1):
            cell = ws.cell(row=rr, column=cc)
            cell.fill = FILL_FILTER_BG
            if rr == value_row:
                cell.border = BORDER_FILTER_BOTTOM

    badge = ws.cell(row=label_row, column=1, value="FILTERS")
    badge.font = FONT_FILTER_TITLE
    badge.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    last_col_idx = 1
    for f in filters:
        col_idx = column_index_from_string(re.match(r"[A-Z]+", f["cell"]).group())
        last_col_idx = max(last_col_idx, col_idx)
        lbl = ws.cell(row=label_row, column=col_idx, value=f["label"].upper())
        lbl.font = FONT_FILTER_LABEL
        lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        val = ws[f["cell"]]
        val.value = f.get("default", "All")
        val.font = FONT_BODY_BOLD
        val.alignment = ALIGN_CENTER
        val.fill = FILL_CARD
        val.border = BORDER_ALL

        dv = DataValidation(type="list", formula1=f"={f['list_name']}", allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(val)

    if note:
        note_col = last_col_idx + 2
        if note_col <= n_cols:
            ws.merge_cells(start_row=value_row, start_column=note_col, end_row=value_row, end_column=n_cols)
            note_cell = ws.cell(row=value_row, column=note_col, value=note)
            note_cell.font = FONT_NOTE
            note_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.row_dimensions[label_row].height = 16
    ws.row_dimensions[value_row].height = 22
    return value_row


def kpi_card(ws, row, col, width, label, value_formula, value_format, accent_color=TEAL, subtitle=None,
              value_font_size=None):
    """Draws a KPI card starting at (row, col), `width` columns wide.
    3 rows tall (label + 2-row value) or 4 rows tall if `subtitle` is given."""
    height = 4 if subtitle else 3
    end_col = col + width - 1
    end_row = row + height - 1
    for rr in range(row, end_row + 1):
        for cc in range(col, end_col + 1):
            cell = ws.cell(row=rr, column=cc)
            cell.fill = FILL_CARD
            cell.border = BORDER_ALL
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=end_col)
    lbl = ws.cell(row=row, column=col, value=label)
    lbl.font = FONT_CARD_LABEL
    lbl.fill = PatternFill("solid", fgColor=accent_color)
    lbl.alignment = ALIGN_CENTER
    ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 2, end_column=end_col)
    val = ws.cell(row=row + 1, column=col, value=value_formula)
    val.font = FONT_KPI_VALUE if value_font_size is None else Font(
        name="Calibri", size=value_font_size, bold=True, color=NAVY)
    val.number_format = value_format
    val.alignment = ALIGN_CENTER
    if subtitle:
        ws.merge_cells(start_row=end_row, start_column=col, end_row=end_row, end_column=end_col)
        sub = ws.cell(row=end_row, column=col, value=subtitle)
        sub.font = FONT_KPI_SUB
        sub.alignment = ALIGN_CENTER
    ws.row_dimensions[row].height = 18
    ws.row_dimensions[row + 1].height = 22
    ws.row_dimensions[row + 2].height = 22
    if subtitle:
        ws.row_dimensions[end_row].height = 14
    return end_row


from openpyxl.drawing.text import RegularTextRun
from openpyxl.chart.title import Title
from openpyxl.chart.text import Text
from openpyxl.drawing.line import LineProperties

# Lightweight, low-contrast tones for chart axes/gridlines so the data -
# not the chart frame - stays the visual focus.
AXIS_GRAY = "BFC7D1"
GRID_GRAY = "E8ECF1"


def chart_title(text, subtitle=None, size=12, color=NAVY, bold=True):
    """Build a chart Title, optionally with a smaller italic gray subtitle line beneath it."""
    cp = CharacterProperties(sz=size * 100, b=bold, solidFill=color)
    pp = ParagraphProperties(defRPr=cp)
    run = RegularTextRun(rPr=cp, t=text)
    paras = [Paragraph(pPr=pp, r=[run])]
    if subtitle:
        cp_sub = CharacterProperties(sz=900, b=False, i=True, solidFill=GRAY_TXT)
        pp_sub = ParagraphProperties(defRPr=cp_sub)
        run_sub = RegularTextRun(rPr=cp_sub, t=subtitle)
        paras.append(Paragraph(pPr=pp_sub, r=[run_sub]))
    return Title(tx=Text(rich=RichText(p=paras)), overlay=False)


def axis_text_props(rot=None, size=900, color=GRAY_TXT):
    """RichText for axis tick labels: smaller, softer gray, with optional rotation."""
    cp = CharacterProperties(sz=size, solidFill=color)
    body = RichTextProperties(rot=rot, vert="horz") if rot is not None else RichTextProperties()
    return RichText(bodyPr=body, p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def style_axis(axis, gridlines=False, rot=None):
    """Apply a light gray axis line, optional faint gridlines, and softened tick labels.

    Excel (for Mac) will not render axis tick labels at all -- neither the
    category names on a category axis nor the numbers on a value axis --
    unless tickLblPos is explicitly set; openpyxl leaves it as None (absent
    from the XML), which Excel treats as "none" rather than the ECMA default
    of "nextTo". delete=False is set alongside for the same reason."""
    axis.delete = False
    axis.tickLblPos = "nextTo"
    axis.spPr = GraphicalProperties(ln=LineProperties(solidFill=AXIS_GRAY, w=9525))
    if gridlines:
        axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill=GRID_GRAY, w=9525)))
    else:
        axis.majorGridlines = None
    axis.txPr = axis_text_props(rot=rot)


def data_labels(numFmt=None, position=None, show_pct=False, size=850, color=TEXT_DARK, bold=False):
    """Standard small data-label config showing the value (or percent) on each data point."""
    cp = CharacterProperties(sz=size, b=bold, solidFill=color)
    txPr = RichText(bodyPr=RichTextProperties(), p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])
    dl = DataLabelList(showVal=not show_pct, showPercent=show_pct, showCatName=False,
                        showSerName=False, showLegendKey=False, showBubbleSize=False)
    if numFmt:
        dl.numFmt = numFmt
    if position:
        dl.dLblPos = position
    dl.txPr = txPr
    return dl


def line_marker(color):
    """Small circular marker matching a line series' color - helps readers track a thin
    trend line back to specific data points without cluttering the chart."""
    return Marker(symbol="circle", size=5,
                   spPr=GraphicalProperties(solidFill=color, ln=LineProperties(solidFill=color)))


def style_chart(chart, title_text, subtitle=None, width=15, height=9, gridlines=True):
    chart.title = chart_title(title_text, subtitle=subtitle)
    chart.width = width
    chart.height = height
    chart.style = 10
    if not isinstance(chart, DoughnutChart):
        # Excel treats an absent varyColors on a single-series bar/line chart as
        # "vary color per point and show one legend entry per category" (pie-like
        # behaviour), instead of one legend entry per series. Doughnut charts
        # want the opposite (varyColors True / absent), so they're excluded.
        chart.varyColors = False
    for axis_name, want_grid in (("x_axis", False), ("y_axis", gridlines)):
        axis = getattr(chart, axis_name, None)
        if axis is not None:
            style_axis(axis, gridlines=want_grid)
    if chart.legend is not None:
        chart.legend.overlay = False


# Display names for series whose legend label is read straight from a Calc_
# table's raw snake_case header (titles_from_data=True). Keyed by that header
# text; falls back to the raw text itself if a name isn't listed here.
SERIES_TITLE_MAP = {
    "revenue": "Revenue",
    "orders": "Orders",
    "sessions": "Sessions",
    "new_customers": "New Customers",
    "conversion_rate": "Conversion Rate",
    "new_revenue": "New Revenue",
    "returning_revenue": "Returning Revenue",
    "units": "Units Sold",
    "units_sold": "Units Sold",
    "view_to_cart_rate": "View → Cart Rate",
    "cart_to_purchase_rate": "Cart → Purchase Rate",
    "view_to_purchase_rate": "View → Purchase Rate",
    "review_count": "Review Volume",
    "avg_rating": "Avg Rating",
}


def set_series_name(ws, series, row, col):
    """Override a chart series' legend label with a human-readable display
    name, looked up via SERIES_TITLE_MAP from the literal text of the header
    cell at (row, col) on `ws`. This only changes the series' own `tx`
    (legend text) -- it does not touch the underlying Calc_ table header
    cell, so structured-reference formulas elsewhere are unaffected."""
    raw = ws.cell(row=row, column=col).value
    series.tx = SeriesLabel(v=SERIES_TITLE_MAP.get(raw, raw))


def linked_table(ws, start_row, start_col, table_name, headers, formula_fns, n_rows, formats=None, widths=None):
    """Builds a styled Excel Table whose cells are formulas (typically cross-sheet
    references into a Calc_ table). `formula_fns` is a list of callables(i)->str,
    one per column, where i is the 0-based row index (0..n_rows-1)."""
    header_row = start_row
    for j, h in enumerate(headers):
        c = ws.cell(row=header_row, column=start_col + j, value=h)
        c.font = FONT_TABLE_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER_WRAP
        c.border = BORDER_ALL
    for i in range(n_rows):
        r = start_row + 1 + i
        for j, fn in enumerate(formula_fns):
            cell = ws.cell(row=r, column=start_col + j, value=fn(i))
            cell.border = BORDER_ALL
            if formats and formats[j]:
                cell.number_format = formats[j]
    first_col_letter = get_column_letter(start_col)
    last_col_letter = get_column_letter(start_col + len(headers) - 1)
    ref = f"{first_col_letter}{header_row}:{last_col_letter}{start_row + n_rows}"
    tbl = Table(displayName=table_name, ref=ref)
    tbl.tableStyleInfo = TABLE_STYLE
    ws.add_table(tbl)
    if widths:
        for j, w in enumerate(widths):
            ws.column_dimensions[get_column_letter(start_col + j)].width = w


def static_table(ws, start_row, start_col, table_name, headers, rows, widths=None,
                  wrap_cols=None, row_height=None):
    """Builds a styled Excel Table of static (literal) values - used for
    documentation/reference tables on the Data Dictionary sheet. `wrap_cols`
    is a set of 0-based column indices that should wrap text and use a taller
    row height (`row_height`)."""
    wrap_cols = wrap_cols or set()
    header_row = start_row
    for j, h in enumerate(headers):
        c = ws.cell(row=header_row, column=start_col + j, value=h)
        c.font = FONT_TABLE_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER_WRAP
        c.border = BORDER_ALL
    for i, row_vals in enumerate(rows):
        r = start_row + 1 + i
        for j, val in enumerate(row_vals):
            cell = ws.cell(row=r, column=start_col + j, value=val)
            cell.border = BORDER_ALL
            if j in wrap_cols:
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="top")
        if row_height:
            ws.row_dimensions[r].height = row_height
    first_col_letter = get_column_letter(start_col)
    last_col_letter = get_column_letter(start_col + len(headers) - 1)
    ref = f"{first_col_letter}{header_row}:{last_col_letter}{start_row + len(rows)}"
    tbl = Table(displayName=table_name, ref=ref)
    tbl.tableStyleInfo = TABLE_STYLE
    ws.add_table(tbl)
    if widths:
        for j, w in enumerate(widths):
            ws.column_dimensions[get_column_letter(start_col + j)].width = w
    return start_row + len(rows)


print("Dashboard helpers ready (dashboard_banner, filter_panel, kpi_card, chart_title)")

# ============================================================================
# SHEET 1: EXECUTIVE OVERVIEW
# ============================================================================
ws_ex = wb.create_sheet("Executive Overview")
kill_gridlines(ws_ex)
set_tab_color(ws_ex, NAVY)
N_COLS_EXEC = 18

dashboard_banner(ws_ex, N_COLS_EXEC, "E-Commerce Performance Dashboard",
                 "Executive Overview  |  Revenue, Orders, Customers & Conversion")

# -- Filter panel (rows 4-5) ---------------------------------------------------
filter_panel(ws_ex, N_COLS_EXEC, [
    {"label": "Period", "cell": "B5", "list_name": "PeriodList", "default": "All Time"},
    {"label": "Category", "cell": "D5", "list_name": "CategoryList", "default": "All"},
    {"label": "Country", "cell": "F5", "list_name": "CountryList", "default": "All"},
    {"label": "Trend View", "cell": "H5", "list_name": "TrendViewList", "default": "Month"},
], note="Period, Category & Country drive Revenue and Units Sold. Orders, Customers, AOV, "
        "Items/Order and Conversion Rate respond to Period & Country (category-independent). "
        "Repeat Purchase Rate and catalog KPIs are All-Time. Trend View switches the two trend "
        "charts below between Year, Quarter and Month.")

# -- Primary KPI cards (row 7, 6 cards x 3 cols) ------------------------------
SUB_PERIOD_CAT_COUNTRY = '="Period: "&EX_Period&"  |  Category: "&EX_Category&"  |  Country: "&EX_Country'
SUB_PERIOD_COUNTRY = '="Period: "&EX_Period&"  |  Country: "&EX_Country'
SUB_ALL_TIME = "All-time metric"

primary_kpis = [
    ("TOTAL REVENUE", "=KPI_Revenue", "$#,##0", NAVY, SUB_PERIOD_CAT_COUNTRY),
    ("TOTAL ORDERS", "=KPI_Orders", "#,##0", TEAL, SUB_PERIOD_COUNTRY),
    ("PAYING CUSTOMERS", "=KPI_Customers", "#,##0", GOLD, SUB_PERIOD_COUNTRY),
    ("AVG ORDER VALUE", "=KPI_AOV", "$#,##0.00", CORAL, SUB_PERIOD_COUNTRY),
    ("CONVERSION RATE", "=KPI_ConversionRate", "0.0%", PURPLE, SUB_PERIOD_COUNTRY),
    ("REPEAT PURCHASE RATE", "=KPI_RepeatRate", "0.0%", GREEN, SUB_ALL_TIME),
]
PRIMARY_ROW = 7
for i, (label, formula, fmt, accent, subtitle) in enumerate(primary_kpis):
    col = i * 3 + 1
    kpi_card(ws_ex, PRIMARY_ROW, col, 3, label, formula, fmt, accent_color=accent, subtitle=subtitle)

# -- Secondary KPI cards (row 12, 6 cards x 3 cols) ---------------------------
secondary_kpis = [
    ("TOTAL UNITS SOLD (PERIOD)", "=KPI_Units", "#,##0"),
    ("AVG ITEMS / ORDER (PERIOD)", "=KPI_ItemsPerOrder", "0.00"),
    ("REGISTERED USERS (ALL-TIME)", "=KPI_RegisteredUsers", "#,##0"),
    ("ACTIVE USERS (ALL-TIME)", "=KPI_ActiveUsers", "#,##0"),
    ("TOTAL PRODUCTS (ALL-TIME)", "=KPI_TotalProducts", "#,##0"),
    ("PRODUCTS WITH SALES (ALL-TIME)", "=KPI_ProductsSold", "#,##0"),
]
SECONDARY_ROW = 12
for i, (label, formula, fmt) in enumerate(secondary_kpis):
    col = i * 3 + 1
    kpi_card(ws_ex, SECONDARY_ROW, col, 3, label, formula, fmt, accent_color=SLATE)

print("Executive Overview: banner, filter panel, and KPI cards written")

# -- Section title for charts -------------------------------------------------
ws_ex.merge_cells(start_row=16, start_column=1, end_row=16, end_column=N_COLS_EXEC)
sect = ws_ex.cell(row=16, column=1, value="Trends & Breakdowns")
sect.font = FONT_SECTION
sect.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_ex.row_dimensions[16].height = 22

# -- Chart 1: Revenue & Orders Trend (combo: bar + line) -----------------------
chart1 = BarChart()
chart1.type = "col"
data = Reference(ws_exec, min_col=2, min_row=19, max_row=60)
cats = Reference(ws_exec, min_col=1, min_row=20, max_row=60)
chart1.add_data(data, titles_from_data=True)
chart1.set_categories(cats)
chart1.y_axis.numFmt = '$#,##0'
chart1.series[0].graphicalProperties.solidFill = NAVY
set_series_name(ws_exec, chart1.series[0], 19, 2)

chart1_line = LineChart()
data2 = Reference(ws_exec, min_col=3, min_row=19, max_row=60)
chart1_line.add_data(data2, titles_from_data=True)
set_series_name(ws_exec, chart1_line.series[0], 19, 3)
chart1_line.series[0].graphicalProperties.line.solidFill = GOLD
chart1_line.series[0].graphicalProperties.line.width = 20000
chart1_line.series[0].marker = line_marker(GOLD)
chart1_line.y_axis.axId = 200
chart1_line.y_axis.title = "Orders"
chart1_line.y_axis.numFmt = '#,##0'
chart1.y_axis.crosses = "max"
chart1 += chart1_line
style_chart(chart1, "Revenue & Orders Trend",
            subtitle="Bars = Revenue (left axis)   |   Line = Orders (right axis)")
chart1.x_axis.tickLblSkip = 3
style_axis(chart1_line.y_axis, gridlines=False)
ws_ex.add_chart(chart1, "A17")

# -- Chart 2: Revenue by Category (bar) ---------------------------------------
chart2 = BarChart()
chart2.type = "col"
data = Reference(ws_exec, min_col=9, min_row=3, max_row=13)
cats = Reference(ws_exec, min_col=8, min_row=4, max_row=13)
chart2.add_data(data, titles_from_data=True)
chart2.set_categories(cats)
style_chart(chart2, "Revenue by Category",
            subtitle="Total revenue for the selected Period & Country, by product category")
chart2.y_axis.numFmt = '$#,##0'
chart2.legend = None
chart2.series[0].graphicalProperties.solidFill = TEAL
chart2.series[0].dLbls = data_labels(numFmt='$#,##0,"K"', position='outEnd')
style_axis(chart2.x_axis, rot=-2700000)
ws_ex.add_chart(chart2, "J17")

# -- Chart 3: Sessions, New Customers & Conversion Rate Trend (combo) ----------
chart3 = BarChart()
chart3.type = "col"
data = Reference(ws_exec, min_col=4, max_col=5, min_row=19, max_row=60)
cats = Reference(ws_exec, min_col=1, min_row=20, max_row=60)
chart3.add_data(data, titles_from_data=True)
chart3.set_categories(cats)
chart3.y_axis.numFmt = '#,##0'
chart3.series[0].graphicalProperties.solidFill = GOLD
chart3.series[1].graphicalProperties.solidFill = TEAL
set_series_name(ws_exec, chart3.series[0], 19, 4)
set_series_name(ws_exec, chart3.series[1], 19, 5)

chart3_line = LineChart()
data2 = Reference(ws_exec, min_col=6, min_row=19, max_row=60)
chart3_line.add_data(data2, titles_from_data=True)
set_series_name(ws_exec, chart3_line.series[0], 19, 6)
chart3_line.series[0].graphicalProperties.line.solidFill = CORAL
chart3_line.series[0].graphicalProperties.line.width = 20000
chart3_line.series[0].marker = line_marker(CORAL)
chart3_line.y_axis.axId = 200
chart3_line.y_axis.title = "Conversion Rate"
chart3_line.y_axis.numFmt = '0.0%'
chart3.y_axis.crosses = "max"
chart3 += chart3_line
style_chart(chart3, "Sessions, New Customers & Conversion Rate Trend",
            subtitle="Bars = Sessions & New Customers (left axis)   |   Line = Conversion Rate (right axis)")
chart3.x_axis.tickLblSkip = 3
style_axis(chart3_line.y_axis, gridlines=False)
ws_ex.add_chart(chart3, "A36")

# -- Chart 4: Revenue by Top 10 Countries (bar) --------------------------------
chart4 = BarChart()
chart4.type = "col"
data = Reference(ws_exec, min_col=15, min_row=3, max_row=13)
cats = Reference(ws_exec, min_col=14, min_row=4, max_row=13)
chart4.add_data(data, titles_from_data=True)
chart4.set_categories(cats)
style_chart(chart4, "Revenue by Country (Top 10)",
            subtitle="Highest-revenue countries for the selected Period & Category, ranked descending")
chart4.y_axis.numFmt = '$#,##0'
chart4.legend = None
chart4.series[0].graphicalProperties.solidFill = GOLD
chart4.series[0].dLbls = data_labels(numFmt='$#,##0,"K"', position='outEnd')
ws_ex.add_chart(chart4, "J36")

# -- Chart 5: Conversion Funnel (horizontal bar, 4 stages, all-time) -----------
chart5 = BarChart()
chart5.type = "bar"
data = Reference(ws_exec, min_col=21, min_row=3, max_row=7)
cats = Reference(ws_exec, min_col=20, min_row=4, max_row=7)
chart5.add_data(data, titles_from_data=True)
chart5.set_categories(cats)
style_chart(chart5, "Conversion Funnel (All-Time)",
            subtitle="Sessions → Product Views → Add to Cart → Purchases (top-to-bottom = funnel order)")
chart5.legend = None
chart5.series[0].graphicalProperties.solidFill = CORAL
chart5.series[0].data_points = [
    DataPoint(idx=0, spPr=GraphicalProperties(solidFill=NAVY)),
    DataPoint(idx=1, spPr=GraphicalProperties(solidFill=BLUE)),
    DataPoint(idx=2, spPr=GraphicalProperties(solidFill=TEAL)),
    DataPoint(idx=3, spPr=GraphicalProperties(solidFill=CORAL)),
]
chart5.series[0].dLbls = data_labels(numFmt='#,##0', position='outEnd')
chart5.x_axis.scaling.orientation = "maxMin"
ws_ex.add_chart(chart5, "A55")

# -- Key Insights panel (J55:R72) ----------------------------------------------
ws_ex.merge_cells(start_row=55, start_column=10, end_row=55, end_column=N_COLS_EXEC)
ins_title = ws_ex.cell(row=55, column=10, value="Key Insights")
ins_title.font = FONT_SECTION
ins_title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_ex.row_dimensions[55].height = 22

insight_formulas = [
    '="Top category by revenue (selected period/country): " '
    '& INDEX(Calc_Executive!H4:H13,MATCH(MAX(Calc_Executive!I4:I13),Calc_Executive!I4:I13,0)) '
    '& " (" & TEXT(IFERROR(MAX(Calc_Executive!I4:I13)/SUM(Calc_Executive!I4:I13),0),"0.0%") '
    '& " of filtered revenue)"',
    '="Top market (selected period/category): " '
    '& INDEX(Calc_Executive!N4:N13,MATCH(MAX(Calc_Executive!O4:O13),Calc_Executive!O4:O13,0)) '
    '& " contributes " & TEXT(IFERROR(MAX(Calc_Executive!O4:O13)/SUM(Calc_Executive!O4:O13),0),"0.0%") '
    '& " of filtered revenue"',
    '="Repeat purchase rate is " & TEXT(KPI_RepeatRate,"0.0%") & " - " '
    '& COUNTIFS(tbl_cust_summary[total_orders],">1") & " of " & COUNTA(tbl_cust_summary[user_id]) '
    '& " customers have ordered more than once (All-Time)"',
    '="Funnel (All-Time): " & TEXT(Calc_Executive!U4,"#,##0") & " sessions -> " '
    '& TEXT(Calc_Executive!U5,"#,##0") & " product views -> " & TEXT(Calc_Executive!U6,"#,##0") '
    '& " added to cart -> " & TEXT(Calc_Executive!U7,"#,##0") & " purchases " '
    '& "(" & TEXT(IFERROR(Calc_Executive!U7/Calc_Executive!U6,0),"0.0%") & " cart-to-purchase)"',
    '="Average order value is " & TEXT(KPI_AOV,"$#,##0.00") & " across " & TEXT(KPI_Orders,"#,##0") '
    '& " orders for the selected filters"',
    '="Catalog (All-Time): " & TEXT(KPI_ProductsSold,"#,##0") & " of " & TEXT(KPI_TotalProducts,"#,##0") '
    '& " products have generated at least one sale"',
]
for i, f in enumerate(insight_formulas):
    r = 56 + i * 2
    ws_ex.merge_cells(start_row=r, start_column=10, end_row=r + 1, end_column=N_COLS_EXEC)
    cell = ws_ex.cell(row=r, column=10, value=f)
    cell.font = FONT_BODY
    cell.alignment = ALIGN_LEFT_TOP
    cell.fill = FILL_CARD
    cell.border = BORDER_ALL

# -- Column widths --------------------------------------------------------------
for cc in range(1, N_COLS_EXEC + 1):
    ws_ex.column_dimensions[get_column_letter(cc)].width = 10

ws_ex.sheet_view.zoomScale = 85

print("Executive Overview: charts and key-insights panel written")

# ============================================================================
# SHEET 2: CUSTOMER ANALYTICS
# ============================================================================
ws_cd = wb.create_sheet("Customer Analytics")
kill_gridlines(ws_cd)
set_tab_color(ws_cd, TEAL)
N_COLS_CUST = 18

dashboard_banner(ws_cd, N_COLS_CUST, "E-Commerce Performance Dashboard",
                 "Customer Analytics  |  Segmentation, Loyalty, Geography & Engagement")

# -- Filter panel (rows 4-5) ---------------------------------------------------
filter_panel(ws_cd, N_COLS_CUST, [
    {"label": "Period", "cell": "B5", "list_name": "PeriodList", "default": "All Time"},
    {"label": "Customer Type", "cell": "D5", "list_name": "CustomerTypeList", "default": "All"},
    {"label": "Country", "cell": "F5", "list_name": "CountryList", "default": "All"},
    {"label": "Trend View", "cell": "H5", "list_name": "TrendViewList", "default": "Month"},
], note="Period, Customer Type & Country drive Active Customers, Revenue, Orders, AOV, Avg "
        "Revenue/Customer and the Top 10 Customers table. Loyalty Tier, Age Group, Country and "
        "Device segmentation respond to Period & Country. New vs Returning and the Revenue Trend "
        "are Period + Country aware (the New/Returning split itself is an all-time, lifetime "
        "classification). Purchase Frequency and the lower KPI row are All-Time. Trend View "
        "switches the Revenue Trend chart between Year, Quarter and Month.")

# -- Primary KPI cards (row 7, 6 cards x 3 cols) -------------------------------
SUB_CA_PERIOD_TYPE_COUNTRY = '="Period: "&CA_Period&"  |  Type: "&CA_CustomerType&"  |  Country: "&CA_Country'
SUB_CA_ALL_TIME = "All-time metric"

ca_primary_kpis = [
    ("ACTIVE CUSTOMERS (PERIOD)", "=SUM(tbl_cust_loyalty[customers])", "#,##0", NAVY, SUB_CA_PERIOD_TYPE_COUNTRY),
    ("REVENUE (PERIOD)", "=SUM(tbl_cust_loyalty[revenue])", "$#,##0", TEAL, SUB_CA_PERIOD_TYPE_COUNTRY),
    ("ORDERS (PERIOD)", "=SUM(tbl_cust_loyalty[orders])", "#,##0", GOLD, SUB_CA_PERIOD_TYPE_COUNTRY),
    ("AVG ORDER VALUE (PERIOD)", "=IFERROR(SUM(tbl_cust_loyalty[revenue])/SUM(tbl_cust_loyalty[orders]),0)",
     "$#,##0.00", CORAL, SUB_CA_PERIOD_TYPE_COUNTRY),
    ("AVG REVENUE / CUSTOMER (PERIOD)", "=IFERROR(SUM(tbl_cust_loyalty[revenue])/SUM(tbl_cust_loyalty[customers]),0)",
     "$#,##0.00", PURPLE, SUB_CA_PERIOD_TYPE_COUNTRY),
    ("REPEAT PURCHASE RATE (ALL-TIME)", "=KPI_RepeatRate", "0.0%", GREEN, SUB_CA_ALL_TIME),
]
CA_PRIMARY_ROW = 7
for i, (label, formula, fmt, accent, subtitle) in enumerate(ca_primary_kpis):
    col = i * 3 + 1
    kpi_card(ws_cd, CA_PRIMARY_ROW, col, 3, label, formula, fmt, accent_color=accent, subtitle=subtitle)

# -- Secondary KPI cards (row 12, 6 cards x 3 cols, all-time) -------------------
ca_secondary_kpis = [
    ("PAYING CUSTOMERS (ALL-TIME)", "=COUNTA(tbl_cust_summary[user_id])", "#,##0"),
    ("NEW CUSTOMERS (ALL-TIME)", '=COUNTIFS(tbl_cust_summary[customer_type],"New")', "#,##0"),
    ("RETURNING CUSTOMERS (ALL-TIME)", '=COUNTIFS(tbl_cust_summary[customer_type],"Returning")', "#,##0"),
    ("AVG ORDERS / CUSTOMER (ALL-TIME)", "=AVERAGE(tbl_cust_summary[total_orders])", "0.00"),
    ("AVG LIFETIME REVENUE / CUSTOMER (ALL-TIME)", "=AVERAGE(tbl_cust_summary[total_revenue])", "$#,##0.00"),
    ("AVG SESSIONS / CUSTOMER (ALL-TIME)", "=AVERAGE(tbl_cust_summary[sessions_count])", "0.0"),
]
CA_SECONDARY_ROW = 12
for i, (label, formula, fmt) in enumerate(ca_secondary_kpis):
    col = i * 3 + 1
    kpi_card(ws_cd, CA_SECONDARY_ROW, col, 3, label, formula, fmt, accent_color=SLATE)

print("Customer Analytics: banner, filter panel, and KPI cards written")

# -- Section title for charts -------------------------------------------------
ws_cd.merge_cells(start_row=16, start_column=1, end_row=16, end_column=N_COLS_CUST)
sect = ws_cd.cell(row=16, column=1, value="Segmentation & Engagement")
sect.font = FONT_SECTION
sect.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_cd.row_dimensions[16].height = 22

# -- Chart 1: Customers: New vs Returning (donut) -------------------------------
chart_donut = DoughnutChart()
data = Reference(ws_cust, min_col=31, min_row=3, max_row=5)
cats = Reference(ws_cust, min_col=30, min_row=4, max_row=5)
chart_donut.add_data(data, titles_from_data=True)
chart_donut.set_categories(cats)
style_chart(chart_donut, "Customers: New vs Returning",
            subtitle="Share of paying customers who are new vs. returning (All-Time)")
chart_donut.dLbls = data_labels(show_pct=True, numFmt='0.0%')
s = chart_donut.series[0]
s.data_points = [
    DataPoint(idx=0, spPr=GraphicalProperties(solidFill=TEAL)),
    DataPoint(idx=1, spPr=GraphicalProperties(solidFill=GOLD)),
]
ws_cd.add_chart(chart_donut, "A17")

# -- Chart 2: Revenue by Loyalty Tier (bar) -------------------------------------
chart_loy = BarChart()
chart_loy.type = "col"
data = Reference(ws_cust, min_col=25, min_row=3, max_row=7)
cats = Reference(ws_cust, min_col=23, min_row=4, max_row=7)
chart_loy.add_data(data, titles_from_data=True)
chart_loy.set_categories(cats)
style_chart(chart_loy, "Revenue by Loyalty Tier",
            subtitle="Total revenue by loyalty tier (Bronze → Platinum), selected Period & Country")
chart_loy.y_axis.numFmt = '$#,##0'
chart_loy.legend = None
chart_loy.series[0].graphicalProperties.solidFill = PURPLE
chart_loy.series[0].dLbls = data_labels(numFmt='$#,##0,"K"', position='outEnd')
ws_cd.add_chart(chart_loy, "J17")

# -- Chart 3: Revenue by Age Group (bar) ----------------------------------------
chart_age = BarChart()
chart_age.type = "col"
data = Reference(ws_cust, min_col=25, min_row=19, max_row=24)
cats = Reference(ws_cust, min_col=23, min_row=20, max_row=24)
chart_age.add_data(data, titles_from_data=True)
chart_age.set_categories(cats)
style_chart(chart_age, "Revenue by Age Group",
            subtitle="Total revenue by customer age group, selected Period & Country")
chart_age.y_axis.numFmt = '$#,##0'
chart_age.legend = None
chart_age.series[0].graphicalProperties.solidFill = BLUE
chart_age.series[0].dLbls = data_labels(numFmt='$#,##0,"K"', position='outEnd')
ws_cd.add_chart(chart_age, "A36")

# -- Chart 4: Customers by Country (bar, Top 10) --------------------------------
chart_geo = BarChart()
chart_geo.type = "col"
data = Reference(ws_cust, min_col=38, min_row=3, max_row=13)
cats = Reference(ws_cust, min_col=37, min_row=4, max_row=13)
chart_geo.add_data(data, titles_from_data=True)
chart_geo.set_categories(cats)
style_chart(chart_geo, "Customers by Country (Top 10)",
            subtitle="Countries with the most paying customers, selected Period & Customer Type, ranked descending")
chart_geo.y_axis.numFmt = '#,##0'
chart_geo.legend = None
chart_geo.series[0].graphicalProperties.solidFill = GOLD
chart_geo.series[0].dLbls = data_labels(numFmt='#,##0', position='outEnd')
ws_cd.add_chart(chart_geo, "J36")

# -- Chart 5: Purchase Frequency Distribution (bar, all-time) -------------------
chart_freq = BarChart()
chart_freq.type = "col"
data = Reference(ws_cust, min_col=32, min_row=9, max_row=13)
cats = Reference(ws_cust, min_col=30, min_row=10, max_row=13)
chart_freq.add_data(data, titles_from_data=True)
chart_freq.set_categories(cats)
style_chart(chart_freq, "Purchase Frequency Distribution (All-Time)",
            subtitle="Number of customers by lifetime order count (1, 2, 3, 4+)")
chart_freq.y_axis.numFmt = '#,##0'
chart_freq.legend = None
chart_freq.series[0].graphicalProperties.solidFill = CORAL
chart_freq.series[0].dLbls = data_labels(numFmt='#,##0', position='outEnd')
ws_cd.add_chart(chart_freq, "A55")

# -- Chart 6: Engagement & Conversion by Device (combo) -------------------------
chart_dev = BarChart()
chart_dev.type = "col"
data = Reference(ws_cust, min_col=31, min_row=17, max_row=20)
cats = Reference(ws_cust, min_col=30, min_row=18, max_row=20)
chart_dev.add_data(data, titles_from_data=True)
chart_dev.set_categories(cats)
chart_dev.y_axis.numFmt = '#,##0'
chart_dev.series[0].graphicalProperties.solidFill = TEAL
chart_dev.series[0].dLbls = data_labels(numFmt='#,##0', position='outEnd')
set_series_name(ws_cust, chart_dev.series[0], 17, 31)

chart_dev_line = LineChart()
data2 = Reference(ws_cust, min_col=33, min_row=17, max_row=20)
chart_dev_line.add_data(data2, titles_from_data=True)
set_series_name(ws_cust, chart_dev_line.series[0], 17, 33)
chart_dev_line.series[0].graphicalProperties.line.solidFill = CORAL
chart_dev_line.series[0].graphicalProperties.line.width = 20000
chart_dev_line.series[0].marker = line_marker(CORAL)
chart_dev_line.series[0].dLbls = data_labels(numFmt='0.0%', position='t', color=CORAL, bold=True)
chart_dev_line.y_axis.axId = 200
chart_dev_line.y_axis.title = "Conversion Rate"
chart_dev_line.y_axis.numFmt = '0.0%'
chart_dev.y_axis.crosses = "max"
chart_dev += chart_dev_line
style_chart(chart_dev, "Engagement & Conversion by Device",
            subtitle="Sessions (bars, left axis) and conversion rate (line, right axis) by device type")
style_axis(chart_dev_line.y_axis, gridlines=False)
ws_cd.add_chart(chart_dev, "J55")

# -- Chart 7: Revenue Trend: New vs Returning Customers (stacked area, full width)
chart_trend = AreaChart()
chart_trend.grouping = "stacked"
chart_trend.overlap = 100
data = Reference(ws_cust, min_col=48, max_col=49, min_row=3, max_row=44)
cats = Reference(ws_cust, min_col=47, min_row=4, max_row=44)
chart_trend.add_data(data, titles_from_data=True)
chart_trend.set_categories(cats)
set_series_name(ws_cust, chart_trend.series[0], 3, 48)
set_series_name(ws_cust, chart_trend.series[1], 3, 49)
style_chart(chart_trend, "Revenue Trend: New vs Returning Customers",
            subtitle="Monthly revenue contribution from new vs. returning customers (stacked)",
            width=30, height=9)
chart_trend.y_axis.numFmt = '$#,##0'
chart_trend.x_axis.tickLblSkip = 3
chart_trend.series[0].graphicalProperties.solidFill = TEAL
chart_trend.series[1].graphicalProperties.solidFill = GOLD
ws_cd.add_chart(chart_trend, "A74")

print("Customer Analytics: charts written")

# -- Top 10 Customers table (full width) ----------------------------------------
ws_cd.merge_cells(start_row=93, start_column=1, end_row=93, end_column=N_COLS_CUST)
sect2 = ws_cd.cell(row=93, column=1, value="Top 10 Customers by Revenue")
sect2.font = FONT_SECTION
sect2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_cd.row_dimensions[93].height = 22

ws_cd.merge_cells(start_row=94, start_column=1, end_row=94, end_column=N_COLS_CUST)
sub2 = ws_cd.cell(row=94, column=1, value="Re-ranks live as the Period, Customer Type & Country filters change.")
sub2.font = FONT_NOTE
sub2.alignment = Alignment(horizontal="left", vertical="center", indent=1)

top_cust_headers = ["Rank", "User ID", "Country", "Loyalty Tier", "Customer Type",
                     "Orders (Period)", "Revenue (Period)", "Avg Order Value"]
top_cust_src_cols = ["AK", "AM", "AN", "AO", "AP", "AQ", "AR", "AS"]
top_cust_formats = [None, None, None, None, None, "#,##0", "$#,##0.00", "$#,##0.00"]
linked_table(
    ws_cd, 95, 1, "tbl_dash_top_customers", top_cust_headers,
    [(lambda i, col=col: f"=Calc_Customers!{col}{27 + i}") for col in top_cust_src_cols],
    10, formats=top_cust_formats,
)

# -- Column widths ----------------------------------------------------------------
for cc in range(1, N_COLS_CUST + 1):
    ws_cd.column_dimensions[get_column_letter(cc)].width = 10

ws_cd.sheet_view.zoomScale = 85

print("Customer Analytics: Top 10 Customers table written")

# ============================================================================
# SHEET 3: PRODUCT & REVENUE ANALYTICS
# ============================================================================
ws_pd = wb.create_sheet("Product & Revenue")
kill_gridlines(ws_pd)
set_tab_color(ws_pd, GOLD)
N_COLS_PROD = 18

dashboard_banner(ws_pd, N_COLS_PROD, "E-Commerce Performance Dashboard",
                 "Product & Revenue Analytics  |  Category, Subcategory & Product Performance")

# -- Filter panel (rows 4-5) ---------------------------------------------------
filter_panel(ws_pd, N_COLS_PROD, [
    {"label": "Period", "cell": "B5", "list_name": "PeriodList", "default": "All Time"},
    {"label": "Category", "cell": "D5", "list_name": "CategoryList", "default": "All"},
    {"label": "Subcategory", "cell": "F5", "list_name": "SubcategoryList", "default": "All"},
    {"label": "Country", "cell": "H5", "list_name": "CountryList", "default": "All"},
    {"label": "Trend View", "cell": "J5", "list_name": "TrendViewList", "default": "Month"},
], note="Period, Category, Subcategory & Country drive Revenue, Units, Order Lines, Revenue/Line, "
        "Avg Selling Price, % of Total Revenue, the Top Products chart/table and the Category "
        "Deep-Dive. "
        "Category & Subcategory alone drive the All-Time row below. Top Subcategories and the "
        "Funnel/Combo charts are Period + Country aware (category rows are static). Missed "
        "Opportunity and Most-Viewed Products are All-Time, not filter-connected. Trend View "
        "switches the Revenue & Units Trend between Year, Quarter and Month.")

# -- Category/Subcategory dimension matches (reused across KPI cards) ----------
_pd_category_match = dim_match_expr("PR_Category", "tbl_products[category]")
_pd_subcategory_match = dim_match_expr("PR_Subcategory", "tbl_products[subcategory]")
_pd_filter_match = f"{_pd_category_match}*{_pd_subcategory_match}"

# -- Primary KPI cards (row 7, 6 cards x 3 cols, Period+Country+Cat+Subcat aware)
SUB_PD_FULL = ('="Period: "&PR_Period&"  |  Cat: "&PR_Category&"  |  Subcat: "&PR_Subcategory'
               '&"  |  Country: "&PR_Country')

pd_primary_kpis = [
    ("REVENUE (PERIOD)", f"=SUMPRODUCT({_pd_filter_match}*tbl_products[period_revenue])",
     "$#,##0", NAVY, SUB_PD_FULL),
    ("UNITS SOLD (PERIOD)", f"=SUMPRODUCT({_pd_filter_match}*tbl_products[period_units])",
     "#,##0", TEAL, SUB_PD_FULL),
    ("ORDER LINES (PERIOD)", f"=SUMPRODUCT({_pd_filter_match}*tbl_products[period_orders])",
     "#,##0", GOLD, SUB_PD_FULL),
    ("REVENUE / ORDER LINE (PERIOD)",
     f"=IFERROR(SUMPRODUCT({_pd_filter_match}*tbl_products[period_revenue])"
     f"/SUMPRODUCT({_pd_filter_match}*tbl_products[period_orders]),0)",
     "$#,##0.00", CORAL, SUB_PD_FULL),
    ("AVG SELLING PRICE (PERIOD)",
     f"=IFERROR(SUMPRODUCT({_pd_filter_match}*tbl_products[period_revenue])"
     f"/SUMPRODUCT({_pd_filter_match}*tbl_products[period_units]),0)",
     "$#,##0.00", PURPLE, SUB_PD_FULL),
    ("% OF TOTAL REVENUE (PERIOD)",
     f"=IFERROR(SUMPRODUCT({_pd_filter_match}*tbl_products[period_revenue])"
     f"/SUM(tbl_products[period_revenue]),0)",
     "0.0%", GREEN, SUB_PD_FULL),
]
PD_PRIMARY_ROW = 7
for i, (label, formula, fmt, accent, subtitle) in enumerate(pd_primary_kpis):
    col = i * 3 + 1
    kpi_card(ws_pd, PD_PRIMARY_ROW, col, 3, label, formula, fmt, accent_color=accent, subtitle=subtitle)

# -- Secondary KPI cards (row 12, 6 cards x 3 cols, Category+Subcategory, All-Time)
SUB_PD_CATSUB = '="Cat: "&PR_Category&"  |  Subcat: "&PR_Subcategory&"  (All-Time, all periods/countries)"'

pd_secondary_kpis = [
    ("PRODUCTS IN SELECTION", f"=SUMPRODUCT({_pd_filter_match}*1)", "#,##0"),
    ("PRODUCTS WITH SALES (ALL-TIME)",
     f"=SUMPRODUCT({_pd_filter_match}*(tbl_products[units_sold]>0))", "#,##0"),
    ("AVG RATING (ALL-TIME)",
     f"=IFERROR(SUMPRODUCT({_pd_filter_match}*tbl_products[rating_avg]*(tbl_products[rating_avg]>0))"
     f"/SUMPRODUCT({_pd_filter_match}*(tbl_products[rating_avg]>0)),0)", "0.00"),
    ("PRODUCT VIEWS (ALL-TIME)", f"=SUMPRODUCT({_pd_filter_match}*tbl_products[total_views])", "#,##0"),
    ("ADD TO CART (ALL-TIME)", f"=SUMPRODUCT({_pd_filter_match}*tbl_products[total_add_to_cart])", "#,##0"),
    ("VIEW -> PURCHASE RATE (ALL-TIME)",
     f"=IFERROR(SUMPRODUCT({_pd_filter_match}*tbl_products[units_sold])"
     f"/SUMPRODUCT({_pd_filter_match}*tbl_products[total_views]),0)", "0.0%"),
]
PD_SECONDARY_ROW = 12
for i, (label, formula, fmt) in enumerate(pd_secondary_kpis):
    col = i * 3 + 1
    kpi_card(ws_pd, PD_SECONDARY_ROW, col, 3, label, formula, fmt, accent_color=SLATE, subtitle=SUB_PD_CATSUB)

print("Product & Revenue: banner, filter panel, and KPI cards written")

# -- Section title for charts -------------------------------------------------
ws_pd.merge_cells(start_row=16, start_column=1, end_row=16, end_column=N_COLS_PROD)
sect = ws_pd.cell(row=16, column=1, value="Category, Subcategory & Product Performance")
sect.font = FONT_SECTION
sect.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_pd.row_dimensions[16].height = 22

# -- Chart 1: Revenue & Units Trend (combo, switchable) ---------------------------
chart_trend = BarChart()
chart_trend.type = "col"
data = Reference(ws_prod, min_col=2, min_row=18, max_row=59)
cats = Reference(ws_prod, min_col=1, min_row=19, max_row=59)
chart_trend.add_data(data, titles_from_data=True)
chart_trend.set_categories(cats)
chart_trend.series[0].graphicalProperties.solidFill = NAVY
chart_trend.y_axis.numFmt = '$#,##0'
set_series_name(ws_prod, chart_trend.series[0], 18, 2)

chart_trend_line = LineChart()
data2 = Reference(ws_prod, min_col=3, min_row=18, max_row=59)
chart_trend_line.add_data(data2, titles_from_data=True)
set_series_name(ws_prod, chart_trend_line.series[0], 18, 3)
chart_trend_line.series[0].graphicalProperties.line.solidFill = CORAL
chart_trend_line.series[0].graphicalProperties.line.width = 20000
chart_trend_line.series[0].marker = line_marker(CORAL)
chart_trend_line.y_axis.axId = 200
chart_trend_line.y_axis.title = "Units Sold"
chart_trend_line.y_axis.numFmt = '#,##0'
chart_trend.y_axis.crosses = "max"
chart_trend += chart_trend_line
style_chart(chart_trend, "Revenue & Units Trend",
            subtitle="Bars = Revenue (left axis)   |   Line = Units Sold (right axis)")
chart_trend.x_axis.tickLblSkip = 3
style_axis(chart_trend_line.y_axis, gridlines=False)
ws_pd.add_chart(chart_trend, "A17")

# -- Chart 2: Top 10 Subcategories by Revenue (bar) -------------------------------
chart_subcat = BarChart()
chart_subcat.type = "col"
data = Reference(ws_prod, min_col=16, min_row=3, max_row=13)
cats = Reference(ws_prod, min_col=14, min_row=4, max_row=13)
chart_subcat.add_data(data, titles_from_data=True)
chart_subcat.set_categories(cats)
style_chart(chart_subcat, "Top 10 Subcategories by Revenue",
            subtitle="Highest-revenue subcategories for the selected filters, ranked descending")
chart_subcat.y_axis.numFmt = '$#,##0'
chart_subcat.legend = None
chart_subcat.series[0].graphicalProperties.solidFill = GOLD
chart_subcat.series[0].dLbls = data_labels(numFmt='$#,##0,"K"', position='outEnd')
style_axis(chart_subcat.x_axis, rot=-2700000)
ws_pd.add_chart(chart_subcat, "J17")

# -- Chart 3: Top 10 Products by Revenue (horizontal bar) -------------------------
chart_topprod = BarChart()
chart_topprod.type = "bar"
data = Reference(ws_prod, min_col=29, min_row=3, max_row=13)
cats = Reference(ws_prod, min_col=23, min_row=4, max_row=13)
chart_topprod.add_data(data, titles_from_data=True)
chart_topprod.set_categories(cats)
style_chart(chart_topprod, "Top 10 Products by Revenue",
            subtitle="Highest-revenue individual products for the selected filters - top bar = #1")
chart_topprod.y_axis.numFmt = '$#,##0'
chart_topprod.legend = None
chart_topprod.series[0].graphicalProperties.solidFill = CORAL
chart_topprod.series[0].dLbls = data_labels(numFmt='$#,##0,"K"', position='outEnd')
chart_topprod.x_axis.scaling.orientation = "maxMin"
ws_pd.add_chart(chart_topprod, "A36")

# -- Chart 4: Top 10 Most-Viewed Products (horizontal bar, all-time) --------------
chart_viewed = BarChart()
chart_viewed.type = "bar"
data = Reference(ws_prod, min_col=51, min_row=3, max_row=13)
cats = Reference(ws_prod, min_col=49, min_row=4, max_row=13)
chart_viewed.add_data(data, titles_from_data=True)
chart_viewed.set_categories(cats)
style_chart(chart_viewed, "Top 10 Most-Viewed Products (All-Time)",
            subtitle="Most product-page views, regardless of whether they converted - top bar = #1")
chart_viewed.y_axis.numFmt = '#,##0'
chart_viewed.legend = None
chart_viewed.series[0].graphicalProperties.solidFill = PURPLE
chart_viewed.series[0].dLbls = data_labels(numFmt='#,##0', position='outEnd')
chart_viewed.x_axis.scaling.orientation = "maxMin"
ws_pd.add_chart(chart_viewed, "J36")

# -- Chart 5: Conversion Funnel Rates by Category (clustered bar, all-time) -------
chart_conv = BarChart()
chart_conv.type = "col"
chart_conv.grouping = "clustered"
data = Reference(ws_prod, min_col=8, max_col=10, min_row=3, max_row=13)
cats = Reference(ws_prod, min_col=1, min_row=4, max_row=13)
chart_conv.add_data(data, titles_from_data=True)
chart_conv.set_categories(cats)
style_chart(chart_conv, "Conversion Funnel Rates by Category (All-Time)",
            subtitle="View → Cart, Cart → Purchase, and View → Purchase conversion rates, by category")
chart_conv.y_axis.numFmt = '0%'
chart_conv.series[0].graphicalProperties.solidFill = TEAL
chart_conv.series[1].graphicalProperties.solidFill = GOLD
chart_conv.series[2].graphicalProperties.solidFill = CORAL
set_series_name(ws_prod, chart_conv.series[0], 3, 8)
set_series_name(ws_prod, chart_conv.series[1], 3, 9)
set_series_name(ws_prod, chart_conv.series[2], 3, 10)
style_axis(chart_conv.x_axis, rot=-2700000)
ws_pd.add_chart(chart_conv, "A55")

# -- Chart 6: Revenue vs Units Sold by Category (combo, Period + Country) ---------
chart_units = BarChart()
chart_units.type = "col"
data = Reference(ws_prod, min_col=3, min_row=3, max_row=13)
cats = Reference(ws_prod, min_col=1, min_row=4, max_row=13)
chart_units.add_data(data, titles_from_data=True)
chart_units.set_categories(cats)
chart_units.series[0].graphicalProperties.solidFill = NAVY
chart_units.y_axis.numFmt = '$#,##0'
set_series_name(ws_prod, chart_units.series[0], 3, 3)

chart_units_line = LineChart()
data2 = Reference(ws_prod, min_col=4, min_row=3, max_row=13)
chart_units_line.add_data(data2, titles_from_data=True)
set_series_name(ws_prod, chart_units_line.series[0], 3, 4)
chart_units_line.series[0].graphicalProperties.line.solidFill = CORAL
chart_units_line.series[0].graphicalProperties.line.width = 20000
chart_units_line.series[0].marker = line_marker(CORAL)
chart_units_line.y_axis.axId = 200
chart_units_line.y_axis.title = "Units Sold"
chart_units_line.y_axis.numFmt = '#,##0'
chart_units.y_axis.crosses = "max"
chart_units += chart_units_line
style_chart(chart_units, "Revenue vs Units Sold by Category",
            subtitle="Bars = Revenue (left axis)   |   Line = Units Sold (right axis), by category")
style_axis(chart_units.x_axis, rot=-2700000)
style_axis(chart_units_line.y_axis, gridlines=False)
ws_pd.add_chart(chart_units, "J55")

print("Product & Revenue: charts written")

# -- Tables: Category Deep-Dive (left) & Missed Opportunity (right) ---------------
ws_pd.merge_cells(start_row=74, start_column=1, end_row=74, end_column=9)
sect_a = ws_pd.cell(row=74, column=1, value="Category Deep-Dive: Top 10 Products in Selection")
sect_a.font = FONT_SECTION
sect_a.alignment = Alignment(horizontal="left", vertical="center", indent=1)

ws_pd.merge_cells(start_row=74, start_column=10, end_row=74, end_column=18)
sect_b = ws_pd.cell(row=74, column=10, value="Missed Opportunity: High Traffic, Zero Sales (All-Time)")
sect_b.font = FONT_SECTION
sect_b.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_pd.row_dimensions[74].height = 22

deepdive_headers = ["Rank", "Product Name", "Units Sold", "Revenue", "Avg Rating"]
deepdive_src_cols = ["AP", "AQ", "AR", "AS", "AT"]
deepdive_formats = [None, None, "#,##0", "$#,##0.00", "0.00"]
linked_table(
    ws_pd, 75, 1, "tbl_dash_deepdive", deepdive_headers,
    [(lambda i, col=col: f"=Calc_Products!{col}{4 + i}") for col in deepdive_src_cols],
    10, formats=deepdive_formats,
)

missed_headers = ["Rank", "Product Name", "Category", "Subcategory", "Views", "Add to Cart", "Price"]
missed_src_cols = ["AH", "AI", "AJ", "AK", "AL", "AM", "AN"]
missed_formats = [None, None, None, None, "#,##0", "#,##0", "$#,##0.00"]
linked_table(
    ws_pd, 75, 10, "tbl_dash_missed", missed_headers,
    [(lambda i, col=col: f"=Calc_Products!{col}{4 + i}") for col in missed_src_cols],
    10, formats=missed_formats,
)

# Wrap the Product Name columns and give these rows extra height so long
# product names don't get clipped at the uniform column width below.
for r in range(76, 86):
    ws_pd.cell(row=r, column=2).alignment = ALIGN_LEFT_TOP    # deep-dive product name
    ws_pd.cell(row=r, column=11).alignment = ALIGN_LEFT_TOP   # missed-opportunity product name
    ws_pd.row_dimensions[r].height = 32

# -- Table: Top 15 Products by Revenue (full width) -------------------------------
ws_pd.merge_cells(start_row=93, start_column=1, end_row=93, end_column=N_COLS_PROD)
sect_c = ws_pd.cell(row=93, column=1, value="Top 15 Products by Revenue")
sect_c.font = FONT_SECTION
sect_c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_pd.row_dimensions[93].height = 22

ws_pd.merge_cells(start_row=94, start_column=1, end_row=94, end_column=N_COLS_PROD)
sub_c = ws_pd.cell(row=94, column=1,
                    value="Re-ranks live as the Period, Category, Subcategory & Country filters change.")
sub_c.font = FONT_NOTE
sub_c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

top15_headers = ["Rank", "Product Name", "Category", "Subcategory", "Brand", "Price",
                 "Units Sold", "Revenue", "Orders", "Avg Rating", "Reviews"]
top15_src_cols = ["U", "W", "X", "Y", "Z", "AA", "AB", "AC", "AD", "AE", "AF"]
top15_formats = [None, None, None, None, None, "$#,##0.00", "#,##0", "$#,##0.00", "#,##0", "0.00", "#,##0"]
linked_table(
    ws_pd, 95, 1, "tbl_dash_top_products", top15_headers,
    [(lambda i, col=col: f"=Calc_Products!{col}{4 + i}") for col in top15_src_cols],
    15, formats=top15_formats,
)

for r in range(96, 111):
    for c in (2, 3, 4, 5):  # Product Name, Category, Subcategory, Brand
        ws_pd.cell(row=r, column=c).alignment = ALIGN_LEFT_TOP
    ws_pd.row_dimensions[r].height = 32

# -- Column widths (uniform, matches Executive Overview / Customer Analytics) ----
for cc in range(1, N_COLS_PROD + 1):
    ws_pd.column_dimensions[get_column_letter(cc)].width = 10

ws_pd.sheet_view.zoomScale = 85

print("Product & Revenue: 3 product tables written")

# ============================================================================
# SHEET 4: REVIEWS & SENTIMENT
# ============================================================================
ws_rv = wb.create_sheet("Reviews & Sentiment")
kill_gridlines(ws_rv)
set_tab_color(ws_rv, PURPLE)
N_COLS_REV = 18

dashboard_banner(ws_rv, N_COLS_REV, "E-Commerce Performance Dashboard",
                 "Reviews & Sentiment  |  Ratings, Sentiment & Review Trends")

# -- Filter panel (rows 4-5) ---------------------------------------------------
filter_panel(ws_rv, N_COLS_REV, [
    {"label": "Period", "cell": "B5", "list_name": "PeriodList", "default": "All Time"},
    {"label": "Category", "cell": "D5", "list_name": "CategoryList", "default": "All"},
    {"label": "Sentiment", "cell": "F5", "list_name": "SentimentList", "default": "All"},
    {"label": "Trend View", "cell": "H5", "list_name": "TrendViewList", "default": "Month"},
], note="Period, Category & Sentiment drive Total Reviews, Average Rating and Avg Review Length. "
        "% Positive / % Negative respond to Period & Category only (Sentiment doesn't apply to a "
        "sentiment-mix metric); Reviews per Order responds to Period only. Rating Distribution "
        "responds to all three filters. Sentiment Breakdown and Avg Rating by Category respond to "
        "Period (+Category for the donut, +Sentiment for the by-category bars; category row order "
        "is fixed). Avg Review Length by Rating and the Top/Bottom Rated Products tables are "
        "All-Time. Trend View switches the Review Volume & Avg Rating chart between Year, Quarter "
        "and Month (Category & Sentiment apply; Period does not - the trend always spans all time).")

# -- KPI cards (row 7, 6 cards x 3 cols) ---------------------------------------
SUB_RV_FULL = '="Period: "&RV_Period&"  |  Cat: "&RV_Category&"  |  Sentiment: "&RV_Sentiment'
SUB_RV_PERIOD_CAT = '="Period: "&RV_Period&"  |  Cat: "&RV_Category&"  (sentiment mix; Sentiment filter n/a)"'
SUB_RV_PERIOD_ONLY = '="Period: "&RV_Period&"  (Category & Sentiment filters n/a)"'

review_kpis = [
    ("TOTAL REVIEWS", "=KPI_TotalReviews", "#,##0", NAVY, SUB_RV_FULL),
    ("AVERAGE RATING", "=KPI_AvgRating", "0.00", TEAL, SUB_RV_FULL),
    ("% POSITIVE (4-5 STARS)", "=KPI_PctPositive", "0.0%", GREEN, SUB_RV_PERIOD_CAT),
    ("% NEGATIVE (1-2 STARS)", "=KPI_PctNegative", "0.0%", CORAL, SUB_RV_PERIOD_CAT),
    ("REVIEWS PER ORDER", "=KPI_ReviewsPerOrder", "0.00", PURPLE, SUB_RV_PERIOD_ONLY),
    ("AVG REVIEW LENGTH (WORDS)", "=KPI_AvgReviewLength", "0.0", GOLD, SUB_RV_FULL),
]
REV_KPI_ROW = 7
for i, (label, formula, fmt, accent, subtitle) in enumerate(review_kpis):
    col = i * 3 + 1
    kpi_card(ws_rv, REV_KPI_ROW, col, 3, label, formula, fmt, accent_color=accent, subtitle=subtitle)

print("Reviews & Sentiment: banner, filter panel, and KPI cards written")

# -- Section title for charts ---------------------------------------------------
ws_rv.merge_cells(start_row=12, start_column=1, end_row=12, end_column=N_COLS_REV)
sect = ws_rv.cell(row=12, column=1, value="Ratings, Sentiment & Review Trends")
sect.font = FONT_SECTION
sect.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_rv.row_dimensions[12].height = 22

# -- Chart A: Rating Distribution (1-5 stars) ------------------------------------
chart_ratedist = BarChart()
chart_ratedist.type = "col"
data = Reference(ws_rev, min_col=5, min_row=3, max_row=8)
cats = Reference(ws_rev, min_col=4, min_row=4, max_row=8)
chart_ratedist.add_data(data, titles_from_data=True)
chart_ratedist.set_categories(cats)
style_chart(chart_ratedist, "Rating Distribution (1-5 Stars)",
            subtitle="Number of reviews at each star rating, for the selected filters")
chart_ratedist.y_axis.numFmt = '#,##0'
chart_ratedist.legend = None
chart_ratedist.series[0].graphicalProperties.solidFill = GOLD
chart_ratedist.series[0].dLbls = data_labels(numFmt='#,##0', position='outEnd')
ws_rv.add_chart(chart_ratedist, "A13")

# -- Chart B: Sentiment Breakdown (donut) ----------------------------------------
chart_sent = DoughnutChart()
data = Reference(ws_rev, min_col=9, min_row=3, max_row=6)
cats = Reference(ws_rev, min_col=8, min_row=4, max_row=6)
chart_sent.add_data(data, titles_from_data=True)
chart_sent.set_categories(cats)
style_chart(chart_sent, "Sentiment Breakdown",
            subtitle="Share of reviews: 1-2★ Negative, 3★ Neutral, 4-5★ Positive")
chart_sent.dLbls = data_labels(show_pct=True, numFmt='0.0%')
s = chart_sent.series[0]
s.data_points = [
    DataPoint(idx=0, spPr=GraphicalProperties(solidFill=CORAL)),   # Negative
    DataPoint(idx=1, spPr=GraphicalProperties(solidFill=SLATE)),   # Neutral
    DataPoint(idx=2, spPr=GraphicalProperties(solidFill=GREEN)),   # Positive
]
ws_rv.add_chart(chart_sent, "J13")

# -- Chart C: Average Rating by Category (bar) -----------------------------------
chart_catrating = BarChart()
chart_catrating.type = "col"
data = Reference(ws_rev, min_col=19, min_row=3, max_row=13)
cats = Reference(ws_rev, min_col=17, min_row=4, max_row=13)
chart_catrating.add_data(data, titles_from_data=True)
chart_catrating.set_categories(cats)
style_chart(chart_catrating, "Average Rating by Category",
            subtitle="Average star rating (1-5) by product category, for the selected filters")
chart_catrating.y_axis.numFmt = '0.00'
chart_catrating.y_axis.scaling.min = 0
chart_catrating.y_axis.scaling.max = 5
chart_catrating.legend = None
chart_catrating.series[0].graphicalProperties.solidFill = PURPLE
chart_catrating.series[0].dLbls = data_labels(numFmt='0.00', position='outEnd')
style_axis(chart_catrating.x_axis, rot=-2700000)
ws_rv.add_chart(chart_catrating, "A32")

# -- Chart D: Average Review Length by Rating (bar, all-time) ---------------------
chart_revlen = BarChart()
chart_revlen.type = "col"
data = Reference(ws_rev, min_col=14, min_row=3, max_row=8)
cats = Reference(ws_rev, min_col=13, min_row=4, max_row=8)
chart_revlen.add_data(data, titles_from_data=True)
chart_revlen.set_categories(cats)
style_chart(chart_revlen, "Avg Review Length (Words) by Rating (All-Time)",
            subtitle="Average word count per review, by star rating")
chart_revlen.y_axis.numFmt = '0'
chart_revlen.legend = None
chart_revlen.series[0].graphicalProperties.solidFill = CORAL
chart_revlen.series[0].dLbls = data_labels(numFmt='0', position='outEnd')
ws_rv.add_chart(chart_revlen, "J32")

# -- Chart E: Review Volume & Average Rating Trend (combo, switchable) ------------
chart_revtrend = BarChart()
chart_revtrend.type = "col"
data = Reference(ws_rev, min_col=2, min_row=13, max_row=54)
cats = Reference(ws_rev, min_col=1, min_row=14, max_row=54)
chart_revtrend.add_data(data, titles_from_data=True)
chart_revtrend.set_categories(cats)
chart_revtrend.series[0].graphicalProperties.solidFill = TEAL
chart_revtrend.y_axis.numFmt = '#,##0'
set_series_name(ws_rev, chart_revtrend.series[0], 13, 2)

chart_revtrend_line = LineChart()
data2 = Reference(ws_rev, min_col=3, min_row=13, max_row=54)
chart_revtrend_line.add_data(data2, titles_from_data=True)
set_series_name(ws_rev, chart_revtrend_line.series[0], 13, 3)
chart_revtrend_line.series[0].graphicalProperties.line.solidFill = NAVY
chart_revtrend_line.series[0].graphicalProperties.line.width = 20000
chart_revtrend_line.series[0].marker = line_marker(NAVY)
chart_revtrend_line.y_axis.axId = 200
chart_revtrend_line.y_axis.title = "Avg Rating"
chart_revtrend_line.y_axis.numFmt = '0.0'
chart_revtrend_line.y_axis.scaling.min = 0
chart_revtrend_line.y_axis.scaling.max = 5
chart_revtrend.y_axis.crosses = "max"
chart_revtrend += chart_revtrend_line
style_chart(chart_revtrend, "Review Volume & Average Rating Trend",
            subtitle="Bars = Review Volume (left axis)   |   Line = Average Rating (right axis)",
            width=30, height=9)
chart_revtrend.x_axis.tickLblSkip = 3
style_axis(chart_revtrend_line.y_axis, gridlines=False)
ws_rv.add_chart(chart_revtrend, "A51")

print("Reviews & Sentiment: charts written")

# -- Tables: Top 5 Rated (left) & Bottom 5 Rated (right) ---------------------------
ws_rv.merge_cells(start_row=70, start_column=1, end_row=70, end_column=9)
sect_a = ws_rv.cell(row=70, column=1, value="Top 5 Rated Products (All-Time, Min. 3 Reviews)")
sect_a.font = FONT_SECTION
sect_a.alignment = Alignment(horizontal="left", vertical="center", indent=1)

ws_rv.merge_cells(start_row=70, start_column=10, end_row=70, end_column=18)
sect_b = ws_rv.cell(row=70, column=10, value="Bottom 5 Rated Products (All-Time, Min. 3 Reviews)")
sect_b.font = FONT_SECTION
sect_b.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_rv.row_dimensions[70].height = 22

rated_headers = ["Rank", "Product Name", "Category", "Avg Rating", "Reviews"]
rated_src_cols = ["W", "X", "Y", "Z", "AA"]
rated_formats = [None, None, None, "0.00", "#,##0"]
linked_table(
    ws_rv, 71, 1, "tbl_dash_top_rated", rated_headers,
    [(lambda i, col=col: f"=Calc_Reviews!{col}{4 + i}") for col in rated_src_cols],
    5, formats=rated_formats,
)
linked_table(
    ws_rv, 71, 10, "tbl_dash_bottom_rated", rated_headers,
    [(lambda i, col=col: f"=Calc_Reviews!{col}{12 + i}") for col in rated_src_cols],
    5, formats=rated_formats,
)

for r in range(72, 77):
    ws_rv.cell(row=r, column=2).alignment = ALIGN_LEFT_TOP    # top-rated product name
    ws_rv.cell(row=r, column=11).alignment = ALIGN_LEFT_TOP   # bottom-rated product name
    ws_rv.row_dimensions[r].height = 32

# -- Table: Sentiment & Rating by Category (full width) ----------------------------
ws_rv.merge_cells(start_row=78, start_column=1, end_row=78, end_column=N_COLS_REV)
sect_c = ws_rv.cell(row=78, column=1, value="Sentiment & Rating by Category")
sect_c.font = FONT_SECTION
sect_c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_rv.row_dimensions[78].height = 22

ws_rv.merge_cells(start_row=79, start_column=1, end_row=79, end_column=N_COLS_REV)
sub_c = ws_rv.cell(row=79, column=1,
                    value="Reviews & Avg Rating: Period + Sentiment aware (category row order is fixed). "
                          "% Positive / % Negative: Period only.")
sub_c.font = FONT_NOTE
sub_c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

catsent_headers = ["Category", "Reviews", "Avg Rating", "% Positive", "% Negative"]
catsent_src_cols = ["Q", "R", "S", "T", "U"]
catsent_formats = [None, "#,##0", "0.00", "0.0%", "0.0%"]
linked_table(
    ws_rv, 80, 1, "tbl_dash_category_sentiment", catsent_headers,
    [(lambda i, col=col: f"=Calc_Reviews!{col}{4 + i}") for col in catsent_src_cols],
    10, formats=catsent_formats,
)

for r in range(81, 91):
    ws_rv.cell(row=r, column=1).alignment = ALIGN_LEFT_TOP    # category name
    ws_rv.row_dimensions[r].height = 24

# -- Column widths (uniform, matches other dashboards) -----------------------------
for cc in range(1, N_COLS_REV + 1):
    ws_rv.column_dimensions[get_column_letter(cc)].width = 10

ws_rv.sheet_view.zoomScale = 85

print("Reviews & Sentiment: 3 review tables written")

# ============================================================================
# SHEET 5: DATA DICTIONARY & METHODOLOGY
# ============================================================================
ws_dd = wb.create_sheet("Data Dictionary")
kill_gridlines(ws_dd)
set_tab_color(ws_dd, GRAY_TXT)
N_COLS_DICT = 4
DICT_COL_WIDTHS = [24, 46, 50, 20]

dashboard_banner(ws_dd, N_COLS_DICT, "E-Commerce Performance Dashboard",
                 "Data Dictionary & Methodology  |  KPI Definitions, Data Model & Assumptions")

# -- Section 1: KPI Definitions ------------------------------------------------
ws_dd.merge_cells(start_row=5, start_column=1, end_row=5, end_column=N_COLS_DICT)
s1 = ws_dd.cell(row=5, column=1, value="1. KPI Definitions")
s1.font = FONT_SECTION
s1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_dd.row_dimensions[5].height = 22

kpi_def_headers = ["KPI", "Definition", "Calculation Logic (simplified)", "Dashboard Location"]
kpi_def_rows = [
    ("Period Filter (Date)", "Every dashboard has a Period dropdown: \"All Time\", each Year (2023-2026), "
     "each Quarter (2023-Q1 .. 2026-Q2), and each Month (Jan-2023 .. May-2026). Calc_Filters classifies "
     "the selection into PeriodType/Year/Quarter/Month, which every period-aware KPI multiplies into its "
     "match array - choosing a Quarter or Month, for example, filters every period-aware chart, KPI and "
     "table on that page to that single quarter/month.",
     'IF(Period="All Time","All",IF(LEN(Period)=4,"Year",IF(LEN(Period)=7,"Quarter","Month")))',
     "All 4 dashboards"),
    ("Trend View", "A Year / Quarter / Month selector that switches a dashboard's trend chart(s) between "
     "three pre-built tables (4 years, 14 quarters, 41 months) without changing the Period filter - trend "
     "charts always span the full date range, independent of the Period selection.",
     "IF(TrendView=\"Year\", yearly_table, IF(TrendView=\"Quarter\", quarterly_table, monthly_table))",
     "All 4 dashboards"),
    ("Total Revenue", "Sum of order line-item totals matching the selected Period, Category and Country "
     "(Product & Revenue additionally matches Subcategory).",
     "SUMPRODUCT((Period match) x (Category match) x (Country match) x total_amount)", "Executive Overview"),
    ("Total Orders", "Count of distinct orders matching the selected Period, Category and Country. "
     "One order can contain multiple product lines.",
     "SUMPRODUCT((Period match) x (Category match) x (Country match) x 1) over tbl_orders",
     "Executive Overview"),
    ("Paying Customers", "Count of distinct customers with at least one order matching the selected "
     "Period and Country.",
     "SUMPRODUCT((Period match) x (Country match) x (order_seq=1)) over tbl_orders", "Executive Overview"),
    ("Average Order Value (AOV)", "Average revenue earned per order, for the selected Period/Category/Country.",
     "Total Revenue / Total Orders", "Executive Overview"),
    ("Conversion Rate", "Share of browsing sessions matching the selected Period and Country that resulted "
     "in a completed purchase. Category does not apply (a session isn't tied to a single category).",
     "SUMPRODUCT((Period match) x (Country match) x is_converted) / SUMPRODUCT((Period match) x (Country match))",
     "Executive Overview"),
    ("Repeat Purchase Rate", "All-time share of paying customers who have placed more than one order. "
     "Always (All-Time) - independent of the Period filter.",
     'COUNTIFS(total_orders, ">1") / COUNT(customers)', "Executive Overview, Customer Analytics"),
    ("Items per Order", "Average number of units purchased per order, for the selected Period/Category/Country.",
     "Total Units / Total Orders", "Executive Overview"),
    ("New vs. Returning Customer", "A customer is \"Returning\" once their lifetime order count exceeds 1; "
     "otherwise \"New\". This is an all-time classification, not period-dependent. The Customer Type filter "
     "(Customer Analytics) isolates New or Returning customers within any Period/Country selection.",
     'IF(total_orders>1, "Returning", "New")', "Customer Analytics"),
    ("Customer Lifespan (days)", "Number of days between a customer's first and most recent order.",
     "last_order_date - first_order_date", "Customer Analytics"),
    ("Revenue Rank (Customer / Product)", "Unique rank by revenue (ties broken by order of appearance), "
     "used to power every Top-N table. On Customer Analytics and Product & Revenue, Top-N tables re-rank "
     "live by period_revenue as the Period/Category/Subcategory/Country/Customer Type filters change.",
     "RANK(revenue, range, 0) + COUNTIF(range_to_here, revenue) - 1", "Customer Analytics, Product & Revenue"),
    ("View-to-Cart Rate", "Share of product-page views that led to an \"add to cart\" interaction. "
     "(All-Time) - sourced from the 100K-row interaction log; not filter-driven.",
     "total_add_to_cart / total_views", "Product & Revenue"),
    ("Cart-to-Purchase Rate", "Share of \"add to cart\" interactions that converted into a unit sold. "
     "(All-Time) - sourced from the 100K-row interaction log; not filter-driven.",
     "units_sold / total_add_to_cart", "Product & Revenue"),
    ("View-to-Purchase Rate", "Overall share of product-page views that converted into a unit sold "
     "(the full funnel, view to purchase). (All-Time) - sourced from the 100K-row interaction log; not "
     "filter-driven.",
     "units_sold / total_views", "Product & Revenue"),
    ("Missed Opportunity", "Products with strong shopper interest (>=15 page views) but zero units sold - "
     "candidates for a pricing, imagery, or listing review. (All-Time) - sourced from the 100K-row "
     "interaction log; not filter-driven.",
     "(units_sold = 0) AND (total_views >= 15)", "Product & Revenue"),
    ("Review Sentiment", "Each review is classified by its star rating: 1-2 stars = Negative, "
     "3 stars = Neutral, 4-5 stars = Positive. The Sentiment filter (Reviews & Sentiment) isolates one "
     "class within any Period/Category selection.",
     'IF(rating<=2,"Negative",IF(rating=3,"Neutral","Positive"))', "Reviews & Sentiment"),
    ("% Positive / % Negative Reviews", "Share of reviews matching the selected Period & Category "
     "classified as Positive (or Negative). Independent of the Sentiment filter - filtering Sentiment "
     "would make this trivially 0% or 100%.",
     'COUNTIF(sentiment,"Positive") / COUNT(reviews)', "Reviews & Sentiment"),
    ("Reviews per Order", "Average number of reviews submitted per order placed, for the selected Period "
     "- a proxy for review-writing engagement. Independent of the Category and Sentiment filters.",
     "COUNT(reviews) / COUNT(orders)", "Reviews & Sentiment"),
    ("Top / Bottom Rated Products", "Products ranked by average review rating, restricted to products with "
     "at least 3 reviews to avoid small-sample noise. (All-Time) - not filter-driven.",
     "review_count >= 3, sorted by avg_rating", "Reviews & Sentiment"),
]
next_row = static_table(
    ws_dd, 6, 1, "tbl_dict_kpis", kpi_def_headers, kpi_def_rows,
    widths=DICT_COL_WIDTHS, wrap_cols={1, 2}, row_height=45,
)

# -- Section 2: Data Model & Table Relationships --------------------------------
sect2_row = next_row + 2
ws_dd.merge_cells(start_row=sect2_row, start_column=1, end_row=sect2_row, end_column=N_COLS_DICT)
s2 = ws_dd.cell(row=sect2_row, column=1, value="2. Data Model & Table Relationships")
s2.font = FONT_SECTION
s2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_dd.row_dimensions[sect2_row].height = 22

data_model_paragraphs = [
    ("This workbook models a single e-commerce business across six source tables: Users (10,000), "
     "Products (1,000), Sessions (19,315), Interactions (100,000), Purchases (1,737 line items / 1,440 "
     "orders), and Reviews (1,253). All six are loaded into the \"Data_*\" sheets, each as a native Excel "
     "Table with extra formula-driven columns (e.g., order_seq, sentiment, revenue_rank) computed directly "
     "in Excel.", 75),
    ("Relationships: users.user_id is the central key, joining to sessions, purchases, and reviews. "
     "products.product_id joins to interactions, purchases, and reviews. sessions.session_id links sessions "
     "to interactions and purchases. purchases.order_id groups individual purchase line items into orders, "
     "and purchases.purchase_id optionally links to a single review.", 75),
    ("Entity-relationship summary:\n"
     "  USERS (1) -> (N) SESSIONS (1) -> (N) INTERACTIONS\n"
     "  USERS (1) -> (N) PURCHASES (N) -> (1) PRODUCTS\n"
     "  PURCHASES (N) -> (1) ORDERS  [grouped by order_id]\n"
     "  PURCHASES (1) -> (0..1) REVIEWS (N) -> (1) PRODUCTS", 90),
    ("Three layers of sheets: (1) \"Data_*\" sheets hold raw records plus Excel-formula \"helper\" columns; "
     "(2) \"Calc_*\" sheets (Calc_Orders, Calc_Customers, Calc_Executive, Calc_Products, Calc_Reviews) "
     "aggregate the Data_* tables into the summary tables that feed the dashboards, using SUMIFS / COUNTIFS "
     "/ AVERAGEIFS, dynamic arrays (FILTER / SORT / UNIQUE), and RANK-based Top-N patterns; (3) the four "
     "dashboard sheets (Executive Overview, Customer Analytics, Product & Revenue, Reviews & Sentiment) "
     "present KPI cards, charts, and linked tables that reference the Calc_* sheets - everything "
     "recalculates live in Excel.", 90),
    ("Interactive filters: each of the four dashboards has its own filter panel - a Period filter "
     "(All Time / Year / Quarter / Month) plus 1-3 dimension filters, plus a Trend View selector - all "
     "plain dropdown cells (Data Validation). Every filter cell is re-exposed as a named range on the "
     "Calc_Filters sheet: EX_Period/EX_Category/EX_Country/EX_TrendView (Executive Overview), CA_Period/"
     "CA_CustomerType/CA_Country/CA_TrendView (Customer Analytics), PR_Period/PR_Category/PR_Subcategory/"
     "PR_Country/PR_TrendView (Product & Revenue), and RV_Period/RV_Category/RV_Sentiment/RV_TrendView "
     "(Reviews & Sentiment) - 33 named ranges in total. Calc_Filters also classifies each Period value "
     "into PeriodType/Year/Quarter/Month, which every period-aware formula multiplies into its match "
     "array. No macros, Power Query, or pivot tables are used anywhere in this workbook.", 90),
    ("\"(All-Time)\" labeling: not every metric makes sense to filter. Repeat Purchase Rate and the "
     "Purchase Frequency Distribution are lifetime classifications; Review Length by Rating and Top/"
     "Bottom Rated Products are distributional, all-time views; and View-to-Cart Rate, Cart-to-Purchase "
     "Rate, View-to-Purchase Rate, Missed Opportunity, and the Top-Viewed-Products table are sourced "
     "from the 100,000-row interaction log, which is not re-aggregated per filter for performance "
     "reasons. These KPIs, charts, and tables are clearly marked \"(All-Time)\" in their labels and "
     "subtitles and intentionally do not respond to the Period or dimension filters.", 75),
]
r = sect2_row + 1
for text, height in data_model_paragraphs:
    ws_dd.merge_cells(start_row=r, start_column=1, end_row=r, end_column=N_COLS_DICT)
    c = ws_dd.cell(row=r, column=1, value=text)
    c.font = FONT_BODY
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    c.border = BORDER_ALL
    ws_dd.row_dimensions[r].height = height
    r += 1

# -- Section 3: Assumptions & Methodology ----------------------------------------
sect3_row = r + 1
ws_dd.merge_cells(start_row=sect3_row, start_column=1, end_row=sect3_row, end_column=N_COLS_DICT)
s3 = ws_dd.cell(row=sect3_row, column=1, value="3. Assumptions & Methodology")
s3.font = FONT_SECTION
s3.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_dd.row_dimensions[sect3_row].height = 22

assumptions = [
    ("As-of date: ", "all tenure / lifespan calculations use June 1, 2026 as the reference \"today\" date "
     "(named range AsOfDate, Config!B4), since the source data has no explicit extraction date."),
    ("Order grain: ", "purchases.csv is recorded at the line-item (product) level. The 1,737 line items "
     "roll up into 1,440 distinct orders (order_id) - an order can contain multiple products."),
    ("New vs. Returning: ", "based on lifetime order count, not the selected year - a customer who ordered "
     "in 2023 and again in 2025 is \"Returning\" in both years' views."),
    ("Currency: ", "all monetary figures are in USD; no currency conversion was required."),
    ("Sentiment thresholds: ", "chosen to align with the 5-star scale - 1-2 stars = Negative, 3 stars = "
     "Neutral, 4-5 stars = Positive."),
    ("Conversion definition: ", "sourced directly from the sessions.csv is_converted flag - no additional "
     "logic applied."),
    ("Missed Opportunity threshold: ", ">=15 product-page views was chosen empirically - of 573 products "
     "with zero sales, 104 clear this bar, giving a focused, actionable Top-10 list."),
    ("Top / Bottom Rated threshold: ", "a minimum of 3 reviews was required so that a single five-star or "
     "one-star review can't dominate the rankings; 93 of 1,000 products qualify."),
    ("Filters: ", "each dashboard has its own Period filter (All Time / Year / Quarter / Month) plus "
     "1-3 dimension filters (Category, Subcategory, Country, Customer Type, or Sentiment, depending on "
     "the page) and a Trend View selector (Year/Quarter/Month) for its trend chart(s). Filters apply "
     "only where they make business sense - e.g., Sentiment doesn't apply to the %Positive/%Negative "
     "KPIs (which describe the sentiment mix itself), and Category doesn't apply to session-level "
     "Conversion Rate. Metrics sourced from the 100,000-row interaction log and a handful of lifetime "
     "classifications (see \"(All-Time)\" labeling above) remain all-time by design."),
    ("Formulas only: ", "no VBA or macros are used anywhere. The workbook is fully recalculating and "
     "portable (.xlsx), built on Excel 365 dynamic arrays (FILTER / SORT / UNIQUE) and structured table "
     "references."),
]
r = sect3_row + 1
for label, text in assumptions:
    ws_dd.merge_cells(start_row=r, start_column=1, end_row=r, end_column=N_COLS_DICT)
    c = ws_dd.cell(row=r, column=1)
    c.value = "•  " + label + text
    c.font = FONT_BODY
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    c.border = BORDER_ALL
    ws_dd.row_dimensions[r].height = 45
    r += 1

# -- Section 4: Source Data Schema -----------------------------------------------
sect4_row = r + 1
ws_dd.merge_cells(start_row=sect4_row, start_column=1, end_row=sect4_row, end_column=N_COLS_DICT)
s4 = ws_dd.cell(row=sect4_row, column=1, value="4. Source Data Schema (6 CSV Files)")
s4.font = FONT_SECTION
s4.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_dd.row_dimensions[sect4_row].height = 22

schema_rows = []
for fname, n_rows_src, cols in [
    ("products.csv (1,000 rows)", n_products, [
        ("product_id", "Unique product identifier (primary key)"),
        ("product_name", "Product display name"),
        ("product_description", "Free-text product description"),
        ("category", "Top-level product category (10 categories)"),
        ("subcategory", "More granular product grouping"),
        ("brand", "Product brand / manufacturer"),
        ("price", "Unit list price (USD)"),
        ("rating_avg", "Pre-existing average rating supplied with the catalog (0-5)"),
        ("review_count", "Pre-existing review count supplied with the catalog"),
        ("stock_quantity", "Units currently in stock"),
        ("date_added", "Date the product was added to the catalog"),
    ]),
    ("users.csv (10,000 rows)", n_users, [
        ("user_id", "Unique customer identifier (primary key)"),
        ("age", "Customer age in years"),
        ("gender", "Self-reported gender"),
        ("country", "Customer's country (20 countries)"),
        ("city", "Customer's city"),
        ("signup_date", "Account creation date"),
        ("income_level", "Self-reported income bracket"),
        ("preferred_category", "Customer's stated preferred product category"),
        ("loyalty_tier", "Loyalty program tier (Bronze / Silver / Gold / Platinum)"),
    ]),
    ("sessions.csv (19,315 rows)", n_sessions, [
        ("session_id", "Unique browsing session identifier (primary key)"),
        ("user_id", "Customer who owns the session (FK -> users)"),
        ("start_time", "Session start timestamp"),
        ("device_type", "Device used (mobile / desktop / tablet)"),
        ("referrer_source", "Acquisition channel (organic_search, paid_search, etc.)"),
        ("is_converted", "TRUE if the session resulted in a purchase"),
    ]),
    ("purchases.csv (1,737 rows, line-item grain)", None, [
        ("purchase_id", "Unique line-item identifier (primary key)"),
        ("order_id", "Groups line items into a single order (1,440 distinct orders)"),
        ("user_id", "Purchasing customer (FK -> users)"),
        ("product_id", "Product purchased (FK -> products)"),
        ("session_id", "Session in which the purchase occurred (FK -> sessions)"),
        ("interaction_id", "Linked add-to-cart / purchase interaction (FK -> interactions)"),
        ("quantity", "Units of this product purchased on this line"),
        ("unit_price", "Price per unit at time of purchase"),
        ("total_amount", "Line total: quantity x unit_price"),
        ("order_date", "Date the order was placed"),
    ]),
    ("reviews.csv (1,253 rows)", None, [
        ("review_id", "Unique review identifier (primary key)"),
        ("user_id", "Reviewing customer (FK -> users)"),
        ("product_id", "Reviewed product (FK -> products)"),
        ("purchase_id", "Originating purchase (FK -> purchases)"),
        ("rating", "Star rating, 1-5"),
        ("title", "Review headline"),
        ("review_text", "Full review body text"),
        ("review_date", "Date the review was submitted"),
    ]),
    ("interactions.csv (100,000 rows)", None, [
        ("interaction_id", "Unique interaction identifier (primary key)"),
        ("user_id", "Customer performing the interaction (FK -> users)"),
        ("product_id", "Product interacted with (FK -> products)"),
        ("session_id", "Session in which the interaction occurred (FK -> sessions)"),
        ("interaction_type", "Type of interaction (view, add_to_cart, purchase, etc.)"),
        ("timestamp", "Interaction timestamp"),
        ("dwell_time_ms", "Time spent on the product page, in milliseconds"),
    ]),
]:
    for col_name, desc in cols:
        schema_rows.append((fname, col_name, desc))

static_table(
    ws_dd, sect4_row + 1, 1, "tbl_dict_schema",
    ["Source File", "Column", "Description"], schema_rows,
    widths=DICT_COL_WIDTHS[:3], wrap_cols={2}, row_height=30,
)

print("Data Dictionary: KPI definitions, data model, assumptions, and source schema written")

# ============================================================================
# COVER SHEET
# ============================================================================
ws_cv = wb.create_sheet("Cover")
kill_gridlines(ws_cv)
set_tab_color(ws_cv, NAVY)
N_COLS_CV = 12

for rr in range(1, 9):
    for cc in range(1, N_COLS_CV + 1):
        ws_cv.cell(row=rr, column=cc).fill = FILL_NAVY
ws_cv.merge_cells(start_row=2, start_column=1, end_row=3, end_column=N_COLS_CV)
title = ws_cv.cell(row=2, column=1, value="E-Commerce Performance Dashboard")
title.font = Font(name="Calibri", size=28, bold=True, color=WHITE)
title.alignment = Alignment(horizontal="center", vertical="center")
ws_cv.merge_cells(start_row=4, start_column=1, end_row=4, end_column=N_COLS_CV)
subtitle = ws_cv.cell(row=4, column=1, value="A Data Analyst Portfolio Project  |  Revenue, Customers, "
                                              "Products & Reviews Analytics")
subtitle.font = Font(name="Calibri", size=13, color=WHITE)
subtitle.alignment = Alignment(horizontal="center", vertical="center")
ws_cv.merge_cells(start_row=6, start_column=1, end_row=7, end_column=N_COLS_CV)
meta = ws_cv.cell(row=6, column=1,
                   value="Built entirely with native Excel formulas, Tables, and native charts, with "
                          "per-dashboard filter panels and Year/Quarter/Month Trend View selectors - "
                          "no VBA, Power Query, or macros.")
meta.font = Font(name="Calibri", size=10, italic=True, color=WHITE)
meta.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
for rr, h in [(1, 10), (2, 32), (3, 10), (4, 24), (5, 10), (6, 20), (7, 20), (8, 10)]:
    ws_cv.row_dimensions[rr].height = h

# -- Business problem ------------------------------------------------------------
ws_cv.merge_cells(start_row=10, start_column=1, end_row=10, end_column=N_COLS_CV)
bp_title = ws_cv.cell(row=10, column=1, value="Business Problem")
bp_title.font = FONT_SECTION
bp_title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_cv.row_dimensions[10].height = 22

ws_cv.merge_cells(start_row=11, start_column=1, end_row=14, end_column=N_COLS_CV)
bp_text = ws_cv.cell(row=11, column=1, value=(
    "An e-commerce retailer wants a single, self-service dashboard that lets stakeholders monitor "
    "revenue, customer behaviour, product performance, and customer sentiment without waiting on ad-hoc "
    "analyst requests. This workbook combines six raw operational tables - users, products, sessions, "
    "interactions, purchases, and reviews - into a fully-linked Excel data model with live KPIs, a "
    "dedicated filter panel (Period, plus 1-3 dimension filters, plus a Year/Quarter/Month Trend View "
    "selector) on each of the four dashboard tabs, 23 charts, and a data dictionary documenting every "
    "metric, filter, and the workbook's \"(All-Time)\" labeling convention."
))
bp_text.font = FONT_BODY
bp_text.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
ws_cv.row_dimensions[11].height = 20
for rr in range(12, 15):
    ws_cv.row_dimensions[rr].height = 20

# -- Headline numbers --------------------------------------------------------------
ws_cv.merge_cells(start_row=16, start_column=1, end_row=16, end_column=N_COLS_CV)
hn_title = ws_cv.cell(row=16, column=1, value="Headline Numbers (All-Time)")
hn_title.font = FONT_SECTION
hn_title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_cv.row_dimensions[16].height = 22

cover_kpis = [
    ("TOTAL REVENUE", "=KPI_Revenue", "$#,##0", NAVY),
    ("TOTAL ORDERS", "=KPI_Orders", "#,##0", TEAL),
    ("PAYING CUSTOMERS", "=KPI_Customers", "#,##0", GOLD),
    ("REPEAT PURCHASE RATE", "=KPI_RepeatRate", "0.0%", CORAL),
    ("TOTAL PRODUCTS", "=KPI_TotalProducts", "#,##0", PURPLE),
    ("AVERAGE REVIEW RATING", "=KPI_AvgRating", "0.00", GREEN),
]
for i, (label, formula, fmt, accent) in enumerate(cover_kpis):
    col = i * 2 + 1
    kpi_card(ws_cv, 18, col, 2, label, formula, fmt, accent_color=accent)

# -- Navigation ---------------------------------------------------------------------
ws_cv.merge_cells(start_row=23, start_column=1, end_row=23, end_column=N_COLS_CV)
nav_title = ws_cv.cell(row=23, column=1, value="Dashboard Navigation")
nav_title.font = FONT_SECTION
nav_title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_cv.row_dimensions[23].height = 22

nav_items = [
    ("Executive Overview", "Top-level KPIs, a revenue & order trend (Year/Quarter/Month), category & "
                            "country breakdowns, and a 4-stage conversion funnel (All-Time). Filter by "
                            "Period, Category & Country."),
    ("Customer Analytics", "Loyalty, age, income, gender & country segmentation; new vs. returning "
                            "customers, purchase frequency (All-Time), device engagement, Top 10 "
                            "customers, and customers by country. Filter by Period, Customer Type & "
                            "Country."),
    ("Product & Revenue", "Category & subcategory performance, a revenue & units trend, Top 15 "
                           "products, most-viewed & missed-opportunity products (All-Time), and a "
                           "category deep-dive. Filter by Period, Category, Subcategory & Country."),
    ("Reviews & Sentiment", "Rating distribution, sentiment breakdown, average rating by category, a "
                             "review volume & rating trend, review length by rating (All-Time), and "
                             "Top/Bottom 5 rated products. Filter by Period, Category & Sentiment."),
    ("Data Dictionary", "KPI definitions & calculation logic, the filter architecture & data model, "
                         "methodology assumptions, and the full source-data schema."),
]
r = 24
for sheet_name, desc in nav_items:
    link = ws_cv.cell(row=r, column=1, value=f'=HYPERLINK("#\'{sheet_name}\'!A1","{sheet_name} ->")')
    link.font = Font(name="Calibri", size=11, bold=True, color=BLUE, underline="single")
    link.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_cv.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    ws_cv.merge_cells(start_row=r, start_column=4, end_row=r, end_column=N_COLS_CV)
    desc_cell = ws_cv.cell(row=r, column=4, value=desc)
    desc_cell.font = FONT_BODY
    desc_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws_cv.row_dimensions[r].height = 40
    r += 1

for cc in range(1, N_COLS_CV + 1):
    ws_cv.column_dimensions[get_column_letter(cc)].width = 11
ws_cv.sheet_view.showGridLines = False
ws_cv.sheet_view.zoomScale = 90

# Move the Cover sheet to the front of the workbook
wb._sheets.insert(0, wb._sheets.pop(wb._sheets.index(ws_cv)))

print("Cover sheet: title, headline KPIs, and dashboard navigation written")

# ----------------------------------------------------------------------------
# Post-save fix: openpyxl writes Excel-365 functions (XLOOKUP, MAXIFS, MINIFS,
# FILTER, SORT, UNIQUE, ...) with their plain names, but the OOXML format
# requires these post-2007 functions to be stored internally with an
# "_xlfn." prefix (and dynamic-array worksheet functions additionally need
# "_xlfn._xlws."). Without this, Excel's repair process silently strips those
# formula records on open ("Removed Records: Formula from worksheet
# parts..."), which is what was causing the corruption/repair warnings and
# the resulting missing charts/KPIs. This patches the saved .xlsx in place.
# ----------------------------------------------------------------------------
XLFN_FUNCS = {"XLOOKUP", "MAXIFS", "MINIFS"}
XLWS_FUNCS = {"FILTER", "SORT", "UNIQUE"}
_FUNC_PATTERN = re.compile(
    r"(?<!_xlfn\.)(?<!_xlws\.)\b("
    + "|".join(sorted(XLFN_FUNCS | XLWS_FUNCS, key=len, reverse=True))
    + r")\("
)


def _prefix_formula_funcs(formula_text):
    def repl(m):
        name = m.group(1)
        prefix = "_xlfn._xlws." if name in XLWS_FUNCS else "_xlfn."
        return f"{prefix}{name}("
    return _FUNC_PATTERN.sub(repl, formula_text)


def apply_xlfn_prefixes(path):
    """Rewrite every <f>...</f> formula in every worksheet of the saved
    .xlsx so XLOOKUP/MAXIFS/MINIFS/FILTER/SORT/UNIQUE carry the
    _xlfn./_xlfn._xlws. prefixes Excel requires internally."""
    f_tag_re = re.compile(r"(<f[^>]*>)(.*?)(</f>)", re.DOTALL)
    tmp_path = path + ".tmp"
    n_patched = 0
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                text = data.decode("utf-8")

                def repl_f(m):
                    nonlocal n_patched
                    open_tag, body, close_tag = m.group(1), m.group(2), m.group(3)
                    new_body = _prefix_formula_funcs(body)
                    if new_body != body:
                        n_patched += 1
                    return open_tag + new_body + close_tag

                text = f_tag_re.sub(repl_f, text)
                data = text.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp_path, path)
    print(f"Patched {n_patched:,} formula(s) with required _xlfn./_xlfn._xlws. prefixes")


def fix_chart_dlbls_numfmt(path):
    """openpyxl writes <dLbls><numFmt formatCode="..."/> without
    sourceLinked="0", so Excel ignores the custom formatCode and shows the
    source cell's General format instead. Patch every chart's data-label
    numFmt to set sourceLinked="0" so the custom format is honored."""
    pattern = re.compile(r'(<dLbls><numFmt formatCode="[^"]*")\s*/>')
    tmp_path = path + ".tmp"
    n_patched = 0
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/charts/chart") and item.filename.endswith(".xml"):
                text = data.decode("utf-8")
                new_text, count = pattern.subn(r'\1 sourceLinked="0" />', text)
                if count:
                    n_patched += count
                    data = new_text.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp_path, path)
    print(f"Patched {n_patched} chart data-label number format(s) with sourceLinked=\"0\"")


def fix_chart_cat_strref(path):
    """openpyxl's set_categories() always writes <c:cat><c:numRef>, even when
    the category cells contain text (category names, country/product names,
    period labels, etc.). Without a numCache, Excel can render these category
    labels blank until a manual recalc. Retag every <cat><numRef> as
    <cat><strRef> -- the conventional/correct representation for a text
    (category) axis regardless of whether the values look numeric."""
    pattern = re.compile(r'<cat><numRef>(.*?)</numRef></cat>', re.S)
    tmp_path = path + ".tmp"
    n_patched = 0
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/charts/chart") and item.filename.endswith(".xml"):
                text = data.decode("utf-8")
                new_text, count = pattern.subn(r'<cat><strRef>\1</strRef></cat>', text)
                if count:
                    n_patched += count
                    data = new_text.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp_path, path)
    print(f"Patched {n_patched} chart category reference(s) from numRef to strRef")


# ----------------------------------------------------------------------------
# Save workbook
# ----------------------------------------------------------------------------
if __name__ == "__main__":
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(OUT_PATH)
    apply_xlfn_prefixes(OUT_PATH)
    fix_chart_dlbls_numfmt(OUT_PATH)
    fix_chart_cat_strref(OUT_PATH)
    print(f"Saved workbook to {OUT_PATH}")

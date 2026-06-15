"""Structural validator for the generated dashboard workbook.

Scans every formula cell in every sheet and checks:
  1. Every `tbl_x[col]` / `tbl_x[@col]` structured reference points at a real
     table name and a real column within that table.
  2. Every reference to a known named-range prefix (KPI_*, YearFilter,
     CategoryFilter, AsOfDate, YearList, CategoryList, LoyaltyList,
     CountryList) resolves to a defined name in the workbook.
  3. Every cross-sheet reference (`'Sheet Name'!A1` or `Sheet!A1`) points at a
     sheet that actually exists in the workbook.

This will not catch every possible Excel error (e.g. #SPILL!, circular refs,
wrong row offsets), but it catches typos in table/column/sheet/named-range
names, which are the most common source of #REF!/#NAME? errors when
formulas are generated programmatically.
"""
import os
import re
import openpyxl

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PATH = os.path.join(REPO_ROOT, "output", "Ecommerce_Performance_Dashboard.xlsx")
wb = openpyxl.load_workbook(PATH)

# ---- Build table -> set(columns) map ---------------------------------------
table_cols = {}
for ws in wb.worksheets:
    for name in ws.tables:
        tbl = ws.tables[name]
        table_cols[name] = {c.name for c in tbl.tableColumns}

# ---- Defined names -----------------------------------------------------------
defined_names = set(wb.defined_names.keys())

# ---- Sheet names ----------------------------------------------------------------
sheet_names = set(wb.sheetnames)

TBL_REF_RE = re.compile(r"(tbl_[A-Za-z0-9_]+)\[@?\[?([A-Za-z0-9_ ]+)\]?\]")
NAMED_RANGE_RE = re.compile(
    r"\b(KPI_[A-Za-z]+|EX_[A-Za-z]+|CA_[A-Za-z]+|PR_[A-Za-z]+|RV_[A-Za-z]+|AsOfDate|"
    r"YearList|CategoryList|LoyaltyList|CountryList|PeriodList|SubcategoryList|"
    r"CustomerTypeList|SentimentList|TrendViewList)\b"
)
SHEET_REF_RE = re.compile(r"(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_ ]*))!\$?[A-Z]{1,3}\$?\d+")

errors = []
n_formula_cells = 0

for ws in wb.worksheets:
    for row in ws.iter_rows():
        for cell in row:
            v = cell.value
            if not isinstance(v, str) or not v.startswith("="):
                continue
            n_formula_cells += 1
            loc = f"{ws.title}!{cell.coordinate}"

            # 1. table[col] references
            for m in TBL_REF_RE.finditer(v):
                tname, cname = m.group(1), m.group(2)
                if tname not in table_cols:
                    errors.append(f"{loc}: unknown table '{tname}' in formula: {v}")
                    continue
                if cname not in table_cols[tname]:
                    errors.append(
                        f"{loc}: unknown column '{cname}' in table '{tname}' "
                        f"(valid: {sorted(table_cols[tname])}) in formula: {v}"
                    )

            # 2. named ranges
            for m in NAMED_RANGE_RE.finditer(v):
                nname = m.group(1)
                if nname not in defined_names:
                    errors.append(f"{loc}: unknown named range '{nname}' in formula: {v}")

            # 3. cross-sheet references
            for m in SHEET_REF_RE.finditer(v):
                sname = m.group(1) or m.group(2)
                if sname not in sheet_names:
                    errors.append(f"{loc}: reference to unknown sheet '{sname}' in formula: {v}")

print(f"Scanned {n_formula_cells:,} formula cells across {len(wb.sheetnames)} sheets.")
print(f"Tables found: {len(table_cols)}")
print(f"Defined names found: {len(defined_names)}")

if errors:
    print(f"\n{len(errors)} ISSUE(S) FOUND:\n")
    for e in errors[:200]:
        print(" -", e)
    if len(errors) > 200:
        print(f"... and {len(errors) - 200} more")
else:
    print("\nNo structural issues found.")

"""Sanity-check the Excel formula PATTERNS used in build_dashboard.py on a tiny workbook.

The `formulas` library can't parse Excel Table structured references
(tbl_x[col]), so this test mirrors the same logic using plain cell ranges to
confirm the underlying function behaviour (XLOOKUP, SUMIFS/COUNTIFS/MINIFS,
the order_seq running-COUNTIFS trick, RANK+tiebreak, dynamic arrays, IF
dropdown pattern, boolean COUNTIF). Non-overlapping column blocks are used to
avoid any accidental cross-references.
"""
from openpyxl import Workbook
import datetime as dt

wb = Workbook()
ws = wb.active
ws.title = "Sheet1"

# ---- Block 1: Products  A1:D6 ----
ws.append(["product_id", "product_name", "category", "price"])
for row in [
    ("p1", "Widget A", "Cat1", 10.0),
    ("p2", "Widget B", "Cat2", 20.0),
    ("p3", "Widget C", "Cat1", 30.0),
    ("p4", "Widget D", "Cat2", 5.0),
    ("p5", "Widget E", "Cat1", 30.0),
]:
    ws.append(list(row))
PID_LIST = "$A$2:$A$6"
NAME_LIST = "$B$2:$B$6"
CAT_LIST = "$C$2:$C$6"

# ---- Block 2: Purchases  F1:L9 ----
purch = [
    ("o1", "u1", "p1", 2, 10.0, 20.0, dt.datetime(2023, 1, 5)),
    ("o1", "u1", "p2", 1, 20.0, 20.0, dt.datetime(2023, 1, 5)),
    ("o2", "u1", "p3", 1, 30.0, 30.0, dt.datetime(2023, 2, 10)),
    ("o3", "u2", "p1", 3, 10.0, 30.0, dt.datetime(2023, 1, 20)),
    ("o4", "u3", "p4", 1, 5.0, 5.0, dt.datetime(2023, 3, 1)),
    ("o5", "u2", "p5", 1, 30.0, 30.0, dt.datetime(2023, 4, 1)),
    ("o6", "u4", "p5", 1, 30.0, 30.0, dt.datetime(2023, 4, 2)),
    ("o7", "u1", "p1", 1, 10.0, 10.0, dt.datetime(2023, 5, 1)),
]
ws["F1"] = "order_id"; ws["G1"] = "user_id"; ws["H1"] = "product_id"
ws["I1"] = "quantity"; ws["J1"] = "unit_price"; ws["K1"] = "total_amount"; ws["L1"] = "order_date"
for i, row in enumerate(purch):
    r = 2 + i
    for j, val in enumerate(row):
        c = ws.cell(row=r, column=6 + j, value=val)
        if j == 6:
            c.number_format = "yyyy-mm-dd"
ORDR = "$F$2:$F$9"
USRR = "$G$2:$G$9"
PIDR = "$H$2:$H$9"
TOTR = "$K$2:$K$9"
DATER = "$L$2:$L$9"

# ---- Block 3: Sessions  N1:O4 ----
ws["N1"] = "session_id"; ws["O1"] = "is_converted"
ws["N2"] = "s1"; ws["O2"] = True
ws["N3"] = "s2"; ws["O3"] = False
ws["N4"] = "s3"; ws["O4"] = True

# ---- Block 4: single-value formula tests, rows 12-20, cols A(label)/B(formula) ----
ws["A12"] = "XLOOKUP category for p3 (expect Cat1)"
ws["B12"] = f'=XLOOKUP("p3",{PID_LIST},{CAT_LIST})'

ws["A13"] = "Revenue p1 SUMIFS (expect 60)"
ws["B13"] = f'=SUMIFS({TOTR},{PIDR},"p1")'

ws["A14"] = "Order line count o1 COUNTIFS (expect 2)"
ws["B14"] = f'=COUNTIFS({ORDR},"o1")'

ws["A15"] = "Min order date o1 MINIFS (expect 2023-01-05)"
ws["B15"] = f'=MINIFS({DATER},{ORDR},"o1")'
ws["B15"].number_format = "yyyy-mm-dd"

ws["A16"] = "Converted sessions COUNTIF TRUE (expect 2)"
ws["B16"] = '=COUNTIF(O2:O4,TRUE)'

ws["A17"] = "Distinct users UNIQUE/COUNTA (expect 4)"
ws["B17"] = f'=COUNTA(UNIQUE({USRR}))'

ws["A18"] = "FILTER+SORT Cat1 names asc (expect Widget A/C/E spill)"
ws["B18"] = f'=SORT(FILTER({NAME_LIST},{CAT_LIST}="Cat1"),1,1)'

ws["A19"] = "Filter cell value"
ws["B19"] = "Cat1"
ws["A20"] = "Revenue filtered by category dropdown (expect 90 = p1+p3+p5)"
ws["B20"] = (f'=SUMPRODUCT(({PIDR}<>"")*'
              f'(IF(B19="All",1,IFERROR(MATCH({PIDR},FILTER({PID_LIST},{CAT_LIST}=B19),0)>0,0)))*{TOTR})')

ws["A21"] = "Revenue filtered, dropdown=All (expect 145)"
ws["B21"] = (f'=SUMPRODUCT(({PIDR}<>"")*'
              f'(IF("All"="All",1,IFERROR(MATCH({PIDR},FILTER({PID_LIST},{CAT_LIST}="All"),0)>0,0)))*{TOTR})')

# ---- Block 5: order_seq pattern, rows 23-30, cols A-E ----
order_ids = ["o1", "o2", "o3", "o4", "o5", "o6", "o7"]
ws["A23"] = "order_id"; ws["B23"] = "order_date"; ws["C23"] = "user_id"
ws["D23"] = "order_seq"; ws["E23"] = "is_repeat"
for i, oid in enumerate(order_ids):
    r = 24 + i
    ws[f"A{r}"] = oid
    ws[f"B{r}"] = f'=MINIFS({DATER},{ORDR},A{r})'
    ws[f"B{r}"].number_format = "yyyy-mm-dd"
    ws[f"C{r}"] = f'=XLOOKUP(A{r},{ORDR},{USRR})'
    ws[f"D{r}"] = f'=COUNTIFS($C$24:$C{r},C{r},$B$24:$B{r},"<="&B{r})'
    ws[f"E{r}"] = f'=IF(D{r}>1,1,0)'
# expected order_seq: o1(u1)=1, o2(u1)=2, o3(u2)=1, o4(u3)=1, o5(u2)=2, o6(u4)=1, o7(u1)=3

# ---- Block 6: RANK + tiebreak unique rank, rows 23-28, cols G-I ----
ws["G23"] = "product_id"; ws["H23"] = "revenue"; ws["I23"] = "unique_rank"
for i, pid in enumerate(["p1", "p2", "p3", "p4", "p5"]):
    r = 24 + i
    ws[f"G{r}"] = pid
    ws[f"H{r}"] = f'=SUMIFS({TOTR},{PIDR},G{r})'
    ws[f"I{r}"] = f'=RANK(H{r},$H$24:$H$28,0)+COUNTIF($H$24:H{r},H{r})-1'
# expected revenue: p1=60, p2=20, p3=30, p4=5, p5=30 -> ranks: p1=1, p3=2, p5=3, p2=4, p4=5

ws["K23"] = "rank"; ws["L23"] = "product_name"
ws["K24"] = 1; ws["K25"] = 2; ws["K26"] = 3
ws["L24"] = '=INDEX($G$24:$G$28,MATCH(K24,$I$24:$I$28,0))'
ws["L25"] = '=INDEX($G$24:$G$28,MATCH(K25,$I$24:$I$28,0))'
ws["L26"] = '=INDEX($G$24:$G$28,MATCH(K26,$I$24:$I$28,0))'
# expect Top-1=p1, Top-2=p3 (tie-break over p5), Top-3=p5

# ---- Block 7: non-spilling Top-N via INDEX(SORT(FILTER(CHOOSE(...)))) , rows 31-33 ----
# Top-2 products with price >= 10, sorted by price desc, columns: name(1), price(2)
ws["A31"] = "Top1 name (expect Widget C or E - tie @30, FILTER keeps p3 first)"
ws["B31"] = (f'=INDEX(SORT(FILTER(CHOOSE({{1,2}},{NAME_LIST},$D$2:$D$6),'
              f'$D$2:$D$6>=10),2,-1),1,1)')
ws["A32"] = "Top1 price (expect 30)"
ws["B32"] = (f'=INDEX(SORT(FILTER(CHOOSE({{1,2}},{NAME_LIST},$D$2:$D$6),'
              f'$D$2:$D$6>=10),2,-1),1,2)')
ws["A33"] = "Top3 name (expect Widget B, price 20)"
ws["B33"] = (f'=INDEX(SORT(FILTER(CHOOSE({{1,2}},{NAME_LIST},$D$2:$D$6),'
              f'$D$2:$D$6>=10),2,-1),3,1)')

# ---- Block 8: "All"-aware category filter for non-spilling Top-N, rows 35-40 ----
# revenue per product computed via formula in Q2:Q6 (p1=60,p2=20,p3=30,p4=5,p5=30)
for i in range(5):
    r = 2 + i
    ws[f"Q{r}"] = f'=SUMIFS({TOTR},{PIDR},A{r})'
REV_LIST = "$Q$2:$Q$6"

ws["A36"] = "CategoryFilter value"
ws["B36"] = "Cat1"
ws["A37"] = "Top1 name when filter=Cat1 (expect Widget A / p1, revenue 60)"
ws["B37"] = (f'=INDEX(SORT(FILTER(CHOOSE({{1,2}},{NAME_LIST},{REV_LIST}),'
              f'({CAT_LIST}=B36)+(B36="All")),2,-1),1,1)')
ws["A38"] = "Top1 revenue when filter=Cat1 (expect 60)"
ws["B38"] = (f'=INDEX(SORT(FILTER(CHOOSE({{1,2}},{NAME_LIST},{REV_LIST}),'
              f'({CAT_LIST}=B36)+(B36="All")),2,-1),1,2)')
ws["A39"] = "Count of filtered rows when filter=Cat1 (expect 3)"
ws["B39"] = f'=SUMPRODUCT((({CAT_LIST}=B36)+(B36="All")>0)*1)'
ws["A40"] = "Count of filtered rows when filter=All (expect 5)"
ws["B40"] = f'=SUMPRODUCT((({CAT_LIST}="All")+("All"="All")>0)*1)'

wb.save("test_formulas.xlsx")
print("Saved test_formulas.xlsx")

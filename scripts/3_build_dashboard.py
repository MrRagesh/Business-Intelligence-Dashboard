"""Build dashboard/Business_Intelligence_Dashboard.xlsx from the cleaned CSV.
Note: formulas are calculated by Excel when the workbook is opened.
The workbook shipped in dashboard/ is already built and calculated; you do NOT need to run this."""
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, DoughnutChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
df = pd.read_csv(ROOT/"data/cleaned/sales_clean.csv", parse_dates=["Order Date"])
N = len(df); L = N + 1
NAVY = "1F3864"
def fill(c): return PatternFill("solid", start_color=c)
def font(**k): return Font(name="Arial", **k)
thin = Side(style="thin", color="D9D9D9"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
INR = '"₹"#,##0'; PCT = '0.0%'; NUM = '#,##0'

wb = Workbook()
D = wb.active; D.title = "Dashboard"
S = wb.create_sheet("Sales Analysis"); C = wb.create_sheet("Customer Analysis"); R = wb.create_sheet("Regional Analysis")
T = wb.create_sheet("Data"); G = wb.create_sheet("Cleaning Log"); H = wb.create_sheet("How to Use"); X = wb.create_sheet("Lists")

# ---------- Data
cols = list(df.columns)
def header(ws, row, col, labels):
    for i, v in enumerate(labels):
        c = ws.cell(row, col+i, v); c.font = font(bold=True, color="FFFFFF"); c.fill = fill(NAVY)
        c.alignment = Alignment(horizontal="center"); c.border = box
header(T, 1, 1, cols + ["In Filter"])
col = {c: chr(65+i) for i, c in enumerate(cols)}
FL = chr(65+len(cols))
filters = [("Year", "C5", sorted(df.Year.unique().tolist())),
           ("Region", "F5", sorted(df.Region.unique())),
           ("Category", "I5", sorted(df.Category.unique())),
           ("Segment", "L5", sorted(df.Segment.unique()))]
for r, rec in enumerate(df.itertuples(index=False), start=2):
    for i, v in enumerate(rec):
        c = T.cell(r, i+1, v.to_pydatetime() if isinstance(v, pd.Timestamp) else v); c.font = font(size=10)
    T.cell(r, 2).number_format = "dd-mmm-yyyy"
    conds = ",".join(f'OR(Dashboard!${a[0]}${a[1:]}="All",{col[n]}{r}=Dashboard!${a[0]}${a[1:]})' for n, a, _ in filters)
    c = T[f"{FL}{r}"]; c.value = f"=IF(AND({conds}),1,0)"; c.font = font(size=10)
for i in range(len(cols)+1): T.column_dimensions[chr(65+i)].width = 16
T.freeze_panes = "A2"; T.auto_filter.ref = f"A1:{FL}{L}"
def rng(n): return f"Data!${col[n]}$2:${col[n]}${L}"
F = f"Data!${FL}$2:${FL}${L}"

def table(ws, title, field, items, top=4):
    ws["A1"] = title; ws["A1"].font = font(bold=True, size=14, color=NAVY)
    ws["A2"] = "All figures update automatically from the filters on the Dashboard sheet."; ws["A2"].font = font(italic=True, color="666666")
    header(ws, top, 1, [field, "Sales", "Profit", "Orders", "Quantity", "Profit Margin"])
    for j, it in enumerate(items):
        r = top+1+j
        crit = f'{rng(field)},$A{r},{F},1'
        vals = [it, f"=SUMIFS({rng('Sales')},{crit})", f"=SUMIFS({rng('Profit')},{crit})",
                f"=COUNTIFS({crit})", f"=SUMIFS({rng('Quantity')},{crit})", f"=IF(B{r}=0,0,C{r}/B{r})"]
        for k, (v, f_) in enumerate(zip(vals, [None, INR, INR, NUM, NUM, PCT])):
            c = ws.cell(r, k+1, v); c.font = font(); c.border = box
            if f_: c.number_format = f_
    for k, w in zip("ABCDEF", [24, 18, 16, 12, 12, 15]): ws.column_dimensions[k].width = w
    return top+1, top+len(items)

months = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()
m1, m2 = table(S, "Sales Analysis", "Month", months, 4)
c1, c2 = table(S, "Sales Analysis", "Category", sorted(df.Category.unique()), 19)
s1, s2 = table(S, "Sales Analysis", "Sub-Category", sorted(df["Sub-Category"].unique()), 25)
g1, g2 = table(R, "Regional Analysis", "Region", sorted(df.Region.unique()), 4)
t1, t2 = table(R, "Regional Analysis", "State", sorted(df.State.unique()), 11)
e1, e2 = table(C, "Customer Analysis", "Segment", sorted(df.Segment.unique()), 4)
a1, a2 = table(C, "Customer Analysis", "Customer Name", sorted(df["Customer Name"].unique()), 24)
C["A23"] = "All customers"; C["A23"].font = font(bold=True, color=NAVY)
header(C, 24, 7, ["Rank"])
for r in range(a1, a2+1):
    C.cell(r, 7, f"=RANK(B{r},$B${a1}:$B${a2})+COUNTIF($B${a1-1}:B{r-1},B{r})").font = font()
C["A9"] = "Top 10 customers by sales"; C["A9"].font = font(bold=True, color=NAVY)
header(C, 10, 1, ["Customer", "Sales", "Rank"])
for k in range(10):
    r = 11+k
    C.cell(r, 3, k+1)
    C.cell(r, 2, f"=INDEX($B${a1}:$B${a2},MATCH(C{r},$G${a1}:$G${a2},0))").number_format = INR
    C.cell(r, 1, f'=IF(B{r}=0,"-",INDEX($A${a1}:$A${a2},MATCH(C{r},$G${a1}:$G${a2},0)))')
    for k2 in (1,2,3): C.cell(r, k2).font = font(); C.cell(r, k2).border = box

# ---------- Lists
for i, (n, a, items) in enumerate(filters):
    L_ = chr(65+i)
    X[f"{L_}1"] = n
    for j, v in enumerate(["All"] + list(items)): X.cell(j+2, i+1, v)
    dv = DataValidation(type="list", formula1=f"=Lists!${L_}$2:${L_}${len(items)+2}", allow_blank=False,
                        showErrorMessage=True, errorTitle="Invalid choice", error="Please pick a value from the list.")
    D.add_data_validation(dv); dv.add(a)
X.sheet_state = "hidden"

# ---------- Dashboard
D.sheet_view.showGridLines = False
for i in range(1, 19): D.column_dimensions[chr(64+i)].width = 12.5
D.merge_cells("A1:R2"); D["A1"] = "BUSINESS INTELLIGENCE DASHBOARD"
D["A1"].font = font(bold=True, size=22, color="FFFFFF"); D["A1"].fill = fill(NAVY)
D["A1"].alignment = Alignment(horizontal="center", vertical="center")
D.merge_cells("A3:R3"); D["A3"] = "Sales, Customer & Regional Performance  |  2023-2025  |  Change the yellow boxes to filter everything"
D["A3"].font = font(italic=True, color="555555"); D["A3"].alignment = Alignment(horizontal="center")
for n, a, _ in filters:
    c = D[a]; c.value = "All"; c.font = font(bold=True, color="0000FF"); c.fill = fill("FFFF00")
    c.alignment = Alignment(horizontal="center"); c.border = box
    lab = D.cell(5, c.column-1, n + " ▸"); lab.font = font(bold=True, color=NAVY); lab.alignment = Alignment(horizontal="right")
D.column_dimensions["I"].width = 17
kp = [("TOTAL SALES", f"=SUMIFS({rng('Sales')},{F},1)", INR),
      ("TOTAL PROFIT", f"=SUMIFS({rng('Profit')},{F},1)", INR),
      ("PROFIT MARGIN", "=IF(A8=0,0,D8/A8)", PCT),
      ("ORDERS", f"=SUM({F})", NUM),
      ("CUSTOMERS", f"=COUNTIF('Customer Analysis'!$D${a1}:$D${a2},\">0\")", NUM),
      ("AVG ORDER VALUE", "=IF(J8=0,0,A8/J8)", INR)]
for i, (lab, f_, nf) in enumerate(kp):
    cc = 1 + i*3
    D.merge_cells(start_row=7, start_column=cc, end_row=7, end_column=cc+2)
    D.merge_cells(start_row=8, start_column=cc, end_row=9, end_column=cc+2)
    a = D.cell(7, cc, lab); a.font = font(bold=True, size=9, color="C9D6EA"); a.fill = fill(NAVY); a.alignment = Alignment(horizontal="center")
    b = D.cell(8, cc, f_); b.number_format = nf; b.font = font(bold=True, size=19, color="FFFFFF"); b.fill = fill("2E5597")
    b.alignment = Alignment(horizontal="center", vertical="center")

def prep(ch, title, pos, legend=False):
    ch.title = title; ch.title.overlay = False; ch.roundedCorners = False
    ch.width = 14.6; ch.height = 7.4
    if legend: ch.legend.position = "b"; ch.legend.overlay = False
    else: ch.legend = None
    if not isinstance(ch, DoughnutChart):
        ch.x_axis.delete = False; ch.y_axis.delete = False; ch.y_axis.numFmt = '#,##0'
    D.add_chart(ch, pos)
def data(ch, ws, r1, r2, c=2):
    ch.add_data(Reference(ws, min_col=c, min_row=r1-1, max_row=r2), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=r1, max_row=r2))
    for s in ch.series:
        s.graphicalProperties.line.solidFill = "2E5597"
        if not isinstance(ch, LineChart): s.graphicalProperties.solidFill = "2E5597"
ch = LineChart(); data(ch, S, m1, m2); prep(ch, "Monthly Sales Trend (₹)", "A11")
ch = BarChart(); data(ch, S, c1, c2); prep(ch, "Sales by Category (₹)", "G11")
ch = BarChart(); data(ch, R, g1, g2); prep(ch, "Sales by Region (₹)", "M11")
ch = BarChart(); ch.type = "bar"; data(ch, C, 11, 20); ch.x_axis.scaling.orientation = "maxMin"; prep(ch, "Top 10 Customers by Sales (₹)", "A27")
ch = BarChart(); ch.type = "bar"; data(ch, S, s1, s2, 3); ch.series[0].invertIfNegative = False
ch.x_axis.tickLblPos = "low"; prep(ch, "Profit by Sub-Category (₹)", "G27")
ch = DoughnutChart(); ch.add_data(Reference(C, min_col=2, min_row=e1-1, max_row=e2), titles_from_data=True)
ch.set_categories(Reference(C, min_col=1, min_row=e1, max_row=e2)); prep(ch, "Sales by Customer Segment", "M27", legend=True)

D.merge_cells("A43:R43"); D["A43"] = "KEY BUSINESS INSIGHTS  (update automatically with the filters)"
D["A43"].font = font(bold=True, color="FFFFFF", size=12); D["A43"].fill = fill(NAVY)
def best(sheet, r1, r2, c, fn="MAX"):
    q = f"'{sheet}'!"
    return f"INDEX({q}$A${r1}:$A${r2},MATCH({fn}({q}${c}${r1}:${c}${r2}),{q}${c}${r1}:${c}${r2},0))"
def val(sheet, r1, r2, c, fn="MAX"): return f"{fn}('{sheet}'!${c}${r1}:${c}${r2})"
money = lambda x: f'TEXT({x},"#,##0")'
ins = [
 f'="• Best region: "&{best("Regional Analysis",g1,g2,"B")}&" with sales of ₹"&{money(val("Regional Analysis",g1,g2,"B"))}',
 f'="• Best category: "&{best("Sales Analysis",c1,c2,"B")}&" with sales of ₹"&{money(val("Sales Analysis",c1,c2,"B"))}',
 f'="• Peak month: "&{best("Sales Analysis",m1,m2,"B")}&" with sales of ₹"&{money(val("Sales Analysis",m1,m2,"B"))}',
 '="• Top customer: "&\'Customer Analysis\'!A11&" with sales of ₹"&TEXT(\'Customer Analysis\'!B11,"#,##0")',
 f'="• Most profitable sub-category: "&{best("Sales Analysis",s1,s2,"C")}&" with profit of ₹"&{money(val("Sales Analysis",s1,s2,"C"))}',
 f'=IF({val("Sales Analysis",s1,s2,"C","MIN")}<0,"• Needs attention: "&{best("Sales Analysis",s1,s2,"C","MIN")}&" is making a loss of ₹"&TEXT(-{val("Sales Analysis",s1,s2,"C","MIN")},"#,##0")&". Review pricing and discounts.","• No loss-making sub-category in the current selection.")',
]
for i, f_ in enumerate(ins):
    r = 44+i; D.merge_cells(f"A{r}:R{r}")
    D[f"A{r}"] = f'=IF($J$8=0,"{"• No orders match these filters. Try another combination." if i==0 else ""}",{f_[1:]})'
    D[f"A{r}"].font = font(size=11); D.row_dimensions[r].height = 20
D.page_setup.orientation = "landscape"; D.sheet_properties.pageSetUpPr.fitToPage = True
D.print_area = "A1:R49"

# ---------- Cleaning log & How to use
raw = pd.read_csv(ROOT/"data/raw/sales_raw.csv")
log = [["Step","Problem in raw data","Fix applied"],
 [1, f"{len(raw)-N} duplicate orders", "Removed duplicates by Order ID"],
 [2, "Region typed in mixed case (NORTH / North)", "Standardised to Title Case"],
 [3, "Extra spaces around Category values", "Trimmed whitespace"],
 [4, f"{int(raw.drop_duplicates('Order ID').Discount.isna().sum())} blank Discount values", "Replaced with 0"],
 [5, "Dates stored as text", "Converted to real dates; added Year and Month columns"],
 ["", f"Raw rows: {len(raw)}", f"Clean rows: {N}"],
 ["", "Note", "Dataset is synthetic sample data created for this project (scripts/1_generate_data.py)."]]
for i, row in enumerate(log):
    if i == 0: header(G, 1, 1, row)
    else:
        for k, v in enumerate(row): G.cell(i+1, k+1, v).font = font()
for k, w in zip("ABC", [8, 46, 80]): G.column_dimensions[k].width = w
steps = ["HOW TO USE THIS DASHBOARD", "",
 "1. Open the Dashboard sheet. If Excel shows a yellow bar, click 'Enable Editing'.",
 "2. Click a yellow box (Year, Region, Category or Segment) and pick a value from the dropdown.",
 "3. All KPI cards, charts and insights update automatically.",
 "4. To reset, set all four boxes back to All.",
 "5. Detailed tables are in Sales Analysis, Customer Analysis and Regional Analysis.",
 "", "Edit only the four yellow cells. Everything else is calculated.",
 "Example: Year = 2025, Region = South, Category = Technology, Segment = All."]
for i, s_ in enumerate(steps): H.cell(i+1, 1, s_).font = font(bold=(i == 0), size=14 if i == 0 else 11)
H.column_dimensions["A"].width = 110

out = ROOT/"dashboard/Business_Intelligence_Dashboard.xlsx"
wb.save(out); print("saved", out)

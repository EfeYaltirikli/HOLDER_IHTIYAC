"""Builds HOLDER_IHTIYAC.xlsx: holder need per scenario (max / min / own scenarios).

Formulas only (no macros). Greedy fill is exact here because the limits are nested
(part max <= fixture group count <= total machines).
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.comments import Comment

NP = 40      # part rows
NH = 30      # holder columns
NG = 20      # fixture groups
NS = 10      # own scenarios
P0 = 8       # first part row on Inputs / Calc_H / Scenarios
PL = P0 + NP - 1
HC0 = 5      # first holder column (E)
M = "Inputs!$C$3"
BLK = NP + 4

F = "Arial"
f_norm = Font(name=F, size=10)
f_bold = Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=14, bold=True)
f_in = Font(name=F, size=10, color="0000FF")
f_head = Font(name=F, size=10, bold=True, color="FFFFFF")
fill_in = PatternFill("solid", fgColor="FFF2CC")
fill_head = PatternFill("solid", fgColor="1F4E78")
fill_sub = PatternFill("solid", fgColor="DDEBF7")
fill_res = PatternFill("solid", fgColor="E2EFDA")
thin = Side(style="thin", color="BFBFBF")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
HIDE0 = '0;-0;"";@'

wb = Workbook()


def hc(j):           # holder column letter, j = 0..NH-1
    return L(HC0 + j)


def style(ws, rng, font=None, fill=None, border=True, align=None, fmt=None):
    cells = ws[rng]
    if not isinstance(cells, tuple): cells = ((cells,),)
    elif cells and not isinstance(cells[0], tuple): cells = (cells,)
    for row in cells:
        for c in row:
            if font: c.font = font
            if fill: c.fill = fill
            if border: c.border = box
            if align: c.alignment = align
            if fmt: c.number_format = fmt


def header(ws, rng):
    style(ws, rng, font=f_head, fill=fill_head, align=center)


# ---------------------------------------------------------------- README
rd = wb.active
rd.title = "README"
lines = [
    ("Holder need calculator", f_title),
    ("", None),
    ("What you fill in (yellow cells, blue text):", f_bold),
    ("1. Inputs  - C3: total number of machines.", None),
    ("2. Inputs  - row 7 from column E: holder type names (up to 30).", None),
    ("3. Inputs  - rows 8-47: part name, max machines it can run on at once, fixture group (optional),", None),
    ("              and how many of each holder ONE machine needs for that part (full holder set).", None),
    ("4. Fixtures - group name and how many fixtures exist (= max machines the group's parts can use together).", None),
    ("5. Scenarios - type how many machines run each part, one column per scenario (optional).", None),
    ("6. Inputs  - row 4: holders you have now, row 5: holders in open purchase requests.", None),
    ("", None),
    ("What you get:", f_bold),
    ("Results - Max needed: the highest count of each holder over all valid machine splits = stock you need.", None),
    ("Results - Missing now = Max - on hand. Missing after purchase = Max - on hand - purchase requested.", None),
    ("Results - Min when all machines busy: the lowest count of each holder when every machine is running.", None),
    ("Results - the two tables below show which machine split gives each max and each min.", None),
    ("Scenarios - holder totals for your own splits, with checks for machine, part and fixture limits.", None),
    ("", None),
    ("Rules:", f_bold),
    ("- Every machine cutting a part needs that part's full holder set (3 machines x 4 holders = 12).", None),
    ("- A part can run on at most its 'Max machines at once' machines. Blank = no limit (total machines).", None),
    ("- Parts in the same fixture group together use at most the group's fixture count. Blank count = no limit.", None),
    ("- Blank fixture group = the part has its own fixture (only its own max applies).", None),
    ("- Total machines used never exceeds the machine count.", None),
    ("- Max and min are computed separately per holder type, so each holder can have its own worst case.", None),
    ("", None),
    ("The example data (PART-A ... PART-E, HSK holders, FX-1/FX-2) is only a sample: overwrite or delete it.", f_bold),
    ("Do not edit the Calc_* sheets; they are the working sheets behind Results.", None),
]
for i, (t, fnt) in enumerate(lines, 1):
    c = rd.cell(i, 1, t)
    c.font = fnt or f_norm
rd.column_dimensions["A"].width = 110

# ---------------------------------------------------------------- Inputs
ws = wb.create_sheet("Inputs")
ws["A1"] = "Inputs"; ws["A1"].font = f_title
ws["A3"] = "Total machines"; ws["A3"].font = f_bold
ws["C3"] = 8
style(ws, "C3", font=f_in, fill=fill_in, fmt="0")
ws["D3"] = "<- machines in the shop"; ws["D3"].font = f_norm
ws["A2"] = "Yellow = you fill in. Holder cells = how many of that holder ONE machine needs for the part."
ws["A2"].font = f_norm
for r, t in ((4, "On hand (we have) ->"), (5, "Purchase requested ->"), (6, "Holder per machine:")):
    ws[f"D{r}"] = t
    ws[f"D{r}"].font = f_bold
    ws[f"D{r}"].alignment = Alignment(horizontal="right")
style(ws, f"{hc(0)}4:{hc(NH-1)}5", font=f_in, fill=fill_in, fmt="0", align=Alignment(horizontal="center"))
for col, t in zip("ABCD", ["#", "Part", "Max machines at once", "Fixture group"]):
    ws[f"{col}7"] = t
for j in range(NH):
    ws.cell(7, HC0 + j)
header(ws, f"A7:D7")
style(ws, f"{hc(0)}7:{hc(NH-1)}7", font=Font(name=F, size=10, bold=True, color="0000FF"),
      fill=fill_in, align=center)
for i in range(NP):
    r = P0 + i
    ws.cell(r, 1, i + 1)
style(ws, f"A{P0}:A{PL}", font=f_norm, align=center)
style(ws, f"B{P0}:{hc(NH-1)}{PL}", font=f_in, fill=fill_in)
style(ws, f"C{P0}:C{PL}", fmt="0", align=Alignment(horizontal="center"))
style(ws, f"{hc(0)}{P0}:{hc(NH-1)}{PL}", fmt="0", align=Alignment(horizontal="center"))
ws.row_dimensions[7].height = 45
ws.column_dimensions["A"].width = 5
ws.column_dimensions["B"].width = 22
ws.column_dimensions["C"].width = 12
ws.column_dimensions["D"].width = 21
for j in range(NH):
    ws.column_dimensions[hc(j)].width = 11
ws.freeze_panes = f"{hc(0)}{P0}"

# sample data
holders = ["HSK63 Shrink", "HSK63 Hydraulic", "HSK63 ER32", "HSK63 Weldon", "HSK63 Shell mill", "HSK100 Shrink"]
parts = [  # name, max, group, counts
    ("PART-A", 3, "FX-1", [6, 2, 1, 0, 1, 0]),
    ("PART-B", 2, "FX-1", [4, 3, 0, 2, 0, 1]),
    ("PART-C", 4, None, [2, 0, 3, 1, 1, 0]),
    ("PART-D", 2, "FX-2", [8, 1, 0, 0, 2, 2]),
    ("PART-E", 3, "FX-2", [3, 4, 2, 1, 0, 0]),
]
for j, h in enumerate(holders):
    ws.cell(7, HC0 + j, h)
for j, (have, pr) in enumerate([(20, 4), (10, 0), (8, 2), (4, 0), (5, 0), (2, 2)]):
    ws.cell(4, HC0 + j, have); ws.cell(5, HC0 + j, pr)
for i, (n, mx, g, cnt) in enumerate(parts):
    r = P0 + i
    ws.cell(r, 2, n); ws.cell(r, 3, mx)
    if g: ws.cell(r, 4, g)
    for j, v in enumerate(cnt):
        ws.cell(r, HC0 + j, v)
ws["B8"].comment = Comment("Example row. Overwrite with your own parts.", "HOLDER")

dv_int = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                        showErrorMessage=True, error="Whole number >= 0")
ws.add_data_validation(dv_int)
dv_int.add(f"C{P0}:C{PL}"); dv_int.add(f"{hc(0)}{P0}:{hc(NH-1)}{PL}"); dv_int.add("C3"); dv_int.add(f"{hc(0)}4:{hc(NH-1)}5")
dv_grp = DataValidation(type="list", formula1=f"=Fixtures!$A$5:$A${4+NG}", allow_blank=True,
                        showErrorMessage=True, error="Pick a group from the Fixtures sheet (or leave blank)")
ws.add_data_validation(dv_grp)
dv_grp.add(f"D{P0}:D{PL}")

# ---------------------------------------------------------------- Fixtures
fx = wb.create_sheet("Fixtures")
fx["A1"] = "Fixture groups"; fx["A1"].font = f_title
fx["A2"] = "Parts that share a fixture: the group's parts together can run on at most 'Fixture count' machines."
fx["A2"].font = f_norm
for col, t in zip("ABC", ["Fixture group", "Fixture count", "Parts in group"]):
    fx[f"{col}4"] = t
header(fx, "A4:C4")
for i in range(NG):
    r = 5 + i
    fx[f"C{r}"] = f'=IF(A{r}="","",COUNTIF(Inputs!$D${P0}:$D${PL},A{r}))'
style(fx, f"A5:B{4+NG}", font=f_in, fill=fill_in)
style(fx, f"C5:C{4+NG}", font=f_norm, align=Alignment(horizontal="center"))
style(fx, f"B5:B{4+NG}", fmt="0", align=Alignment(horizontal="center"))
fx["A5"], fx["B5"] = "FX-1", 3
fx["A6"], fx["B6"] = "FX-2", 2
fx.add_data_validation(dv2 := DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0",
                                             allow_blank=True, showErrorMessage=True, error="Whole number >= 0"))
dv2.add(f"B5:B{4+NG}")
fx.column_dimensions["A"].width = 18
fx.column_dimensions["B"].width = 14
fx.column_dimensions["C"].width = 14
fx.freeze_panes = "A5"

# ---------------------------------------------------------------- Calc_H (cleaned numbers)
ch = wb.create_sheet("Calc_H")
ch["A1"] = "Working sheet - do not edit. Cleaned inputs."
ch["A1"].font = f_bold
for col, t in zip("ABCD", ["#", "Max machines", "Group key", "Group cap"]):
    ch[f"{col}7"] = t
for j in range(NH):
    ch.cell(7, HC0 + j, f"=Inputs!{hc(j)}7&\"\"")
for i in range(NP):
    r = P0 + i
    ch[f"A{r}"] = i + 1
    ch[f"B{r}"] = (f'=IF(TRIM(Inputs!B{r}&"")="",0,IF(Inputs!C{r}="",N({M}),'
                   f'MAX(0,INT(N(Inputs!C{r})))))')
    ch[f"C{r}"] = f'=IF(Inputs!D{r}="","#"&A{r},Inputs!D{r}&"")'
    look = f"INDEX(Fixtures!$B$5:$B${4+NG},MATCH(Inputs!D{r},Fixtures!$A$5:$A${4+NG},0))"
    ch[f"D{r}"] = f'=IF(Inputs!D{r}="",B{r},IFERROR(IF({look}="",N({M}),MAX(0,INT(N({look})))),0))'
    for j in range(NH):
        ch[f"{hc(j)}{r}"] = f"=MAX(0,N(Inputs!{hc(j)}{r}))"
for c in ch[7]:
    c.font = f_bold

# rank sheets
for name, op in (("Calc_RankMax", ">"), ("Calc_RankMin", "<")):
    rk = wb.create_sheet(name)
    rk["A1"] = f"Working sheet - do not edit. Order of parts ({'largest' if op == '>' else 'smallest'} holder count first)."
    rk["A1"].font = f_bold
    for j in range(NH):
        col = hc(j)
        for i in range(NP):
            r = P0 + i
            rk[f"{col}{r}"] = (f'=COUNTIF(Calc_H!{col}${P0}:{col}${PL},"{op}"&Calc_H!{col}{r})'
                               f'+COUNTIF(Calc_H!{col}${P0}:{col}{r},Calc_H!{col}{r})')


# greedy blocks
def block_sheet(name, rank_sheet, is_max):
    b = wb.create_sheet(name)
    b["A1"] = (f"Working sheet - do not edit. Greedy fill: "
               f"{'most holders first' if is_max else 'fewest holders first, all machines busy'}.")
    b["A1"].font = f_bold
    heads = ["Order", "Part #", "Part", "Holders / machine", "Max machines", "Group key", "Group cap",
             "Machines", "Holders used"]
    for j in range(NH):
        s = 3 + j * BLK
        col = hc(j)
        b[f"A{s}"] = f'="Holder: "&Inputs!{col}7'
        b[f"G{s}"] = "Total"
        b[f"H{s}"] = f"=SUM(H{s+2}:H{s+1+NP})"
        b[f"I{s}"] = f"=SUM(I{s+2}:I{s+1+NP})"
        for c in b[s]:
            c.font = f_bold
        for k, t in enumerate(heads):
            b.cell(s + 1, k + 1, t).font = f_bold
        for k in range(NP):
            r = s + 2 + k
            b[f"A{r}"] = k + 1
            b[f"B{r}"] = f"=MATCH(A{r},{rank_sheet}!{col}${P0}:{col}${PL},0)"
            b[f"C{r}"] = f'=INDEX(Inputs!$B${P0}:$B${PL},B{r})&""'
            b[f"D{r}"] = f"=INDEX(Calc_H!{col}${P0}:{col}${PL},B{r})"
            b[f"E{r}"] = f"=INDEX(Calc_H!$B${P0}:$B${PL},B{r})"
            b[f"F{r}"] = f"=INDEX(Calc_H!$C${P0}:$C${PL},B{r})"
            b[f"G{r}"] = f"=INDEX(Calc_H!$D${P0}:$D${PL},B{r})"
            fill = (f"MAX(0,MIN(E{r},N({M})-SUM(H${s+1}:H{r-1}),"
                    f"G{r}-SUMIF(F${s+1}:F{r-1},F{r},H${s+1}:H{r-1})))")
            b[f"H{r}"] = f"=IF(D{r}<=0,0,{fill})" if is_max else f"={fill}"
            b[f"I{r}"] = f"=D{r}*H{r}"
    b.column_dimensions["A"].width = 24
    b.column_dimensions["C"].width = 18
    return b


block_sheet("Calc_Max", "Calc_RankMax", True)
block_sheet("Calc_Min", "Calc_RankMin", False)


def bs(j):
    return 3 + j * BLK


# ---------------------------------------------------------------- Results
rs = wb.create_sheet("Results", 1)
rs["A1"] = "Results"; rs["A1"].font = f_title
rs["A3"] = "Total machines"; rs["C3"] = f"=N({M})"
rs["A4"] = "Machines that can run at once"; rs["C4"] = f"=Calc_Min!H{bs(0)}"
rs["D4"] = (f'=IF(C4<C3,"Not every machine can be busy with these limits: Min column uses "&C4&" machines","")')
rs["A5"] = "Parts with an unknown fixture group"
rs["C5"] = (f'=SUMPRODUCT((Inputs!$D${P0}:$D${PL}<>"")*'
            f'(COUNTIF(Fixtures!$A$5:$A${4+NG},Inputs!$D${P0}:$D${PL})=0))')
rs["D5"] = '=IF(C5>0,"Fix the group names on Inputs column D (they must match the Fixtures sheet)","")'
for r in (3, 4, 5):
    rs[f"A{r}"].font = f_bold
    rs[f"C{r}"].font = f_bold
    rs[f"C{r}"].alignment = Alignment(horizontal="center")
    rs[f"D{r}"].font = Font(name=F, size=10, bold=True, color="C00000")

H0 = 8
for col, t in zip("ABCDEFG", ["Holder", "Max needed", "Min when all machines busy",
                              "On hand", "Purchase requested", "Missing now", "Missing after purchase"]):
    rs[f"{col}{H0-1}"] = t
header(rs, f"A{H0-1}:G{H0-1}")
rs.row_dimensions[H0-1].height = 45
for j in range(NH):
    r = H0 + j
    rs[f"A{r}"] = f'=IF(Inputs!{hc(j)}7="","",Inputs!{hc(j)}7)'
    rs[f"B{r}"] = f'=IF(A{r}="","",Calc_Max!I{bs(j)})'
    rs[f"C{r}"] = f'=IF(A{r}="","",Calc_Min!I{bs(j)})'
    rs[f"D{r}"] = f'=IF(A{r}="","",N(Inputs!{hc(j)}4))'
    rs[f"E{r}"] = f'=IF(A{r}="","",N(Inputs!{hc(j)}5))'
    rs[f"F{r}"] = f'=IF(A{r}="","",MAX(0,B{r}-D{r}))'
    rs[f"G{r}"] = f'=IF(A{r}="","",MAX(0,B{r}-D{r}-E{r}))'
rs[f"A{H0+NH}"] = "TOTAL"
for cl in "BCDEFG":
    rs[f"{cl}{H0+NH}"] = f"=SUM({cl}{H0}:{cl}{H0+NH-1})"
style(rs, f"A{H0+NH}:G{H0+NH}", font=f_bold, fill=fill_sub, fmt="0", align=Alignment(horizontal="center"))
style(rs, f"A{H0}:G{H0+NH-1}", font=f_norm, align=Alignment(horizontal="center"))
style(rs, f"A{H0}:A{H0+NH-1}", align=Alignment(horizontal="left"))
style(rs, f"B{H0}:B{H0+NH-1}", font=f_bold, fill=fill_res, fmt="0")
style(rs, f"C{H0}:G{H0+NH-1}", fmt="0")
rs.conditional_formatting.add(f"F{H0}:G{H0+NH}",
                              FormulaRule(formula=[f"N(F{H0})>0"],  # N(): blank rows ("") must stay white
                                          font=Font(color="C00000", bold=True), fill=PatternFill(bgColor="FFC7CE")))


def split_table(top, title, blocksheet):
    rs[f"A{top}"] = title
    rs[f"A{top}"].font = Font(name=F, size=12, bold=True)
    hr = top + 1
    rs[f"A{hr}"] = "Part  \\  Holder"
    for j in range(NH):
        rs.cell(hr, 2 + j, f'=Inputs!{hc(j)}7&""')
    header(rs, f"A{hr}:{L(1+NH)}{hr}")
    for i in range(NP):
        r = hr + 1 + i
        rs[f"A{r}"] = f'=Inputs!B{P0+i}&""'
        for j in range(NH):
            s = bs(j)
            rs.cell(r, 2 + j,
                    f"=SUMIF({blocksheet}!$B${s+2}:$B${s+1+NP},{i+1},{blocksheet}!$H${s+2}:$H${s+1+NP})")
    style(rs, f"A{hr+1}:{L(1+NH)}{hr+NP}", font=f_norm, fmt=HIDE0, align=Alignment(horizontal="center"))
    style(rs, f"A{hr+1}:A{hr+NP}", align=Alignment(horizontal="left"))
    tr = hr + NP + 1
    rs[f"A{tr}"] = "Machines used"
    for j in range(NH):
        cl = L(2 + j)
        rs[f"{cl}{tr}"] = f"=SUM({cl}{hr+1}:{cl}{hr+NP})"
    style(rs, f"A{tr}:{L(1+NH)}{tr}", font=f_bold, fill=fill_sub, fmt=HIDE0, align=Alignment(horizontal="center"))
    rs.row_dimensions[hr].height = 45
    return tr


t1 = H0 + NH + 3
end1 = split_table(t1, "Machine split that gives each MAX (machines per part)", "Calc_Max")
split_table(end1 + 3, "Machine split that gives each MIN with all machines busy (machines per part)", "Calc_Min")
rs.column_dimensions["A"].width = 30
for j in range(NH):
    rs.column_dimensions[L(2 + j)].width = 13
rs.freeze_panes = "B8"

# ---------------------------------------------------------------- Scenarios
red = PatternFill(bgColor="FFC7CE")
green = PatternFill(bgColor="C6EFCE")
redf = Font(color="9C0006", bold=True)
sc = wb.create_sheet("Scenarios", 2)
sc["A1"] = "Own scenarios"; sc["A1"].font = f_title
sc["A3"] = "Type how many machines run each part (yellow). Red = a limit is broken, or more holders than on hand + requested. Scenario names in row 7 can be changed."
sc["A3"].font = f_norm
S0 = HC0  # first scenario column E
SL = L(S0 + NS - 1)
for col, t in zip("ABCD", ["#", "Part", "Max machines", "Fixture group"]):
    sc[f"{col}7"] = t
header(sc, "A7:D7")
for k in range(NS):
    sc.cell(7, S0 + k, f"Scenario {k+1}")
style(sc, f"{L(S0)}7:{SL}7", font=Font(name=F, size=10, bold=True, color="0000FF"), fill=fill_in, align=center)
for i in range(NP):
    r = P0 + i
    sc[f"A{r}"] = i + 1
    sc[f"B{r}"] = f'=Inputs!B{r}&""'
    sc[f"C{r}"] = f'=IF(B{r}="","",Calc_H!B{r})'
    sc[f"D{r}"] = f'=Inputs!D{r}&""'
style(sc, f"A{P0}:D{PL}", font=f_norm)
style(sc, f"A{P0}:A{PL}", align=Alignment(horizontal="center"))
style(sc, f"C{P0}:C{PL}", align=Alignment(horizontal="center"))
style(sc, f"{L(S0)}{P0}:{SL}{PL}", font=f_in, fill=fill_in, fmt="0", align=Alignment(horizontal="center"))
dv3 = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                     showErrorMessage=True, error="Whole number >= 0")
sc.add_data_validation(dv3)
dv3.add(f"{L(S0)}{P0}:{SL}{PL}")
# example scenarios
for (r, c, v) in [(8, 0, 3), (10, 0, 3), (11, 0, 2), (9, 1, 2), (10, 1, 4), (12, 1, 2)]:
    sc.cell(r, S0 + c, v)

R_USED, R_LIM, R_MOK, R_POK, R_FOK, R_ST = PL + 2, PL + 3, PL + 4, PL + 5, PL + 6, PL + 7
G0 = PL + 11  # fixture rows start
GL = G0 + NG - 1
HR0 = GL + 4   # holder rows start
HRL = HR0 + NH - 1
labels = {R_USED: "Machines used", R_LIM: "Total machines", R_MOK: "Machines over the total",
          R_POK: "Parts over their max", R_FOK: "Fixture groups over / unknown", R_ST: "STATUS"}
for r, t in labels.items():
    sc[f"B{r}"] = t
    sc[f"B{r}"].font = f_bold
for k in range(NS):
    cl = L(S0 + k)
    sc[f"{cl}{R_USED}"] = f"=SUM({cl}{P0}:{cl}{PL})"
    sc[f"{cl}{R_LIM}"] = f"=N({M})"
    sc[f"{cl}{R_MOK}"] = f"=MAX(0,{cl}{R_USED}-{cl}{R_LIM})"
    sc[f"{cl}{R_POK}"] = f"=SUMPRODUCT(--({cl}{P0}:{cl}{PL}>Calc_H!$B${P0}:$B${PL}))"
    sc[f"{cl}{R_FOK}"] = (f'=SUMPRODUCT(($A${G0}:$A${GL}<>"")*({cl}{G0}:{cl}{GL}>$C${G0}:$C${GL}))'
                         f'+SUMPRODUCT(({cl}{P0}:{cl}{PL}>0)*($D${P0}:$D${PL}<>"")'  # group not on Fixtures
                         f'*(COUNTIF(Fixtures!$A$5:$A${4+NG},$D${P0}:$D${PL})=0))')
    sc[f"{cl}{R_ST}"] = (f'=IF({cl}{R_USED}=0,"-",IF({cl}{R_MOK}+{cl}{R_POK}+{cl}{R_FOK}=0,'
                         f'IF({cl}{R_USED}={cl}{R_LIM},"OK (all busy)","OK"),"CHECK"))')
style(sc, f"B{R_USED}:{SL}{R_ST}", font=f_norm, fill=fill_sub, align=Alignment(horizontal="center"))
style(sc, f"B{R_USED}:B{R_ST}", font=f_bold, align=Alignment(horizontal="left"))
style(sc, f"{L(S0)}{R_ST}:{SL}{R_ST}", font=f_bold)

sc[f"A{G0-2}"] = "Fixture group use"
sc[f"A{G0-2}"].font = Font(name=F, size=12, bold=True)
for col, t in zip("ABC", ["Group", "", "Fixture count"]):
    sc[f"{col}{G0-1}"] = t
for k in range(NS):
    sc.cell(G0 - 1, S0 + k, f"={L(S0+k)}7")
header(sc, f"A{G0-1}:{SL}{G0-1}")
for g in range(NG):
    r = G0 + g
    fr = 5 + g
    sc[f"A{r}"] = f'=Fixtures!A{fr}&""'
    sc[f"C{r}"] = f'=IF(A{r}="","",IF(Fixtures!B{fr}="",N({M}),Fixtures!B{fr}))'
    for k in range(NS):
        cl = L(S0 + k)
        sc[f"{cl}{r}"] = f'=IF($A{r}="","",SUMIF($D${P0}:$D${PL},$A{r},{cl}${P0}:{cl}${PL}))'
style(sc, f"A{G0}:{SL}{GL}", font=f_norm, fmt="0", align=Alignment(horizontal="center"))

sc[f"A{HR0-2}"] = "Holders needed"
sc[f"A{HR0-2}"].font = Font(name=F, size=12, bold=True)
for col, t in zip("ABCD", ["Holder", "Max needed", "On hand + requested", ""]):
    sc[f"{col}{HR0-1}"] = t
for k in range(NS):
    sc.cell(HR0 - 1, S0 + k, f"={L(S0+k)}7")
header(sc, f"A{HR0-1}:{SL}{HR0-1}")
for j in range(NH):
    r = HR0 + j
    sc[f"A{r}"] = f'=Inputs!{hc(j)}7&""'
    sc[f"B{r}"] = f'=IF(A{r}="","",Results!B{H0+j})'
    sc[f"C{r}"] = f'=IF(A{r}="","",Results!D{H0+j}+Results!E{H0+j})'
    for k in range(NS):
        cl = L(S0 + k)
        sc[f"{cl}{r}"] = f'=IF($A{r}="","",SUMPRODUCT({cl}${P0}:{cl}${PL},Calc_H!{hc(j)}${P0}:{hc(j)}${PL}))'
style(sc, f"A{HR0}:{SL}{HRL}", font=f_norm, fmt="0", align=Alignment(horizontal="center"))
style(sc, f"B{HR0}:B{HRL}", font=f_bold, fill=fill_res)
sc.conditional_formatting.add(f"{L(S0)}{HR0}:{SL}{HRL}",
                              FormulaRule(formula=[f'AND($A{HR0}<>"",N({L(S0)}{HR0})>N($C{HR0}))'], fill=red, font=redf))

sc.conditional_formatting.add(f"{L(S0)}{P0}:{SL}{PL}",
                              FormulaRule(formula=[f"N({L(S0)}{P0})>Calc_H!$B{P0}"], fill=red, font=redf))
sc.conditional_formatting.add(f"{L(S0)}{G0}:{SL}{GL}",
                              FormulaRule(formula=[f'AND($A{G0}<>"",N({L(S0)}{G0})>N($C{G0}))'], fill=red, font=redf))
sc.conditional_formatting.add(f"{L(S0)}{R_MOK}:{SL}{R_FOK}",
                              CellIsRule(operator="greaterThan", formula=["0"], fill=red, font=redf))
sc.conditional_formatting.add(f"{L(S0)}{R_ST}:{SL}{R_ST}",
                              FormulaRule(formula=[f'{L(S0)}{R_ST}="CHECK"'], fill=red, font=redf))
sc.conditional_formatting.add(f"{L(S0)}{R_ST}:{SL}{R_ST}",
                              FormulaRule(formula=[f'LEFT({L(S0)}{R_ST},2)="OK"'], fill=green,
                                          font=Font(color="006100", bold=True)))
sc.column_dimensions["A"].width = 18
sc.column_dimensions["B"].width = 30
sc.column_dimensions["C"].width = 13
sc.column_dimensions["D"].width = 14
for k in range(NS):
    sc.column_dimensions[L(S0 + k)].width = 12
sc.row_dimensions[7].height = 30
sc.freeze_panes = f"{L(S0)}{P0}"

for n in ("Calc_H", "Calc_RankMax", "Calc_RankMin", "Calc_Max", "Calc_Min"):
    wb[n].sheet_state = "hidden"
    wb[n].sheet_properties.tabColor = "808080"
wb["Inputs"].sheet_properties.tabColor = "FFC000"
wb["Fixtures"].sheet_properties.tabColor = "FFC000"
wb["Results"].sheet_properties.tabColor = "70AD47"
wb["Scenarios"].sheet_properties.tabColor = "4472C4"
wb.move_sheet("Inputs", -(wb.index(wb["Inputs"]) - 1))
wb.move_sheet("Fixtures", -(wb.index(wb["Fixtures"]) - 2))
wb.active = 1
out = __file__.replace("build.py", "HOLDER_IHTIYAC.xlsx")
wb.save(out)
print("saved", out, [s.title for s in wb.worksheets])

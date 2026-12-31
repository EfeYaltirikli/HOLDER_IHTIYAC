"""Builds HOLDER_IHTIYAC.xlsx (v2): paste the holder table, get the estimated holder need.

Formulas only, no macros. The file has no data: the user's two-table block is pasted on PASTE!B1.
Per scenario and machine type:
  1. shared fixtures are split between the parts of a fixture group (or given by priority),
  2. machines are given by priority number; equal numbers share what is left.
"""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

NP, NH, NG, NO = 20, 20, 10, 10      # parts, holders per table, fixture groups, own scenarios
NA = NP + 1                          # auto scenarios: balanced + each part first
NS = NO + NA
PR = 150                             # rows read on PASTE
AREA = f"PASTE!$A$1:$AC${PR}"

F = "Arial"
norm, bold = Font(name=F, size=10), Font(name=F, size=10, bold=True)
title, sub = Font(name=F, size=14, bold=True), Font(name=F, size=12, bold=True)
fin, finb = Font(name=F, size=10, color="0000FF"), Font(name=F, size=10, bold=True, color="0000FF")
fhead = Font(name=F, size=10, bold=True, color="FFFFFF")
fred = Font(name=F, size=10, bold=True, color="C00000")
fill = lambda c: PatternFill("solid", fgColor=c)
YEL, HEAD, BLUE, GREEN = fill("FFF2CC"), fill("1F4E78"), fill("DDEBF7"), fill("E2EFDA")
red, green = PatternFill(bgColor="FFC7CE"), PatternFill(bgColor="C6EFCE")
redf, greenf = Font(color="9C0006", bold=True), Font(color="006100", bold=True)
thin = Side(style="thin", color="BFBFBF")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
CEN = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center")
HIDE0 = '0;-0;"";@'

wb = Workbook()


def style(ws, rng, font=norm, fl=None, align=CEN, fmt=None, border=True):
    for row in ws[rng]:
        for c in row:
            c.font = font
            if fl: c.fill = fl
            if align: c.alignment = align
            if fmt: c.number_format = fmt
            if border: c.border = box


def head(ws, rng):
    style(ws, rng, fhead, HEAD)


def put(ws, ref, v, font=norm):
    ws[ref] = v
    ws[ref].font = font


rd = wb.active
rd.title = "README"
pa, pt, sc, rs, hs, au = (wb.create_sheet(n) for n in
                          ("PASTE", "PARTS", "SCENARIOS", "RESULTS", "HOLDERS", "AUTO"))
ci = wb.create_sheet("Calc_In")
CH = [wb.create_sheet(f"Calc_H{m}") for m in (1, 2)]
CS = [wb.create_sheet(f"Calc_S{m}") for m in (1, 2)]
cn = wb.create_sheet("Calc_N")
CX = [wb.create_sheet(f"Calc_X{m}") for m in (1, 2)]

# ================================================================ README
lines = [
    ("Holder need calculator", title), ("", norm),
    ("Steps", sub),
    ("1. PASTE: copy your whole table (both machine types together) and paste it on cell B1.", norm),
    ("2. PARTS: type the number of machines of each type.", norm),
    ("    Give parts that use the same fixture the same fixture group (F1, F2 ...). Leave it blank if the fixture is not shared.", norm),
    ("    Each machine type has its own group column: a fixture can be shared on one type and not on the other.", norm),
    ("3. SCENARIOS: make your own scenarios (optional). Type priority 1, 2, 3 ... for the parts you want to run.", norm),
    ("4. RESULTS: read the estimated need of each holder and how many are missing.", norm),
    ("", norm),
    ("How machines are given to parts", sub),
    ("- One machine cutting a part uses one fixture and that part's full holder set.", norm),
    ("- Priority 1 gets every machine it has fixtures for, then priority 2 gets from what is left, and so on.", norm),
    ("- Parts with the same priority number share the machines by fixture count. Parts of one fixture group share about half and half.", norm),
    ("- A part with no priority and no fixed number is not cut in that scenario.", norm),
    ("- Parts in one fixture group never use more fixtures together than the group has.", norm),
    ("- SPLIT (normal): parts of one group in the same scenario share its fixtures half and half. An odd one goes to the higher priority.", norm),
    ("- PRIORITY: the higher priority part takes the shared fixtures first, the other part gets the rest.", norm),
    ("- Fixed machines: type a number to set a part yourself. Fixed machines are given first.", norm),
    ("", norm),
    ("Fixtures in a group", sub),
    ("- The group has as many fixtures as the largest fixture count of its parts (5 and 4 gives 5).", norm),
    ("- If that is wrong, type the real number in the yellow cells of the group table on PARTS.", norm),
    ("", norm),
    ("Auto scenarios", sub),
    ("- The file also makes its own scenarios: one balanced, and one for each part with that part first and the rest balanced.", norm),
    ("- You can see them on AUTO. Set their weight to 0 on PARTS to leave them out.", norm),
    ("", norm),
    ("Estimated need", sub),
    ("- It is the average of all scenarios with status OK, rounded up. Weight 2 counts a scenario twice, weight 0 leaves it out.", norm),
    ("- Missing now = estimated need - IN USE. Missing after PO = estimated need - IN USE - PO.", norm),
    ("- Max possible and Min all busy are the highest and lowest need over every possible machine split, not only the scenarios.", norm),
    ("", norm),
    ("Limits", sub),
    (f"- {NP} different parts, {NH} holders per machine type, {NG} fixture groups, {NO} own scenarios.", norm),
    ("- A blank row ends a table. If you paste a table with a different part order, check the yellow cells on PARTS and SCENARIOS again.", norm),
    ("- Yellow cells are for you. Do not change the other cells.", norm),
]
for i, (t, f) in enumerate(lines, 1):
    put(rd, f"A{i}", t, f)
rd.column_dimensions["A"].width = 125

# ================================================================ PASTE
put(pa, "B1", "Paste your table here (cell B1)", finb)
pa["B1"].fill = YEL
for c, w in {"A": 6, "B": 16, "C": 26}.items():
    pa.column_dimensions[c].width = w
for j in range(NH):
    pa.column_dimensions[L(4 + j)].width = 10

# ================================================================ Calc_In: find the tables
put(ci, "A1", "Working sheet - do not edit.", bold)
put(ci, "A2", "Label column")
ci["B2"] = "=" + "".join(f'IF(COUNTIF(PASTE!${c}$1:${c}${PR},"*IN USE*")>0,{n},' for c, n in (("C", 3), ("B", 2), ("D", 4))) + "3)))"
LAB = "Calc_In!$B$2"
for r, t in ((3, "IN USE row"), (4, "First part row"), (5, "Name"), (6, "Last row")):
    put(ci, f"A{r}", t)
col = f"INDEX({AREA},0,{LAB})"
ci["B3"] = f'=IFERROR(MATCH("*IN USE*",{col},0),0)'
for a, b in (("B", "C"), ("C", "D")):
    ci[f"{b}3"] = (f'=IF({a}3=0,0,IFERROR({a}3+MATCH("*IN USE*",INDEX({AREA},{a}3+1,{LAB}):INDEX({AREA},{PR},{LAB}),0),0))')
for m, (a, nx) in enumerate((("B", "C"), ("C", "D"))):
    ci[f"{a}4"] = (f'=IF({a}3=0,0,1+IFERROR({a}3+MATCH("*FIXTURE*",INDEX({AREA},{a}3+1,{LAB}):'
                   f'INDEX({AREA},{a}3+6,{LAB}),0),{a}3+3))')
    ci[f"{a}5"] = (f'=IF({a}3=0,"Machine type {m+1}",IF(TRIM(INDEX({AREA},{a}3,{LAB}-1)&"")="","Machine type {m+1}",'
                   f'TRIM(INDEX({AREA},{a}3,{LAB}-1)&"")))')
    ci[f"{a}6"] = f"=IF({nx}3>0,{nx}3-1,{PR})"
NAME = ["Calc_In!$B$5", "Calc_In!$C$5"]
RAW = 10                                         # raw part rows: type 1, then type 2
for k, t in enumerate(("No", "Row", "Part", "First seen", "Index")):
    put(ci, f"{L(k+1)}{RAW-1}", t, bold)
for m, a in enumerate("BC"):
    for i in range(NP):
        r = RAW + m * NP + i
        ci[f"A{r}"] = i + 1
        ci[f"B{r}"] = f"=IF({a}$4=0,0,IF({a}$4+{i}>{a}$6,0,{a}$4+{i}))"
        nm = f'IF(B{r}=0,"",TRIM(INDEX({AREA},B{r},{LAB}-1)&""))'
        ci[f"C{r}"] = f"={nm}" if i == 0 else f'=IF(C{r-1}="","",{nm})'
        ci[f"D{r}"] = (f'=IF(C{r}="",0,1)' if r == RAW else
                       f'=IF(C{r}="",0,IF(SUMPRODUCT(--(C${RAW}:C{r-1}=C{r}))>0,0,1))')
        ci[f"E{r}"] = f'=IF(D{r}=1,SUM(D${RAW}:D{r}),"")'
RE = RAW + 2 * NP - 1

# ================================================================ PARTS
P0, PL = 10, 10 + NP - 1
put(pt, "A1", "Parts, machines and shared fixtures", title)
put(pt, "A2", "Yellow = you fill in. Part names and fixture counts come from PASTE.")
put(pt, "A4", "Machine type", fhead); put(pt, "C4", "Number of machines", fhead)
head(pt, "A4:C4")
for r in (4, 5, 6): pt.merge_cells(f"A{r}:B{r}")
for m in (0, 1):
    pt[f"A{5+m}"] = f"={NAME[m]}"
put(pt, "A7", "Weight of each auto scenario in the average (0 = leave out)", bold)
pt["F7"] = 1
MC = ["PARTS!$C$5", "PARTS!$C$6"]
style(pt, "A5:B6", bold, align=LEFT)
style(pt, "C5:C6", finb, YEL, fmt="0")
style(pt, "F7:F7", finb, YEL)
for c, t in zip("ABCDEF", ("#", "Part", f'={NAME[0]}&" fixture group"', f'={NAME[1]}&" fixture group"',
                            f'={NAME[0]}&" fixtures"', f'={NAME[1]}&" fixtures"')):
    pt[f"{c}{P0-1}"] = t
head(pt, f"A{P0-1}:F{P0-1}")
GC = [f"$C${P0}:$C${PL}", f"$D${P0}:$D${PL}"]     # fixture group column per machine type
for i in range(NP):
    r = P0 + i
    pt[f"A{r}"] = i + 1
    pt[f"B{r}"] = f'=IFERROR(INDEX(Calc_In!$C${RAW}:$C${RE},MATCH(A{r},Calc_In!$E${RAW}:$E${RE},0)),"")'
    for m, c in enumerate("EF"):
        pt[f"{c}{r}"] = f'=IF(B{r}="","",Calc_H{m+1}!D{8+i})'
style(pt, f"A{P0}:F{PL}")
style(pt, f"B{P0}:B{PL}", bold, align=LEFT)
style(pt, f"C{P0}:D{PL}", fin, YEL)
# group table
put(pt, "H8", "Fixture groups, separate for each machine type (yellow = type the real number only if the auto number is wrong)", bold)
pt[f"H{P0-1}"] = "Group"
GL = P0 + NG - 1
for m, cc in enumerate(("IJK", "LMN")):
    for c, t in zip(cc, ("parts", "auto", "real")):
        pt[f"{c}{P0-1}"] = f'={NAME[m]}&" {t}"'
    for g in range(NG):
        r = P0 + g
        pt[f"H{r}"] = f"F{g+1}"
        pt[f"{cc[0]}{r}"] = f'=SUMPRODUCT(({GC[m]}=$H{r})*($B${P0}:$B${PL}<>""))'
        pt[f"{cc[1]}{r}"] = f"=SUMPRODUCT(MAX(({GC[m]}=$H{r})*Calc_H{m+1}!$D$8:$D${7+NP}))"
head(pt, f"H{P0-1}:N{P0-1}")
style(pt, f"H{P0}:N{GL}", fmt=HIDE0)
for c in "KN":
    style(pt, f"{c}{P0}:{c}{GL}", fin, YEL, fmt="0")
for c, w in dict(A=6, B=18, C=14, D=14, E=12, F=12, G=4, H=9, I=12, J=12, K=12, L=12, M=12, N=12).items():
    pt.column_dimensions[c].width = w
pt.row_dimensions[P0 - 1].height = 32
pt.freeze_panes = f"C{P0}"


def whole(ws, *rngs, op="greaterThanOrEqual", lo="0", msg="Whole number, 0 or more"):
    dv = DataValidation(type="whole", operator=op, formula1=lo, allow_blank=True, showErrorMessage=True, error=msg)
    ws.add_data_validation(dv)
    for g in rngs: dv.add(g)


def lst(ws, src, rng, msg):
    dv = DataValidation(type="list", formula1=src, allow_blank=True, showErrorMessage=True, error=msg)
    ws.add_data_validation(dv); dv.add(rng)


whole(pt, "C5:C6", f"K{P0}:K{GL}", f"N{P0}:N{GL}")
dvw = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                     showErrorMessage=True, error="0 or more")
pt.add_data_validation(dvw); dvw.add("F7")
lst(pt, f"=$H${P0}:$H${GL}", f"C{P0}:D{PL}", "Pick F1 to F10 or leave it blank")

# ================================================================ Calc_H1/2: clean numbers per part
H0 = 8                                           # first holder column (H)
C0, CL = 8, 7 + NP                               # part rows on all Calc sheets
num = lambda x: f"IFERROR(MAX(0,VALUE({x})),0)"
for m, w in enumerate(CH):
    a = "BC"[m]
    top = f"Calc_In!${a}$3"
    put(w, "A1", "Working sheet - do not edit.", bold)
    for c, t in zip("ABCDEFG", ("No", "Part", "Paste row", "Fixtures", "Group key", "Group fixtures", "Group order")):
        put(w, f"{c}7", t, bold)
    for r, t in ((3, "In use"), (4, "PO"), (5, "Holder")):
        put(w, f"G{r}", t, bold)
    for j in range(NH):
        c, pc = L(H0 + j), f"{LAB}+{j+1}"
        h1, h2 = (f'TRIM(SUBSTITUTE(INDEX({AREA},{top}+{d},{pc})&"",CHAR(10)," "))' for d in (2, 3))
        w[f"{c}5"] = f'=IF({top}=0,"",IF({h1}<>"",{h1},{h2}))'
        w[f"{c}3"] = f'=IF({c}5="",0,{num(f"INDEX({AREA},{top},{pc})")})'
        w[f"{c}4"] = f'=IF({c}5="",0,{num(f"INDEX({AREA},{top}+1,{pc})")})'
    r1, r2 = RAW + m * NP, RAW + (m + 1) * NP - 1
    for i in range(NP):
        r, q = C0 + i, P0 + i
        w[f"A{r}"] = i + 1
        w[f"B{r}"] = f"=PARTS!B{q}"
        w[f"C{r}"] = f'=IF(B{r}="",0,IFERROR(INDEX(Calc_In!$B${r1}:$B${r2},MATCH(B{r},Calc_In!$C${r1}:$C${r2},0)),0))'
        w[f"D{r}"] = f"=IF(C{r}=0,0,INT({num(f'INDEX({AREA},C{r},{LAB})')}))"
        pg, au_, re_ = f"PARTS!{'CD'[m]}{q}", "JM"[m], "KN"[m]
        w[f"E{r}"] = f'=IF({pg}="","#"&A{r},{pg}&"")'
        gm = f"MATCH({pg},PARTS!$H${P0}:$H${GL},0)"
        w[f"F{r}"] = (f'=IF({pg}="",D{r},IFERROR(IF(INDEX(PARTS!${re_}${P0}:${re_}${GL},{gm})="",'
                      f'INDEX(PARTS!${au_}${P0}:${au_}${GL},{gm}),INDEX(PARTS!${re_}${P0}:${re_}${GL},{gm})),0))')
        w[f"G{r}"] = f"=MATCH(E{r},E${C0}:E${CL},0)"
        for j in range(NH):
            c = L(H0 + j)
            w[f"{c}{r}"] = f'=IF(OR($C{r}=0,{c}$5=""),0,{num(f"INDEX({AREA},$C{r},{LAB}+{j+1})")})'

# ================================================================ SCENARIOS (own)
S0, BW = 7, 6                                    # first block column, block width (5 + spacer)
R_NAME, R_MODE, R_W, R_HD = 5, 6, 7, 9
R_MA, R_FA, R_US, R_ID, R_ST = PL + 2, PL + 3, PL + 4, PL + 5, PL + 6
sb = lambda s: S0 + s * BW
put(sc, "A1", "Own scenarios", title)
put(sc, "A2", "Type priority 1, 2, 3 ... for the parts you want to run. Same number = they share. Blank = not cut in that scenario.")
put(sc, "A3", "Fixed = your own number of machines (optional). The green columns show how many machines each part gets.")
for r, t in ((R_NAME, "Scenario name"), (R_MODE, "Shared fixtures: SPLIT or PRIORITY"), (R_W, "Weight in the average (blank = 1)")):
    put(sc, f"B{r}", t, bold)
for c, t in zip("ABCDEF", ("#", "Part", *(f"=PARTS!{x}{P0-1}" for x in "CDEF"))):
    sc[f"{c}{R_HD}"] = t
head(sc, f"A{R_HD}:F{R_HD}")
for i in range(NP):
    r = P0 + i
    sc[f"A{r}"] = i + 1
    sc[f"B{r}"] = f"=PARTS!B{r}"
    for c in "CD": sc[f"{c}{r}"] = f'=PARTS!{c}{r}&""'
    for c in "EF": sc[f"{c}{r}"] = f"=PARTS!{c}{r}"
style(sc, f"A{P0}:F{PL}")
style(sc, f"B{P0}:B{PL}", bold, align=LEFT)
for r, t in ((R_MA, "Machines available"), (R_FA, "Fixtures available for these parts"), (R_US, "Machines used"),
             (R_ID, "Machines idle (no fixture left)"), (R_ST, "STATUS")):
    put(sc, f"B{r}", t, bold)

# ================================================================ Calc_S1/2: scenario engine
EW = 11                                          # engine block: fixed,in,prio,key,left,split,q1,room,quota,group machines,machines
eb = lambda s: 2 + s * EW
for m, w in enumerate(CS):
    H = f"Calc_H{m+1}"
    CNT, KEY, CAP, GO = (f"{H}!${c}${C0}:${c}${CL}" for c in "DEFG")
    put(w, "A1", "Working sheet - do not edit.", bold)
    for r, t in ((3, "Scenario"), (4, "Split shared"), (5, "Machines"), (6, "Left after fixed"),
                 (CL + 2, "Used"), (CL + 3, "Fixtures"), (CL + 4, "Problems"), (CL + 5, "Weight")):
        put(w, f"A{r}", t, bold)
    for i in range(NP):
        w[f"A{C0+i}"] = i + 1
    for s in range(NS):
        b = eb(s)
        fx, on, pr, ky, lf, sp, q1, rm, qt, ga, al = (L(b + k) for k in range(EW))
        R = lambda c: f"{c}${C0}:{c}${CL}"
        own = s < NO
        if own:
            c0 = sb(s)
            w[f"{fx}3"] = f"=SCENARIOS!{L(c0)}{R_NAME}"
            w[f"{fx}4"] = f'=IF(UPPER(TRIM(SCENARIOS!{L(c0)}{R_MODE}&""))="PRIORITY",0,1)'
        else:
            k = s - NO                           # 0 = balanced, k = part k first
            w[f"{fx}3"] = "Balanced" if k == 0 else f'=IF({H}!$B{C0+k-1}="","",{H}!$B{C0+k-1}&" first")'
            w[f"{fx}4"] = 1
        w[f"{fx}5"] = f"=INT(MAX(0,N({MC[m]})))"
        w[f"{fx}6"] = f"=MAX(0,{fx}5-SUM({R(fx)}))"
        for n_, t in zip((fx, on, pr, ky, lf, sp, q1, rm, qt, ga, al),
                         ("Fixed", "In", "Priority", "Key", "Group left", "Split", "Quota 1", "Room", "Quota", "Group machines", "Machines")):
            put(w, f"{n_}7", t, bold)
        for i in range(NP):
            r, q = C0 + i, P0 + i
            if own:
                fc = f"SCENARIOS!{L(c0+1+m)}{q}"
                w[f"{fx}{r}"] = f'=IF(OR({H}!$B{r}="",{fc}=""),"",INT(MAX(0,N({fc}))))'
                w[f"{pr}{r}"] = f'=IF({H}!$B{r}="",0,INT(MAX(0,N(SCENARIOS!{L(c0)}{q}))))'
            else:
                w[f"{fx}{r}"] = '=""'
                w[f"{pr}{r}"] = f'=IF({H}!$B{r}="",0,{1 if k == 0 or i == k-1 else 2})'
            w[f"{on}{r}"] = f'=IF(AND({fx}{r}="",{pr}{r}>0,{H}!$D{r}>0),1,0)'
            w[f"{ky}{r}"] = f"=IF({on}{r}=1,{pr}{r}*100+$A{r},0)"
            g = f"{KEY},{H}!$E{r}"
            w[f"{lf}{r}"] = f"=MAX(0,{H}!$F{r}-SUMIFS({R(fx)},{g}))"
            nth = f'COUNTIFS({g},{R(on)},1,{R(ky)},"<="&{ky}{r})'
            tot = f"COUNTIFS({g},{R(on)},1)"
            w[f"{sp}{r}"] = (f"=IF({on}{r}=0,0,IF({fx}$4=1,ROUNDUP({lf}{r}*{nth}/{tot},0)-ROUNDUP({lf}{r}*({nth}-1)/{tot},0),"
                             f"IF({nth}=1,{lf}{r},0)))")
            w[f"{q1}{r}"] = f"=MIN({H}!$D{r},{sp}{r})"
            w[f"{rm}{r}"] = f"={on}{r}*({H}!$D{r}-{q1}{r})"
            w[f"{qt}{r}"] = (f"=IF({on}{r}=0,0,{q1}{r}+MAX(0,MIN({rm}{r},{lf}{r}-SUMIFS({R(q1)},{g})"
                             f'-SUMIFS({R(rm)},{g},{R(ky)},"<"&{ky}{r}))))')
            T = f"SUMIFS({R(qt)},{R(pr)},{pr}{r})"
            A = f'MAX(0,MIN({fx}$6-SUMIFS({R(qt)},{R(pr)},"<"&{pr}{r}),{T}))'
            # equal priority: first between fixture groups (by quota), then inside the group (half and half)
            Q = lambda op: f'SUMIFS({R(qt)},{R(pr)},{pr}{r},{GO},"{op}"&{H}!$G{r})'
            w[f"{ga}{r}"] = f'=IF({qt}{r}=0,0,ROUND({A}*{Q("<=")}/{T},0)-ROUND({A}*{Q("<")}/{T},0))'
            TG = f"SUMIFS({R(qt)},{R(pr)},{pr}{r},{g})"
            QG = f'SUMIFS({R(qt)},{R(pr)},{pr}{r},{g},{R(ky)},"<="&{ky}{r})'
            w[f"{al}{r}"] = (f'=IF({fx}{r}<>"",{fx}{r},IF({qt}{r}=0,0,'
                             f"ROUND({ga}{r}*{QG}/{TG},0)-ROUND({ga}{r}*({QG}-{qt}{r})/{TG},0)))")
        u = CL + 2
        w[f"{fx}{u}"] = f"=SUM({R(al)})"
        w[f"{fx}{u+1}"] = f"=SUM({R(qt)})+SUM({R(fx)})"
        w[f"{fx}{u+2}"] = (f"=MAX(0,{fx}{u}-{fx}5)+SUMPRODUCT(--({R(al)}>{CNT}))"
                           f"+SUMPRODUCT(--(SUMIF({KEY},{KEY},{R(al)})>{CAP}))")
        if own:
            wt = f"SCENARIOS!{L(c0)}{R_W}"
            w[f"{fx}{u+3}"] = f'=IF(OR({fx}{u}=0,{fx}{u+2}>0),0,IF({wt}="",1,MAX(0,N({wt}))))'
        elif k == 0:
            w[f"{fx}{u+3}"] = f"=IF({fx}{u}=0,0,MAX(0,N(PARTS!$F$7)))"
        else:                                    # part not on this machine type: same as balanced, skip
            w[f"{fx}{u+3}"] = f"=IF(OR({fx}{u}=0,{H}!$D{C0+k-1}=0),0,MAX(0,N(PARTS!$F$7)))"

# own scenario blocks
for s in range(NO):
    c0 = sb(s)
    p, f1, f2, g1, g2 = (L(c0 + k) for k in range(5))
    sc[f"{p}{R_NAME}"] = f"Scenario {s+1}"
    sc[f"{p}{R_MODE}"] = "SPLIT"
    style(sc, f"{p}{R_NAME}:{p}{R_W}", finb, YEL)
    sc[f"{p}{R_HD}"] = "Priority"
    for m, (fc, gc) in enumerate(((f1, g1), (f2, g2))):
        sc[f"{fc}{R_HD}"] = f'="Fixed "&{NAME[m]}'
        sc[f"{gc}{R_HD}"] = f'={NAME[m]}&" machines"'
        e = eb(s); H = f"Calc_H{m+1}"; S = f"Calc_S{m+1}"; fxc, alc = L(e), L(e + EW - 1)
        for i in range(NP):
            sc[f"{gc}{P0+i}"] = f'=IF($B{P0+i}="","",{S}!{alc}{C0+i})'
        u = CL + 2
        sc[f"{gc}{R_MA}"] = f"={S}!{fxc}5"
        sc[f"{gc}{R_FA}"] = f"={S}!{fxc}{u+1}"
        sc[f"{gc}{R_US}"] = f"={S}!{fxc}{u}"
        sc[f"{gc}{R_ID}"] = f"=IF({gc}{R_US}=0,0,MAX(0,{gc}{R_MA}-{gc}{R_US}))"
        sc[f"{gc}{R_ST}"] = f'=IF({gc}{R_US}=0,"-",IF({S}!{fxc}{u+2}>0,"CHECK","OK"))'
        rng = f"{gc}{P0}:{gc}{PL}"
        sc.conditional_formatting.add(rng, FormulaRule(formula=[
            f"OR(N({gc}{P0})>{H}!$D{C0},SUMIF({H}!$E${C0}:$E${CL},{H}!$E{C0},{S}!{alc}${C0}:{alc}${CL})>{H}!$F{C0})"],
            fill=red, font=redf))
        sc.conditional_formatting.add(f"{gc}{R_US}:{gc}{R_US}", FormulaRule(
            formula=[f"{gc}{R_US}>{gc}{R_MA}"], fill=red, font=redf))
        for txt, fl_, fo_ in (("CHECK", red, redf), ("OK", green, greenf)):
            sc.conditional_formatting.add(f"{gc}{R_ST}:{gc}{R_ST}", FormulaRule(
                formula=[f'{gc}{R_ST}="{txt}"'], fill=fl_, font=fo_))
    head(sc, f"{p}{R_HD}:{g2}{R_HD}")
    style(sc, f"{p}{P0}:{f2}{PL}", fin, YEL, fmt="0")
    style(sc, f"{g1}{P0}:{g2}{PL}", bold, GREEN, fmt=HIDE0)
    style(sc, f"{g1}{R_MA}:{g2}{R_ST}", bold, BLUE, fmt="0")
    whole(sc, f"{p}{P0}:{p}{PL}", lo="1", msg="Whole number, 1 or more")
    whole(sc, f"{f1}{P0}:{f2}{PL}")
    lst(sc, '"SPLIT,PRIORITY"', f"{p}{R_MODE}", "SPLIT or PRIORITY")
    d = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                       showErrorMessage=True, error="0 or more")
    sc.add_data_validation(d); d.add(f"{p}{R_W}")
    sc.column_dimensions[p].width = 13
    for c in (f1, f2, g1, g2): sc.column_dimensions[c].width = 11
    sc.column_dimensions[L(c0 + 5)].width = 3
for c, w in dict(A=5, B=36, C=11, D=11, E=11, F=11).items():
    sc.column_dimensions[c].width = w
sc.row_dimensions[R_HD].height = 45
sc.freeze_panes = f"{L(S0)}{P0}"

# ================================================================ Calc_N: holders per scenario
put(cn, "A1", "Working sheet - do not edit. Holders needed per scenario.", bold)
N0 = [5, 5 + NH + 3]                             # first holder row per type; weight row is one above
for m in (0, 1):
    put(cn, f"A{N0[m]-1}", "Weight", bold)
    for s in range(NS):
        c = L(2 + s); e = eb(s); S = f"Calc_S{m+1}"; al = L(e + EW - 1)
        cn[f"{c}{N0[m]-1}"] = f"={S}!{L(e)}{CL+5}"
        for j in range(NH):
            h = L(H0 + j)
            cn[f"{c}{N0[m]+j}"] = f"=SUMPRODUCT({S}!{al}${C0}:{al}${CL},Calc_H{m+1}!${h}${C0}:${h}${CL})"

# ================================================================ Calc_X1/2: exact max / min per holder
XB = NP + 3
xs = lambda j: 3 + j * XB
for m, w in enumerate(CX):
    H = f"Calc_H{m+1}"
    put(w, "A1", "Working sheet - do not edit. Highest and lowest need over every possible split.", bold)
    for j in range(NH):
        h, t = L(H0 + j), xs(j)
        put(w, f"A{t}", f"={H}!{h}5", bold)
        for side, (c, op) in enumerate(((2, ">"), (9, "<"))):
            od, no, hq, ct, gk, gc, mc = (L(c + k) for k in range(7))
            w[f"{mc}{t}"] = f"=SUMPRODUCT({hq}{t+1}:{hq}{t+NP},{mc}{t+1}:{mc}{t+NP})"
            HR = f"{H}!${h}${C0}:${h}${CL}"
            for i in range(NP):
                r = t + 1 + i
                w[f"{od}{r}"] = (f'=COUNTIF({HR},"{op}"&{H}!{h}{C0+i})+COUNTIF({H}!${h}${C0}:{h}{C0+i},{H}!{h}{C0+i})')
                w[f"{no}{r}"] = f"=MATCH({i+1},{od}${t+1}:{od}${t+NP},0)"
                for cc, src in ((hq, h), (ct, "D"), (gk, "E"), (gc, "F")):
                    w[f"{cc}{r}"] = f"=INDEX({H}!${src}${C0}:${src}${CL},{no}{r})"
                used = "0" if i == 0 else f"SUM({mc}${t+1}:{mc}{r-1})"
                ug = "0" if i == 0 else f"SUMIF({gk}${t+1}:{gk}{r-1},{gk}{r},{mc}${t+1}:{mc}{r-1})"
                w[f"{mc}{r}"] = f"=MAX(0,MIN({ct}{r},INT(MAX(0,N({MC[m]})))-{used},{gc}{r}-{ug}))"

# ================================================================ RESULTS
put(rs, "A1", "Results", title)
AR = AREA
checks = [
    f'=IF(Calc_In!B3=0,"Paste your table on PASTE, cell B1.",IF(Calc_In!C3=0,"Only one table found on PASTE.",IF(Calc_In!D3>0,"More than two tables on PASTE: only the first two are used.","")))',
    f'=IF(Calc_In!B3=0,"",IF(OR(N({MC[0]})=0,AND(Calc_In!C3>0,N({MC[1]})=0)),"Type the number of machines on PARTS (C5 and C6).",""))',
    f'=IF(MAX(Calc_In!E{RAW}:E{RE})>{NP},"More than {NP} different parts: the rest is not used.",'
    + "".join(f'IF(AND(Calc_In!C{RAW+(m+1)*NP-1}<>"",Calc_In!{a}4+{NP}<=Calc_In!{a}6,INDEX({AR},Calc_In!{a}4+{NP},{LAB}-1)<>""),"A table has more than {NP} parts: the rest is not used.",'
              for m, a in enumerate("BC"))
    + "".join(f'IF(AND(Calc_In!{a}3>0,INDEX({AR},Calc_In!{a}3+2,{LAB}+{NH+1})<>""),"A table has more than {NH} holders: the rest is not used.",' for a in "BC")
    + '""' + ")" * 5,
    '=IF(' + "+".join(
        f'SUMPRODUCT((Calc_In!C{RAW+m*NP}:C{RAW+(m+1)*NP-1}<>"")*(COUNTIF(Calc_In!C{RAW+m*NP}:C{RAW+(m+1)*NP-1},Calc_In!C{RAW+m*NP}:C{RAW+(m+1)*NP-1})>1))' for m in (0, 1))
    + '>0,"The same part is written twice in one table: only the first row is used.","")',
    '=IF(' + "+".join(
        f'IF(Calc_In!{a}3=0,0,SUMPRODUCT((INDEX({AR},Calc_In!{a}4,{LAB}):INDEX({AR},Calc_In!{a}4+{NP-1},{LAB}+{NH})<>"")'
        f'*(Calc_In!C{RAW+m*NP}:C{RAW+(m+1)*NP-1}<>"")*ISERROR(VALUE(INDEX({AR},Calc_In!{a}4,{LAB}):INDEX({AR},Calc_In!{a}4+{NP-1},{LAB}+{NH})&""))))'
        for m, a in enumerate("BC"))
    + '>0,"Some cells in your table are not numbers: they count as 0.","")',
    '=IF(' + "+".join(f'COUNTIF(SCENARIOS!{L(S0)}{R_ST}:{L(sb(NO-1)+4)}{R_ST},"CHECK")' for _ in (0,))
    + '>0,"A scenario on SCENARIOS has status CHECK: it is not in the average.","")',
]
for i, f in enumerate(checks):
    put(rs, f"A{2+i}", f, fred)
RT = [11, 11 + NH + 5]                           # first holder row per type
hd = ("Holder", "IN USE", "PO", "Estimated need (average)", "Missing now", "Missing after PO",
      "Highest in scenarios", "Missing after PO at highest", "Max possible", "Min all busy")
WR = [f"Calc_N!$B${n-1}:${L(1+NS)}${n-1}" for n in N0]
for m in (0, 1):
    t = RT[m]; H = f"Calc_H{m+1}"; W = WR[m]
    put(rs, f"A{t-2}", f'={NAME[m]}&": "&INT(N({MC[m]}))&" machines, average of "&COUNTIF({W.replace(L(1+NS), L(1+NO))},">0")&" own and "'
                       f'&COUNTIF({W.replace("$B$", f"${L(2+NO)}$")},">0")&" auto scenarios"', sub)
    for k, x in enumerate(hd): rs[f"{L(k+1)}{t-1}"] = x
    head(rs, f"A{t-1}:J{t-1}")
    rs.row_dimensions[t - 1].height = 45
    for j in range(NH):
        r, h, n = t + j, L(H0 + j), N0[m] + j
        need = f"Calc_N!$B{n}:${L(1+NS)}{n}"
        x = xs(j)
        for c, f in zip("ABCDEFGHIJ", (
                f"{H}!{h}5", f"{H}!{h}3", f"{H}!{h}4",
                f"IF(SUM({W})=0,0,ROUNDUP(ROUND(SUMPRODUCT({W},{need})/SUM({W}),6),0))",
                f"MAX(0,D{r}-B{r})", f"MAX(0,D{r}-B{r}-C{r})",
                f"SUMPRODUCT(MAX(({W}>0)*{need}))", f"MAX(0,G{r}-B{r}-C{r})",
                f"Calc_X{m+1}!H{x}", f"Calc_X{m+1}!O{x}")):
            rs[f"{c}{r}"] = f"={f}" if c == "A" else f'=IF($A{r}="","",{f})'
    z = t + NH
    put(rs, f"A{z}", "TOTAL", bold)
    for c in "BCDEFGHIJ": rs[f"{c}{z}"] = f"=SUM({c}{t}:{c}{z-1})"
    style(rs, f"A{t}:J{z-1}")
    style(rs, f"A{t}:A{z-1}", bold, align=LEFT)
    style(rs, f"D{t}:D{z-1}", bold, GREEN)
    style(rs, f"A{z}:J{z}", bold, BLUE)
    for c in "EFH":
        rs.conditional_formatting.add(f"{c}{t}:{c}{z}", FormulaRule(formula=[f"N({c}{t})>0"], fill=red, font=redf))
rs.column_dimensions["A"].width = 22
for c in "BCDEFGHIJ": rs.column_dimensions[c].width = 14

# ================================================================ HOLDERS and AUTO (views)
put(hs, "A1", "Holders needed in each scenario", title)
put(hs, "A2", "Red = more than IN USE + PO. Weight 0 = not in the average.")
put(au, "A1", "Auto scenarios: machines per part", title)
put(au, "A2", "Balanced = all parts share the machines by fixture count. 'X first' = X gets its machines first, the rest is balanced. Shared fixtures are split half and half.")
for m in (0, 1):
    H, S = f"Calc_H{m+1}", f"Calc_S{m+1}"
    t = 6 + m * (NH + 5)
    put(hs, f"A{t-2}", f"={NAME[m]}", sub)
    for c, x in zip("ABC", ("Holder", "IN USE + PO", "Estimated need")): hs[f"{c}{t-1}"] = x
    for s in range(NS):
        hs[f"{L(4+s)}{t-1}"] = f'={S}!{L(eb(s))}3&""'
    last = L(3 + NS)
    head(hs, f"A{t-1}:{last}{t-1}")
    hs.row_dimensions[t - 1].height = 45
    for j in range(NH):
        r = t + j
        hs[f"A{r}"] = f"={H}!{L(H0+j)}5"
        hs[f"B{r}"] = f'=IF($A{r}="","",{H}!{L(H0+j)}3+{H}!{L(H0+j)}4)'
        hs[f"C{r}"] = f"=RESULTS!D{RT[m]+j}"
        for s in range(NS):
            c = L(4 + s)
            hs[f"{c}{r}"] = f'=IF(OR($A{r}="",{S}!{L(eb(s))}${CL+2}=0,{c}${t-1}=""),"",Calc_N!{L(2+s)}{N0[m]+j})'
    style(hs, f"A{t}:{last}{t+NH-1}")
    style(hs, f"A{t}:A{t+NH-1}", bold, align=LEFT)
    style(hs, f"C{t}:C{t+NH-1}", bold, GREEN)
    put(hs, f"A{t+NH}", "Weight in the average", bold)
    for s in range(NS): hs[f"{L(4+s)}{t+NH}"] = f"=Calc_N!{L(2+s)}{N0[m]-1}"
    style(hs, f"A{t+NH}:{last}{t+NH}", bold, BLUE)
    hs.conditional_formatting.add(f"D{t}:{last}{t+NH-1}", FormulaRule(formula=[f"N(D{t})>N($B{t})"], fill=red, font=redf))

    t = 6 + m * (NP + 6)
    put(au, f"A{t-2}", f"={NAME[m]}", sub)
    for c, x in zip("ABC", ("Part", "Fixture group", "Fixtures")): au[f"{c}{t-1}"] = x
    last = L(3 + NA)
    for k in range(NA): au[f"{L(4+k)}{t-1}"] = f'={S}!{L(eb(NO+k))}3&""'
    head(au, f"A{t-1}:{last}{t-1}")
    au.row_dimensions[t - 1].height = 45
    for i in range(NP):
        r = t + i
        au[f"A{r}"], au[f"B{r}"], au[f"C{r}"] = f"=PARTS!B{P0+i}", f'=PARTS!{"CD"[m]}{P0+i}&""', f"=PARTS!{'EF'[m]}{P0+i}"
        for k in range(NA):
            c = L(4 + k)
            au[f"{c}{r}"] = f'=IF(OR($A{r}="",{c}${t-1}=""),"",{S}!{L(eb(NO+k)+EW-1)}{C0+i})'
    style(au, f"A{t}:{last}{t+NP-1}", fmt=HIDE0)
    style(au, f"A{t}:A{t+NP-1}", bold, align=LEFT)
    for d, x, src in ((0, "Machines used", CL + 2), (1, "Machines available", 5)):
        put(au, f"A{t+NP+d}", x, bold)
        for k in range(NA):
            c = L(4 + k)
            au[f"{c}{t+NP+d}"] = f'=IF({c}${t-1}="","",{S}!{L(eb(NO+k))}{src})'
        style(au, f"A{t+NP+d}:{last}{t+NP+d}", bold, BLUE)
for w, a, b, c in ((hs, 22, 12, 12), (au, 20, 12, 10)):
    for x, y in zip("ABC", (a, b, c)): w.column_dimensions[x].width = y
    for k in range(4, 4 + NS): w.column_dimensions[L(k)].width = 13
    w.freeze_panes = "D4"

for w in (ci, cn, *CH, *CS, *CX): w.sheet_state = "hidden"
for w, c in ((pa, "FFC000"), (pt, "FFC000"), (sc, "FFC000"), (rs, "70AD47"), (hs, "4472C4"), (au, "4472C4")):
    w.sheet_properties.tabColor = c
wb.active = 1
for w in wb.worksheets: w.sheet_view.tabSelected = w is pa
wb.calculation.fullCalcOnLoad = True
if __name__ == "__main__":
    out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "HOLDER_IHTIYAC.xlsx")
    wb.save(out)
    print("saved", out)

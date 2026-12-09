#!/usr/bin/env python3
"""Builds Catan-Map-Generator.xlsx (pure formulas, no macros).

Usage:  python build_workbook.py            -> writes ../Catan-Map-Generator.xlsx next to this script

Layout overview
  Catan Map      the hero sheet: board, controls, dice roller, audit, scoreboard
  Dice Analysis  chi-square test of 150 real dice rolls vs. fair 2d6
  Dice Rolls     the raw (anonymous) roll log
  Engine         300 shuffled candidate boards; the first one that passes the rules wins
"""
import json
import os
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "Catan-Map-Generator.xlsx")
N_CAND = 300

# ----------------------------------------------------------------- board geometry
ROWS = [3, 4, 5, 4, 3]            # hexes per row
OFF = [2, 1, 0, 1, 2]             # horizontal offset (in columns) per row
BASE = 5                          # first board column (E)
TOP = 6                           # first hex row
hexes = []                        # (row, idx, col, rowtop)
for r, n in enumerate(ROWS):
    for i in range(n):
        hexes.append((r, i, BASE + OFF[r] + 2 * i, TOP + 3 * r))
assert len(hexes) == 19

# doubled-width coordinates: x = 2*i + row offset, y = row.
# Two hexes touch when they are 2 apart in x on one row, or 1 apart in x on neighbouring rows.
axial = [(2 * i + OFF[r], r) for r, n in enumerate(ROWS) for i in range(n)]
pairs = []
for a in range(19):
    for b in range(a + 1, 19):
        dx = abs(axial[a][0] - axial[b][0]); dy = abs(axial[a][1] - axial[b][1])
        if (dy == 0 and dx == 2) or (dy == 1 and dx == 1):
            pairs.append((a, b))
assert len(pairs) == 42, len(pairs)

RES = ["Wood"] * 4 + ["Sheep"] * 4 + ["Grain"] * 4 + ["Brick"] * 3 + ["Ore"] * 3 + ["Desert"]
TOKENS = [2, 3, 3, 4, 4, 5, 5, 6, 6, 8, 8, 9, 9, 10, 10, 11, 11, 12]
HARBORS = ["3:1 Any"] * 4 + ["2:1 Wood", "2:1 Brick", "2:1 Sheep", "2:1 Grain", "2:1 Ore"]

COLORS = {  # fill, font
    "Wood": ("2E7D32", "FFFFFF"),
    "Sheep": ("A5D66B", "1B3A0F"),
    "Grain": ("F4C430", "4A3800"),
    "Brick": ("C0562F", "FFFFFF"),
    "Ore": ("78808C", "FFFFFF"),
    "Desert": ("E3CFA0", "5A4A28"),
}
INK = "1F2A37"
PAPER = "FBF7EE"
SEA = "1E5A7A"
SEA_LIGHT = "D6E9F2"

thin = Side(style="thin", color="FFFFFF")
thick = Side(style="medium", color="FFFFFF")
fill = lambda hexv: PatternFill("solid", start_color=hexv, end_color=hexv)

wb = Workbook()
ws = wb.active
ws.title = "Catan Map"
dr = wb.create_sheet("Dice Rolls")
da = wb.create_sheet("Dice Analysis")
en = wb.create_sheet("Engine")
wb.move_sheet("Dice Analysis", offset=-1)          # order: Map, Analysis, Rolls, Engine
ws.sheet_properties.tabColor = "2E7D32"
da.sheet_properties.tabColor = "F4C430"
dr.sheet_properties.tabColor = "F4C430"
en.sheet_properties.tabColor = "808080"

# ================================================================= Catan Map sheet
ws.sheet_view.showGridLines = False
ws.sheet_view.zoomScale = 100
for c in range(1, 40):
    ws.column_dimensions[L(c)].width = 5.6
ws.column_dimensions["A"].width = 2
ws.column_dimensions["R"].width = 36
for c in "STUV":
    ws.column_dimensions[c].width = 11
ws.column_dimensions["W"].width = 3

# sea background for the board area
for r in range(3, 24):
    for c in range(2, 17):
        ws.cell(r, c).fill = fill(SEA_LIGHT)
for r in range(1, 3):
    for c in range(2, 23):
        ws.cell(r, c).fill = fill(SEA)
ws.merge_cells("B1:V1")
ws["B1"] = "CATAN MAP GENERATOR  ·  in Excel"
ws["B1"].font = Font(name="Georgia", size=22, bold=True, color="FFFFFF")
ws["B1"].alignment = Alignment(vertical="center", indent=1)
ws.row_dimensions[1].height = 36
ws.merge_cells("B2:V2")
ws["B2"] = ("Press F9 to shuffle a brand new board   (Mac: Fn+F9 or Cmd+=  ·  Google Sheets: edit any cell "
            "or File > Settings > Calculation > On change and every minute)")
ws["B2"].font = Font(name="Calibri", size=11, italic=True, color="FFFFFF")
ws["B2"].alignment = Alignment(vertical="center", indent=1)
ws.row_dimensions[2].height = 20

# controls (right panel) --------------------------------------------------------
SEED = "$S$5"; R68 = "$S$6"; RSAME = "$S$7"


def hdr(cell, text):
    ws[cell] = text
    ws[cell].font = Font(bold=True, color="FFFFFF", size=12)
    row = ws[cell].row
    for c in range(18, 23):
        ws.cell(row, c).fill = fill(INK)
    ws[cell].alignment = Alignment(indent=1)


def label(cell, text, bold=False):
    ws[cell] = text
    ws[cell].font = Font(bold=bold, color=INK, size=11)
    ws[cell].alignment = Alignment(indent=1, vertical="center")


def inputcell(cell, val):
    ws[cell] = val
    ws[cell].fill = fill("FFF4C2")
    ws[cell].font = Font(bold=True, color="0B3C8C", size=11)
    ws[cell].alignment = Alignment(horizontal="center", vertical="center")
    ws[cell].border = Border(*(Side(style="thin", color="C9A400"),) * 4)


hdr("R4", "CONTROLS")
label("R5", "Board code (blank = random every F9)")
inputcell("S5", None)
label("R6", "No touching 6 & 8  (official rule)")
inputcell("S6", "Yes")
label("R7", "No touching equal numbers  (extra fair)")
inputcell("S7", "No")
dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False)
ws.add_data_validation(dv)
dv.add("S6"); dv.add("S7")
dv2 = DataValidation(type="whole", operator="between", formula1="1", formula2="999999", allow_blank=True,
                     errorTitle="Board code", error="Use a whole number 1-999999, or leave blank.")
ws.add_data_validation(dv2)
dv2.add("S5")
label("R8", "Board status")
label("R9", "Shuffles tried before a valid board")

# -------------------------------------------------------------- Engine sheet
en.sheet_view.showGridLines = True
en["A1"] = "ENGINE  -  you normally never need to look here."
en["A1"].font = Font(bold=True, size=14)
en["A2"] = (f"{N_CAND} complete boards are shuffled at once (one per row). Each row is tested against the rules on the Catan Map sheet; "
            "the first row that passes is the board you see. Rows are independent, so this is rejection sampling done with plain formulas.")
en["A3"] = "Lists: A = 19 land tiles, B = 18 number tokens, C = 9 harbours. Adjacent hex pairs (hex numbers 1-19, row by row) are in E:F."
for i, v in enumerate(RES):
    en.cell(6 + i, 1, v)
for i, v in enumerate(TOKENS):
    en.cell(6 + i, 2, v)
for i, v in enumerate(HARBORS):
    en.cell(6 + i, 3, v)
en["A5"] = "Tiles"; en["B5"] = "Tokens"; en["C5"] = "Harbours"; en["E5"] = "Hex A"; en["F5"] = "Hex B"
for i, (a, b) in enumerate(pairs):
    en.cell(6 + i, 5, a + 1); en.cell(6 + i, 6, b + 1)
for c in "ABCEF":
    en[f"{c}5"].font = Font(bold=True)

RES_LIST = "Engine!$A$6:$A$24"
TOK_LIST = "Engine!$B$6:$B$23"
HAR_LIST = "Engine!$C$6:$C$14"

# candidate table geometry
R0 = 60                      # first candidate row
R1 = R0 + N_CAND - 1
c_rk = 2                     # res keys   (19) B..T
c_rs = c_rk + 19             # resources  (19)
c_tk = c_rs + 19             # token keys (18)
c_nm = c_tk + 18             # numbers    (19)
c_bad = c_nm + 19            # red-neighbour count
c_same = c_bad + 1           # equal-neighbour count
c_ok = c_same + 1
heads = (["Cand."] + [f"resKey{p+1}" for p in range(19)] + [f"res{p+1}" for p in range(19)]
         + [f"tokKey{p+1}" for p in range(18)] + [f"num{p+1}" for p in range(19)]
         + ["red pairs", "equal pairs", "OK"])
for j, h in enumerate(heads):
    cell = en.cell(R0 - 1, 1 + j, h)
    cell.font = Font(bold=True, size=9)

SEEDREF = f"'Catan Map'!{SEED}"
R68REF = f"'Catan Map'!{R68}"
RSAMEREF = f"'Catan Map'!{RSAME}"


def rnd(r, c, salt):
    return (f'IF({SEEDREF}="",RAND(),MOD(SIN({SEEDREF}*7.31+{salt}+{r}*12.9898+{c}*78.233)*43758.5453,1))')


for k in range(N_CAND):
    r = R0 + k
    en.cell(r, 1, k + 1)
    for p in range(19):
        c = c_rk + p
        en.cell(r, c, "=" + rnd(r, c, 0))
        en.cell(r, c_rs + p, f"=INDEX({RES_LIST},RANK({L(c)}{r},${L(c_rk)}{r}:${L(c_rk+18)}{r}))")
    for t in range(18):
        c = c_tk + t
        en.cell(r, c, "=" + rnd(r, c, 5000))
    tkr = f"${L(c_tk)}{r}:${L(c_tk+17)}{r}"
    for p in range(19):
        resc = f"{L(c_rs+p)}{r}"
        cnt = f"COUNTIF(${L(c_rs)}{r}:{resc},\"<>Desert\")"
        en.cell(r, c_nm + p,
                f'=IF({resc}="Desert",0,INDEX({TOK_LIST},RANK(INDEX({tkr},{cnt}),{tkr})))')
    num = lambda p: f"{L(c_nm+p)}{r}"
    red = "+".join(f"(({num(a)}=6)+({num(a)}=8))*(({num(b)}=6)+({num(b)}=8))" for a, b in pairs)
    same = "+".join(f"({num(a)}={num(b)})*({num(a)}>0)" for a, b in pairs)
    en.cell(r, c_bad, "=" + red)
    en.cell(r, c_same, "=" + same)
    en.cell(r, c_ok, f'=IF(AND(OR({R68REF}="No",{L(c_bad)}{r}=0),OR({RSAMEREF}="No",{L(c_same)}{r}=0)),1,0)')

OKRNG = f"${L(c_ok)}${R0}:${L(c_ok)}${R1}"
en["H5"] = "Valid candidates"; en["H5"].font = Font(bold=True)
en["I5"] = f"=SUM({OKRNG})"
en["H6"] = "Chosen row #"; en["H6"].font = Font(bold=True)
en["I6"] = f"=IFERROR(MATCH(1,{OKRNG},0),1)"
en["H7"] = "Found a valid one?"; en["H7"].font = Font(bold=True)
en["I7"] = f"=IF(ISNUMBER(MATCH(1,{OKRNG},0)),1,0)"
SEL = "Engine!$I$6"

# harbour shuffle (9 keys) - rows 30..38 area
en["H10"] = "Harbour shuffle"; en["H10"].font = Font(bold=True)
for h in range(9):
    en.cell(11 + h, 8, "=" + rnd(11 + h, 8, 9000))
    en.cell(11 + h, 9, f"=INDEX({HAR_LIST},RANK(H{11+h},$H$11:$H$19))")
for c in range(1, 120):
    en.column_dimensions[L(c)].width = 9

# -------------------------------------------------------------- the board itself
RES_CELLS = {}
NUM_CELLS = {}
for p, (r, i, col, rt) in enumerate(hexes):
    nm = f"INDEX(Engine!${L(c_nm)}${R0}:${L(c_nm+18)}${R1},{SEL},{p+1})"
    rs = f"INDEX(Engine!${L(c_rs)}${R0}:${L(c_rs+18)}${R1},{SEL},{p+1})"
    # name row
    ws.merge_cells(start_row=rt, start_column=col, end_row=rt, end_column=col + 1)
    ws.merge_cells(start_row=rt + 1, start_column=col, end_row=rt + 1, end_column=col + 1)
    ws.merge_cells(start_row=rt + 2, start_column=col, end_row=rt + 2, end_column=col + 1)
    a = ws.cell(rt, col); b = ws.cell(rt + 1, col); c = ws.cell(rt + 2, col)
    a.value = "=" + rs
    b.value = f'=IF({a.coordinate}="Desert","",{nm})'
    c.value = f'=IF({b.coordinate}="","",REPT("●",6-ABS(7-{b.coordinate})))'
    a.font = Font(bold=True, size=10, color=INK)
    b.font = Font(bold=True, size=16, name="Georgia", color=INK)
    c.font = Font(size=7, color=INK)
    for x in (a, b, c):
        x.alignment = Alignment(horizontal="center", vertical="center")
    b.fill = fill("FFF9E6")
    # white outlines
    for rr in range(rt, rt + 3):
        for cc in range(col, col + 2):
            ws.cell(rr, cc).border = Border(
                left=thick if cc == col else None, right=thick if cc == col + 1 else None,
                top=thick if rr == rt else None, bottom=thick if rr == rt + 2 else None)
    RES_CELLS[p] = a.coordinate
    NUM_CELLS[p] = b.coordinate
    rng_all = f"{L(col)}{rt}:{L(col+1)}{rt+2}"
    rng_top = f"{L(col)}{rt}:{L(col+1)}{rt}"
    rng_bot = f"{L(col)}{rt+2}:{L(col+1)}{rt+2}"
    rng_mid = f"{L(col)}{rt+1}:{L(col+1)}{rt+1}"
    for name, (bg, fg) in COLORS.items():
        f = FormulaRule(formula=[f'${L(col)}${rt}="{name}"'], fill=fill(bg), font=Font(color=fg, bold=True))
        ws.conditional_formatting.add(rng_top, f)
        ws.conditional_formatting.add(rng_bot, FormulaRule(formula=[f'${L(col)}${rt}="{name}"'], fill=fill(bg),
                                                           font=Font(color=fg)))
    ws.conditional_formatting.add(rng_mid, FormulaRule(formula=[f'${L(col)}${rt}="Desert"'], fill=fill(COLORS["Desert"][0])))
    ws.conditional_formatting.add(rng_mid, FormulaRule(formula=[f'OR(${L(col)}${rt+1}=6,${L(col)}${rt+1}=8)'],
                                                       font=Font(color="C62828", bold=True)))
for r in range(4, 25):
    ws.row_dimensions[r].height = 24
for r in range(25, 41):
    ws.row_dimensions[r].height = 16

# harbours ---------------------------------------------------------------
# (kind, hex-row, hex-index-or-col)  positions around the coast
slots = [("T", 0, 0), ("T", 0, 2), ("R", 1, 3), ("R", 2, 4), ("R", 3, 3),
         ("B", 4, 2), ("B", 4, 0), ("L", 3, 0), ("L", 1, 0)]
for h, (kind, hr, hi) in enumerate(slots):
    val = f"=Engine!$I${11+h}"
    n = ROWS[hr]
    if kind == "T":
        col = BASE + OFF[0] + 2 * hi; r1 = TOP - 2
    elif kind == "B":
        col = BASE + OFF[4] + 2 * hi; r1 = TOP + 15
    elif kind == "L":
        col = BASE + OFF[hr] - 2; r1 = TOP + 3 * hr + 1
    else:
        col = BASE + OFF[hr] + 2 * n; r1 = TOP + 3 * hr + 1
    ws.merge_cells(start_row=r1, start_column=col, end_row=r1, end_column=col + 1)
    ws.merge_cells(start_row=r1 + 1, start_column=col, end_row=r1 + 1, end_column=col + 1)
    t = ws.cell(r1, col); u = ws.cell(r1 + 1, col)
    t.value = '="⚓ "&LEFT(' + val[1:] + ',3)'
    u.value = '=MID(' + val[1:] + ',5,10)'
    t.font = Font(bold=True, size=10, color="FFFFFF"); u.font = Font(bold=True, size=9, color="FFFFFF")
    for x in (t, u):
        x.alignment = Alignment(horizontal="center", vertical="center")
        x.fill = fill(SEA)
    rng = f"{L(col)}{r1}:{L(col+1)}{r1+1}"
    for name, (bg, fg) in COLORS.items():
        if name == "Desert":
            continue
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("{name}",${L(col)}${r1+1}))'],
                                                       fill=fill(bg), font=Font(color=fg, bold=True)))
    for rr in (r1, r1 + 1):
        for cc in (col, col + 1):
            ws.cell(rr, cc).border = Border(left=thick if cc == col else None, right=thick if cc == col + 1 else None,
                                            top=thick if rr == r1 else None, bottom=thick if rr == r1 + 1 else None)

# status & audit ---------------------------------------------------------------
ws["S8"] = f'=IF(Engine!$I$7=1,"VALID","RE-ROLL")'
ws["S8"].font = Font(bold=True, size=11)
ws["S8"].alignment = Alignment(horizontal="center")
ws["S9"] = "=Engine!$I$6"
ws["S9"].alignment = Alignment(horizontal="center")
ws.conditional_formatting.add("S8", FormulaRule(formula=['$S$8="VALID"'], fill=fill("C8E6C9"), font=Font(color="1B5E20", bold=True)))
ws.conditional_formatting.add("S8", FormulaRule(formula=['$S$8<>"VALID"'], fill=fill("FFCDD2"), font=Font(color="B71C1C", bold=True)))
label("R10", f"Valid boards in the {N_CAND} shuffled")
ws["S10"] = "=Engine!$I$5"; ws["S10"].alignment = Alignment(horizontal="center")

hdr("R12", "DICE ROLLER  (2 real dice)")
label("R13", "Die 1  /  Die 2  /  Total")
ws["S13"] = "=RANDBETWEEN(1,6)"; ws["T13"] = "=RANDBETWEEN(1,6)"; ws["U13"] = "=S13+T13"
for c in ("S13", "T13", "U13"):
    ws[c].font = Font(bold=True, size=14, color=INK)
    ws[c].alignment = Alignment(horizontal="center", vertical="center")
    ws[c].fill = fill("FFFFFF")
    ws[c].border = Border(*(Side(style="thin", color="B0A98F"),) * 4)
ws["U13"].font = Font(bold=True, size=16, color="C62828")
ws.conditional_formatting.add("U13", FormulaRule(formula=["$U$13=7"], fill=fill("FFCDD2")))
label("R14", "F9 rerolls the dice too. A 7 flashes red.")
ws["R14"].font = Font(italic=True, size=9, color="6B7280")

hdr("R16", "BOARD AUDIT")
audit_rows = [("Wood", 4), ("Sheep", 4), ("Grain", 4), ("Brick", 3), ("Ore", 3), ("Desert", 1)]
ws["S16"] = "Found"; ws["T16"] = "Expected"; ws["U16"] = "OK?"
for c in ("S16", "T16", "U16"):
    ws[c].font = Font(bold=True, color="FFFFFF"); ws[c].alignment = Alignment(horizontal="center")
resrng = ",".join(RES_CELLS[p] for p in range(19))
for k, (name, n) in enumerate(audit_rows):
    r = 17 + k
    label(f"R{r}", name)
    ws[f"S{r}"] = "=" + "+".join(f'({RES_CELLS[p]}="{name}")' for p in range(19))
    ws[f"T{r}"] = n
    ws[f"U{r}"] = f'=IF(S{r}=T{r},"✔","✘")'
    for c in "STU":
        ws[f"{c}{r}"].alignment = Alignment(horizontal="center")
    ws[f"R{r}"].fill = fill(COLORS[name][0]); ws[f"R{r}"].font = Font(bold=True, color=COLORS[name][1]); ws[f"R{r}"].alignment = Alignment(indent=1)
label("R23", "Number tokens placed (expect 18)")
ws["S23"] = "=" + "+".join(f"(N({NUM_CELLS[p]})>0)" for p in range(19)); ws["T23"] = 18
ws["U23"] = '=IF(S23=T23,"✔","✘")'
label("R24", "Red (6/8) tiles touching each other")
red = "+".join(f"(({NUM_CELLS[a]}=6)+({NUM_CELLS[a]}=8))*(({NUM_CELLS[b]}=6)+({NUM_CELLS[b]}=8))" for a, b in pairs)
ws["S24"] = "=" + red; ws["T24"] = 0
ws["U24"] = f'=IF({R68}="No","-",IF(S24=T24,"✔","✘"))'
for r in (23, 24):
    for c in "STU":
        ws[f"{c}{r}"].alignment = Alignment(horizontal="center")

hdr("R26", "SCOREBOARD")
for j, c in enumerate("STUV"):
    ws[f"{c}26"] = f"Player {j+1}"
    ws[f"{c}26"].font = Font(bold=True, color="FFFFFF"); ws[f"{c}26"].alignment = Alignment(horizontal="center")
rows_sb = ["Settlements", "Cities", "Longest road (1 = yes)", "Largest army (1 = yes)", "VP cards",
           "TOTAL VICTORY POINTS", None, "Wood", "Brick", "Sheep", "Grain", "Ore"]
for k, nm in enumerate(rows_sb):
    r = 27 + k
    if nm is None:
        continue
    label(f"R{r}", nm, bold=(nm.startswith("TOTAL")))
    for c in "STUV":
        if nm.startswith("TOTAL"):
            ws[f"{c}{r}"] = f"={c}27+2*{c}28+2*{c}29+2*{c}30+{c}31"
            ws[f"{c}{r}"].font = Font(bold=True, size=13, color="C62828")
            ws[f"{c}{r}"].alignment = Alignment(horizontal="center")
            ws[f"{c}{r}"].fill = fill("FFF4C2")
        else:
            inputcell(f"{c}{r}", 0)
for nm, r in zip(["Wood", "Brick", "Sheep", "Grain", "Ore"], range(34, 39)):
    ws[f"R{r}"].fill = fill(COLORS[nm][0]); ws[f"R{r}"].font = Font(bold=True, color=COLORS[nm][1])
    ws[f"R{r}"].alignment = Alignment(indent=1)
sc = DataValidation(type="whole", operator="between", formula1="0", formula2="20", allow_blank=True)
ws.add_data_validation(sc)
sc.add("S27:V31"); sc.add("S34:V38")
ws["S26"].fill = fill(INK)
ws.conditional_formatting.add("S32:V32", FormulaRule(formula=["S32>=10"], fill=fill("C8E6C9")))

notes = ["HOW IT WORKS", "300 whole boards are shuffled at once on the Engine tab;",
         "the first one that obeys your rules is the board you see.",
         "Type a board code (1-999999) to freeze a board and share it.",
         "Yellow cells are yours to edit. Everything else is a formula.", None,
         "Tiles: 4 Wood, 4 Sheep, 4 Grain, 3 Brick, 3 Ore, 1 Desert",
         "Tokens: 2, 12 once; 3,4,5,6,8,9,10,11 twice each (18 total)",
         "Harbours: four 3:1 and one 2:1 for each resource", None,
         "Dice: the roller uses two real dice (2d6).", "See the Dice Analysis tab for why that matters."]
for k, t in enumerate(notes):
    if t is None:
        continue
    ws.cell(25 + k, 2, t)
    ws.cell(25 + k, 2).font = Font(bold=(k == 0), size=10 if k == 0 else 9, color=INK if k == 0 else "4B5563")

ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 1
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_area = "A1:W40"

# ================================================================= Dice Rolls
rolls = json.load(open(os.path.join(HERE, "data", "dice_rolls.json")))
dr.sheet_view.showGridLines = False
for j, h in enumerate(["Roll #", "Die A", "Die B", "Sum"]):
    c = dr.cell(1, 1 + j, h)
    c.font = Font(bold=True, color="FFFFFF"); c.fill = fill(INK); c.alignment = Alignment(horizontal="center")
for k, (a, b) in enumerate(rolls):
    dr.cell(2 + k, 1, k + 1); dr.cell(2 + k, 2, a); dr.cell(2 + k, 3, b)
    dr.cell(2 + k, 4, f"=B{2+k}+C{2+k}")
    for j in range(1, 5):
        dr.cell(2 + k, j).alignment = Alignment(horizontal="center")
for c in "ABCD":
    dr.column_dimensions[c].width = 10
dr["F1"] = "Real dice, thrown by hand. Add your own rolls underneath: the Dice Analysis tab picks up rows 2-501."
dr["F1"].font = Font(italic=True, color="6B7280")
dr.freeze_panes = "A2"
NMAX = 501

# ================================================================= Dice Analysis
da.sheet_view.showGridLines = False
da.column_dimensions["A"].width = 2
for c, w in zip("BCDEFGHIJKLMNO", [8, 9, 11, 11, 11, 12, 10, 13, 14, 13, 9, 3, 8, 9]):
    da.column_dimensions[c].width = w
da.merge_cells("B1:P1")
da["B1"] = "DO MY CATAN DICE BEHAVE?  ·  a small chi-square check"
da["B1"].font = Font(name="Georgia", size=18, bold=True, color="FFFFFF")
for c in range(2, 17):
    da.cell(1, c).fill = fill(SEA)
da.row_dimensions[1].height = 30
da["B2"] = "Rolls analysed"; da["E2"] = f"=COUNT('Dice Rolls'!D2:D{NMAX})"
da["B2"].font = Font(bold=True); da["E2"].font = Font(bold=True, size=12)
heads = ["Sum", "Ways (of 36)", "Probability", "Observed", "Expected", "Standard deviation", "Z-score",
         "Chi-square term", "Expected if flat 2-12", "Chi-square term (flat)"]
for j, h in enumerate(heads):
    c = da.cell(4, 2 + j, h)
    c.font = Font(bold=True, color="FFFFFF"); c.fill = fill(INK)
    c.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")
da.row_dimensions[4].height = 44
N = "$E$2"
for k, sm in enumerate(range(2, 13)):
    r = 5 + k
    da.cell(r, 2, sm); da.cell(r, 3, 6 - abs(7 - sm))
    da.cell(r, 4, f"=C{r}/36")
    da.cell(r, 5, f"=COUNTIF('Dice Rolls'!$D$2:$D${NMAX},B{r})")
    da.cell(r, 6, f"={N}*D{r}")
    da.cell(r, 7, f"=SQRT({N}*D{r}*(1-D{r}))")
    da.cell(r, 8, f"=(E{r}-F{r})/G{r}")
    da.cell(r, 9, f"=(E{r}-F{r})^2/F{r}")
    da.cell(r, 10, f"={N}/11")
    da.cell(r, 11, f"=(E{r}-J{r})^2/J{r}")
    for j in range(2, 12):
        da.cell(r, j).alignment = Alignment(horizontal="center")
    for j, fmt in ((4, "0.0%"), (6, "0.0"), (7, "0.00"), (8, "+0.00;-0.00;0.00"), (9, "0.00"), (10, "0.0"), (11, "0.00")):
        da.cell(r, j).number_format = fmt
r = 16
da.cell(r, 2, "Total")
for j, fmt in ((3, "0"), (4, "0%"), (5, "0"), (6, "0"), (9, "0.00"), (10, "0"), (11, "0.00")):
    col = L(j)
    da.cell(r, j, f"=SUM({col}5:{col}15)"); da.cell(r, j).number_format = fmt
for j in range(2, 12):
    da.cell(r, j).font = Font(bold=True); da.cell(r, j).alignment = Alignment(horizontal="center")
for rr, lab, chi in ((18, "Chi-square test vs fair 2d6", "I16"), (19, "Chi-square test vs flat 2-12", "K16")):
    da.cell(rr, 2, lab).font = Font(bold=True)
    da.cell(rr, 7, "chi-square"); da.cell(rr, 8, f"={chi}")
    da.cell(rr, 9, "df"); da.cell(rr, 10, 10)
    da.cell(rr, 11, "p-value")
    da.cell(rr, 12, f"=_xlfn.CHISQ.DIST.RT(H{rr},J{rr})")
    da.cell(rr, 8).number_format = "0.00"; da.cell(rr, 12).number_format = "0.000"
    da.cell(rr, 8).font = Font(bold=True); da.cell(rr, 12).font = Font(bold=True, size=12)
da["B20"] = "Largest Z-score (absolute)"; da["H20"] = "=MAX(MAX(H5:H15),-MIN(H5:H15))"; da["H20"].number_format = "0.00"
da["B22"] = "Reading it"
da["B22"].font = Font(bold=True, size=12)
da["B23"] = '=IF(L18>0.05,"vs fair 2d6: p > 0.05 - nothing suspicious. These dice are consistent with fair.","vs fair 2d6: p <= 0.05 - these dice look odd (or the log has typos).")'
da["B24"] = '=IF(L19<0.05,"vs flat 2-12: p < 0.05 - a single RANDBETWEEN(1,12) does NOT behave like two dice.","vs flat 2-12: p >= 0.05 - not enough data to tell the two apart.")'
da["B25"] = "Z-score: how many standard deviations a count sits from what fair dice predict. Beyond +/-2 is unusual, beyond +/-3 is rare."
da["B26"] = "df (degrees of freedom) = categories minus 1 (11 sums - 1 = 10). p-value: how often fair dice would look at least this lopsided by pure luck. Small (under 0.05) = suspicious."
for c in ("B25", "B26"):
    da[c].font = Font(italic=True, color="6B7280")

# single-die faces
da["N4"] = "Face"; da["O4"] = "Die A"; da["P4"] = "Die B"
for c in ("N4", "O4", "P4"):
    da[c].font = Font(bold=True, color="FFFFFF"); da[c].fill = fill(INK); da[c].alignment = Alignment(horizontal="center")
da.column_dimensions["P"].width = 9
for f in range(1, 7):
    r = 4 + f
    da.cell(r, 14, f)
    da.cell(r, 15, f"=COUNTIF('Dice Rolls'!$B$2:$B${NMAX},N{r})")
    da.cell(r, 16, f"=COUNTIF('Dice Rolls'!$C$2:$C${NMAX},N{r})")
    for j in (14, 15, 16):
        da.cell(r, j).alignment = Alignment(horizontal="center")
da["N11"] = "p-value"
da["O11"] = f"=_xlfn.CHISQ.DIST.RT(SUMPRODUCT((O5:O10-{N}/6)^2/({N}/6)),5)"
da["P11"] = f"=_xlfn.CHISQ.DIST.RT(SUMPRODUCT((P5:P10-{N}/6)^2/({N}/6)),5)"
for c in ("O11", "P11"):
    da[c].number_format = "0.000"; da[c].alignment = Alignment(horizontal="center")
da["N12"] = "(each die vs fair 1-6)"; da["N12"].font = Font(italic=True, size=9, color="6B7280")

ch = BarChart()
ch.type = "col"; ch.title = "Observed vs expected (fair 2d6)"
ch.y_axis.title = "Rolls"; ch.x_axis.title = "Sum of two dice"
ch.add_data(Reference(da, min_col=5, min_row=4, max_row=15), titles_from_data=True)
ch.add_data(Reference(da, min_col=6, min_row=4, max_row=15), titles_from_data=True)
ch.set_categories(Reference(da, min_col=2, min_row=5, max_row=15))
ch.height = 8; ch.width = 18
da.add_chart(ch, "B28")

da.page_setup.orientation = "landscape"
da.page_setup.fitToWidth = 1
da.page_setup.fitToHeight = 1
da.sheet_properties.pageSetUpPr = __import__("openpyxl").worksheet.properties.PageSetupProperties(fitToPage=True)
wb.calculation.fullCalcOnLoad = True
wb.active = 0
if os.environ.get("PREVIEW_SHEET"):            # used only to render README screenshots
    wb.move_sheet(os.environ["PREVIEW_SHEET"], offset=-wb.sheetnames.index(os.environ["PREVIEW_SHEET"]))
    OUT = os.environ["PREVIEW_OUT"]
wb.save(OUT)
print("wrote", OUT)

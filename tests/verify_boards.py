#!/usr/bin/env python3
"""Recalculate the workbook in LibreOffice under several settings and validate every board independently.
Needs: openpyxl, LibreOffice (`soffice` on PATH).   Usage: python tests/verify_boards.py [runs-per-setting]"""
import collections, os, shutil, subprocess, sys, tempfile
from openpyxl import load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(ROOT, "Catan-Map-Generator.xlsx")
ROWS = [3, 4, 5, 4, 3]; OFF = [2, 1, 0, 1, 2]; BASE = 5; TOP = 6
HEX = [(r, i) for r, n in enumerate(ROWS) for i in range(n)]
POS = [(2 * i + OFF[r], r) for r, i in HEX]
PAIRS = [(a, b) for a in range(19) for b in range(a + 1, 19)
         if (abs(POS[a][1] - POS[b][1]) == 0 and abs(POS[a][0] - POS[b][0]) == 2)
         or (abs(POS[a][1] - POS[b][1]) == 1 and abs(POS[a][0] - POS[b][0]) == 1)]
TILES = collections.Counter({"Wood": 4, "Sheep": 4, "Grain": 4, "Brick": 3, "Ore": 3, "Desert": 1})
TOKENS = collections.Counter([2, 3, 3, 4, 4, 5, 5, 6, 6, 8, 8, 9, 9, 10, 10, 11, 11, 12])


def recalc(seed, r68, rsame, tmp):
    wb = load_workbook(XLSX)
    ws = wb["Catan Map"]
    ws["S5"], ws["S6"], ws["S7"] = seed, r68, rsame
    src = os.path.join(tmp, "in.xlsx"); wb.save(src)
    out = os.path.join(tmp, "out"); os.makedirs(out, exist_ok=True)
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", out, src],
                   check=True, capture_output=True)
    return load_workbook(os.path.join(out, "in.xlsx"), data_only=True)


def board(wb):
    ws = wb["Catan Map"]; res = []; num = []
    for (r, i) in HEX:
        col = BASE + OFF[r] + 2 * i; rt = TOP + 3 * r
        res.append(ws.cell(rt, col).value); v = ws.cell(rt + 1, col).value
        num.append(v if isinstance(v, (int, float)) else 0)
    harb = [wb["Engine"].cell(11 + h, 9).value for h in range(9)]
    return res, num, harb, ws


def check(wb, r68, rsame):
    res, num, harb, ws = board(wb)
    errs = []
    if collections.Counter(res) != TILES: errs.append(f"tiles {collections.Counter(res)}")
    toks = collections.Counter(n for n in num if n)
    if toks != TOKENS: errs.append(f"tokens {toks}")
    d = res.index("Desert")
    if num[d] != 0: errs.append("desert has a token")
    if r68 == "Yes" and wb["Engine"]["I7"].value == 1:
        for a, b in PAIRS:
            if num[a] in (6, 8) and num[b] in (6, 8): errs.append(f"red neighbours {a},{b}")
    if rsame == "Yes" and wb["Engine"]["I7"].value == 1:
        for a, b in PAIRS:
            if num[a] and num[a] == num[b]: errs.append(f"equal neighbours {a},{b}")
    if collections.Counter(harb) != collections.Counter(["3:1 Any"] * 4 + ["2:1 Wood", "2:1 Brick", "2:1 Sheep", "2:1 Grain", "2:1 Ore"]):
        errs.append(f"harbours {harb}")
    for c in range(1, 40):
        for r in range(1, 60):
            v = ws.cell(r, c).value
            if isinstance(v, str) and (v.startswith("#") or v.startswith("Err:")): errs.append(f"cell error {ws.cell(r,c).coordinate} {v}")
    return errs, wb["Engine"]["I5"].value, wb["Engine"]["I7"].value, ws["S8"].value, (res, num, harb)


def main():
    runs = int(sys.argv[1]) if len(sys.argv) > 1 else 3
    tmp = tempfile.mkdtemp(); bad = 0; seen = set()
    for r68, rsame in (("Yes", "No"), ("No", "No"), ("Yes", "Yes")):
        for k in range(runs):
            wb = recalc(None, r68, rsame, tmp)
            errs, nvalid, found, status, b = check(wb, r68, rsame)
            seen.add(str(b))
            print(f"6/8={r68:3} equal={rsame:3} run {k}: valid candidates={nvalid:3} found={found} status={status} errors={errs or 'none'}")
            bad += bool(errs)
    # seed determinism
    a = str(board(recalc(12345, "Yes", "No", tmp))[:3]); b = str(board(recalc(12345, "Yes", "No", tmp))[:3])
    c = str(board(recalc(54321, "Yes", "No", tmp))[:3])
    print("seed 12345 twice identical:", a == b, "| different seed differs:", a != c)
    print("distinct boards seen:", len(seen), "| failures:", bad + (a != b) + (a == c))
    shutil.rmtree(tmp)
    sys.exit(1 if bad or a != b or a == c else 0)

main()

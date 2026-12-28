"""The same quantity must show the same value on every sheet. Works on any calculated copy of the workbook.
Usage: python3 tests/check_agree.py <workbook.xlsx with stored values>
"""
import sys, datetime as dt
import openpyxl

wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
bad, n = [], 0
num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)
blank = lambda x: None if x in ("", "n/a", "#N/A") else x


def same(what, a, b, rel=1e-9, abs_=1e-9):
    global n; n += 1; a, b = blank(a), blank(b)
    if not (abs(a - b) <= max(abs_, rel * max(abs(a), abs(b))) if num(a) and num(b) else a == b): bad.append((what, a, b))


def keyed(sheet, key):                                                         # table below a row of field keys
    ws = wb[sheet]; top = next(r for r in range(1, 70) if key in [ws.cell(r, c).value for c in range(1, 4)]); K = [c.value for c in ws[top]]; k0 = K.index(key)
    out = {}
    for r in ws.iter_rows(min_row=top + 1, max_row=top + 15, values_only=True):
        if isinstance(r[k0], str) and r[k0].startswith("XX-"): out[r[k0]] = dict(zip(K, r))
    return out


def plain(sheet, title, off=1, rows=15):                                       # table below a row of headings; values by column number
    ws = wb[sheet]; top = title if isinstance(title, int) else next(c.row for c in ws["A"] if c.value == title)
    return {r[0]: r for r in ws.iter_rows(min_row=top + off, max_row=top + off + rows - 1, values_only=True) if isinstance(r[0], str) and r[0].startswith("XX-")}


W, C = keyed("Wells", "WELL"), keyed("Calibration", "WELL"); water = [w for w in W if "WATER" in W[w]["TYPE"]]; gas = [w for w in W if w not in water]
O, S, E, F, D = keyed("Operating_Limits", "OL_WELL"), keyed("Stimulation", "SM_WELL"), keyed("Early_Warning", "EW_WELL"), keyed("Friction_Match", "FM_WELL"), keyed("Date_Check", "DC_WELL")
Y, wi, cp, sa = plain("Well_Summary", 4), wb["What_If"], wb["Comparison"], wb["SRIT_Analysis"]
I1 = plain("What_If", 9); inp = next(c.row for c in wi["A"] if str(c.value).startswith("Test size")); I2 = plain("What_If", inp, 2)
P1 = plain("Comparison", 12); fit = plain("Comparison", next(c.row for c in cp["A"] if str(c.value).startswith("Limit for"))); A1 = plain("SRIT_Analysis", 26)
st = wb["Stimulation"]; top = next(c.row for c in st["A"] if c.value == "Well"); RH = [c.value for c in st[top]]; rank = {w: dict(zip(RH[:15], r)) for w, r in plain("Stimulation", top).items()}
cases = [wi.cell(9, c).value for c in range(4, 9)]
# ---------------------------------------------------------------- test point, limits and rates of every well
for w in W:
    c, o, y = C[w], O[w], Y[w]
    for k in ("PRES",): same(f"{w} {k}", W[w][k], c[k])
    same(f"{w} type", W[w]["TYPE"], c["TYPE"]); same(f"{w} type, summary", W[w]["TYPE"], y[2]); same(f"{w} system", W[w]["SYSTEM"], y[1]); same(f"{w} approved", W[w]["APPROVED"], y[3])
    same(f"{w} test rate, summary", c["TEST_RATE"], y[4]); same(f"{w} test rate, limits", c["TEST_RATE"], o["OL_Q"]); same(f"{w} test IWHP, summary", c["TEST_WHP"], y[5]); same(f"{w} test IWHP, limits", c["TEST_WHP"], o["OL_H"])
    same(f"{w} PI status", c["PI_STATE"], y[18])
    a, b = (cp["B6"].value, cp["C6"].value)
    if (a, b) == (W[w]["CAL_START"], W[w]["CAL_END"]):                         # period B is the calibration window
        same(f"{w} period B days", c["N_OK"], P1[w][5]); same(f"{w} period B rate", c["TEST_RATE"], P1[w][6]); same(f"{w} period B IWHP", c["TEST_WHP"], P1[w][7])
        if w in water: same(f"{w} period B II", c["II_CAL"], P1[w][8])
for w in water:
    c, o, s = C[w], O[w], S[w]; q = c["TEST_RATE"]
    same(f"{w} test rate, What_If", q, I1[w][1]); same(f"{w} test IWHP, What_If", c["TEST_WHP"], I1[w][2]); same(f"{w} test rate, Stimulation", q, s["SM_Q0"])
    for nm, v in (("summary", Y[w][7]), ("What_If", I2[w][1]), ("SRIT_Analysis", A1[w][13]), ("Stimulation", s["SM_II"]), ("Friction_Match", F[w]["FM_I0"])): same(f"{w} II, {nm}", c["II_CAL"], v)
    same(f"{w} BHP, limits", c["PWF_TEST"], o["OL_G"]); same(f"{w} BHP, What_If", c["PWF_TEST"], I2[w][3]); same(f"{w} drawdown", c["DP_RES"], I2[w][2]); same(f"{w} Pres, SRIT_Analysis", W[w]["PRES"], A1[w][11]); same(f"{w} roughness", W[w]["TBG_ROUGH"], F[w]["FM_E0"])
    same(f"{w} skin", c["SKIN_IMPL"], s["SM_S"]); same(f"{w} OK days", Y[w][9] if num(c["II_CAL"]) else 0, fit[w][1]); same(f"{w} reservoir pressure at the test point", W[w]["PRES"] + c["DP_RES"] if num(c["DP_RES"]) else None, c["PWF_TEST"])
    same(f"{w} highest allowed IWHP", o["OL_HA"] if num(o["OL_HA"]) else o["OL_HLIM"], I1[w][11], abs_=1e-6)
    for p, v in zip(cases, I1[w][3:8]):                                        # the rate at one IWHP, wherever it is shown
        if p == o["OL_HLIM"]: same(f"{w} rate at {p} psig, limits", v, o["OL_QH"])
        if p == sa["B7"].value: same(f"{w} rate at {p} psig, SRIT_Analysis", v, A1[w][15])
    if sa["B7"].value == o["OL_HLIM"]: same(f"{w} rate at the maximum IWHP, SRIT_Analysis", o["OL_QH"], A1[w][15])
    if num(o["OL_QA"]): same(f"{w} allowed rate, Stimulation", o["OL_QA"], s["SM_QA"]); same(f"{w} rate left", o["OL_QA"] - q, o["OL_DQ"], abs_=1e-6)
    if w in rank:
        for h, k in (("Decision", "SM_DEC"), ("Evidence", "SM_EV"), ("Rate today", "SM_Q0"), ("II today", "SM_II"), ("II after", "SM_IA"), ("Gain at today's IWHP, limits ignored", "SM_G0"), ("Job adds (bbl/d)", "SM_GS"), 
                     ("Rate after pressure and job", "SM_QB"), ("IWHP after job (psig)", "SM_HB"), ("Limited by", "SM_BY")): same(f"{w} ranked: {h}", s[k], rank[w][h])
        same(f"{w} ranked: pressure adds", s["SM_GP"], rank[w]["Pressure alone adds"])
same("wells in the ranking", sorted(rank), sorted(water))
# ---------------------------------------------------------------- totals
tot = sum(C[w]["TEST_RATE"] for w in water if num(C[w]["TEST_RATE"]))
ys = wb["Well_Summary"]; same("total volume", sum(Y[w][17] for w in water), ys.cell(5 + len(W), 18).value)
for r in range(24, 40):
    if ys.cell(r, 3).value: L = [w for w in W if W[w]["SYSTEM"] == ys.cell(r, 1).value and W[w]["TYPE"] == ys.cell(r, 3).value]; same(f"wells of {ys.cell(r, 1).value}", len(L), ys.cell(r, 2).value); same(f"rate of {ys.cell(r, 1).value}", sum(C[w]["TEST_RATE"] for w in L if num(C[w]["TEST_RATE"])), ys.cell(r, 5).value)
same("total, summary", tot, wb["Well_Summary"].cell(5 + len(W), 5).value); same("total, What_If", tot, wi.cell(10 + len(water), 2).value)
ol_ = [c.value for c in wb["Operating_Limits"][14 + len(W)]]; same("total, limits", tot, ol_[10])
have = sum(num(C[w]["TEST_RATE"]) for w in water); name = "All water injectors" if have == len(water) else f"{have} of {len(water)} wells"         # a total that leaves a well out says so
same("name of the total, summary", name + ("" if have == len(water) else " have a test rate"), wb["Well_Summary"].cell(5 + len(W), 1).value)
same("name of the total, What_If", name, wi.cell(10 + len(water), 1).value); same("name of the total, limits", name, ol_[0])
for k, j in (("OL_QA", 17), ("OL_DQ", 21)):
    L = [O[w][k] for w in water if num(O[w][k])]; same(f"total {k}", sum(L) if L and len(L) == have else None, ol_[j] if num(ol_[j]) else None)
for j in range(3, 9): same(f"What_If total {j}", sum(I1[w][j] for w in water if num(I1[w][j])), wi.cell(10 + len(water), j + 1).value)
# ---------------------------------------------------------------- selected well: Sensitivity, Plot, Date_Check
se, w = wb["Sensitivity"], wb["Control"]["C18"].value; c, x = C[w], W[w]
for r, v in ((4, w), (6, c["PRES"]), (7, c["PH"]), (8, c["II_CAL"]), (9, c["RHO"]), (11, x["TBG_ID"]), (12, x["TBG_ROUGH"]), (13, x["MD_PERF"]), (14, x["MU_W"]), (15, x["FRIC_MULT"]), (16, c["TEST_RATE"]), (17, c["TEST_WHP"])): same(f"Sensitivity {se.cell(r, 1).value}", v, se.cell(r, 2).value)
for i, p in enumerate(cases):
    same(f"IWHP case {p}", p, se.cell(2, 10 + i).value); same(f"IWHP case {p}, operating point", p, se.cell(41 + i, 4).value); same(f"{w} rate at {p} psig, Sensitivity", I1[w][3 + i], se.cell(41 + i, 5).value); same(f"heading {p}", f"VLP Pwf @ {p} psig", se.cell(3, 10 + i).value)
dc = wb["Date_Check"]; top = next(c_.row for c_ in dc["A"] if c_.value == "PT_WELL"); K = [c_.value for c_ in dc[top]]; k = 0
for r in dc.iter_rows(min_row=top + 1, max_row=top + 6 * len(W), values_only=True):                       # small table of the selected well against the long table
    if r[0] == w:
        for i, key in ((11, "PT_RATE"), (12, "PT_NATIVE"), (13, "PT_PR_RATE")): same(f"Date_Check {key} {k + 1}", r[K.index(key)], dc.cell(i, 2 + k).value)
        same(f"Date_Check from {k + 1}", dc.cell(5, 2 + k).value, r[K.index("PT_FROM")]); same(f"Date_Check to {k + 1}", dc.cell(6, 2 + k).value, r[K.index("PT_TO")]); k += 1
same("Plot well", w, wb["Plot"]["B2"].value); same("What_If ranked well", w, wi.cell(next(c_.row for c_ in wi["A"] if str(c_.value).startswith("Well (from")), 2).value)
# What_If table 3 = the row of the selected well in table 2, the largest effect first ('impossible' before everything)
r2 = I2[w]; groups = [(str(wi.cell(inp - 1, c_).value).split(" (")[0], r2[c_ - 1], r2[c_]) for c_ in range(5, 17, 2)]; size = lambda g: 99 if "impossible" in g[1:] else max([abs(x) for x in g[1:] if num(x)] or [0]); top = next(c_.row for c_ in wi["A"] if c_.value == "Input") + 1
for k, g in enumerate(sorted(groups, key=lambda g: -size(g))): same(f"What_If ranked {k + 1}", g, tuple(wi.cell(top + k, c_).value for c_ in (1, 2, 3)))
top = next(c_.row for c_ in cp["A"] if c_.value == "Year starting"); years = [[cp.cell(top, 2 + 4 * g + k).value for k in range(4)] for g in range(3)]; same("Comparison, the same years over each block", years[0], years[1]); same("Comparison, the same years over the II", years[0], years[2])
for w_ in water: same(f"{w_} II, latest against first year", (lambda L: L[-1] / L[0] - 1 if len(L) > 1 else None)([x for x in (cp.cell(top + 1 + water.index(w_), 10 + k).value for k in range(4)) if num(x)]), cp.cell(top + 1 + water.index(w_), 14).value)
for w_ in gas: same(f"{w_} result of the comparison", P1[w_][15], "RATE ONLY")
# ---------------------------------------------------------------- CO2 wells
ge, ag = wb["Acid_Gas_EOS"], plain("AG_SRIT", next(c_.row for c_ in wb["AG_SRIT"]["A"] if c_.value == "Well"), 1, 2); lab = {}
for r in ge.iter_rows(min_row=1, max_row=60, max_col=5, values_only=True):
    if isinstance(r[0], str): lab.setdefault(r[0], r[1:3])
for i, w in enumerate(gas):
    g = lambda k: lab[k][i]
    for k, v in (("Rate (MMscf/d)", C[w]["TEST_RATE"]), ("IWHP (psig)", C[w]["TEST_WHP"]), ("Wellhead temperature (degF)", W[w]["WHT"]), ("Reservoir pressure (psig)", W[w]["PRES"]), ("CO2 (mol%)", W[w]["CO2"]), ("H2S (mol%)", W[w]["H2S"]), ("BHP (psig)", O[w]["OL_G"])): same(f"{w} {k}", g(k), v)
    if ag: same(f"{w} II today, AG_SRIT", g("II (MMscf/d per psi)"), ag[w][11]); same(f"{w} Pres, AG_SRIT", W[w]["PRES"], ag[w][9])
top = next(c_.row for c_ in ge["A"] if str(c_.value).startswith("IWHP (psig), type"))
for r in ge.iter_rows(min_row=top + 1, max_row=top + 8, max_col=5, values_only=True):
    for i, w in enumerate(gas):
        if r[0] == O[w]["OL_HLIM"] and num(O[w]["OL_QH"]): same(f"{w} rate at {r[0]} psig, limits", r[1 + i], O[w]["OL_QH"], 1e-3)
for b in bad[:25]: print("  DIFF", b)
print(f"check_agree: {n} pairs compared between the sheets, {len(bad)} different")
sys.exit(1 if bad else 0)

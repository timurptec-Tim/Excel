"""Recalculate Calibration, the daily model of Daily_Monitor, Plot and Sensitivity in plain Python and compare every number.
Usage: python3 tests/check_model.py <workbook.xlsx with stored values>
Physics from the documented equations; the rate at a pressure is solved by bisection, not with the sheet's square root.
"""
import sys, math, statistics as st
import openpyxl
from water import rho

wb = openpyxl.load_workbook(sys.argv[1], data_only=True, read_only=True)
bad, n = [], 0
num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)


def near(what, got, exp, rel=1e-6):
    global n; n += 1
    ok = got in (None, "") if exp is None else (num(got) and abs(got - exp) <= rel * max(1, abs(exp))) if num(exp) else got == exp
    if not ok: bad.append((what, got, exp))


def table(name, keyrow, first, last):
    R = list(wb[name].iter_rows(min_row=keyrow, max_row=last, values_only=True)); k = R[0]
    return {r[k.index("WELL")]: {a: b for a, b in zip(k, r) if a} for r in R[first - keyrow:]}


def darcy(re_, rough, d): return .25 / math.log10(rough / (3.7 * d) + 5.74 / re_ ** .9) ** 2
def friction(q, X, dens):
    d = X["TBG_ID"]; v = q * 5.615 / 86400 / (math.pi / 4 * (d / 12) ** 2); re_ = 1488 * dens * v * (d / 12) / X["MU_W"]
    f = darcy(re_, X["TBG_ROUGH"], d); return v, re_, f, X["FRIC_MULT"] * f * (X["MD_PERF"] / (d / 12)) * dens * v * v / (2 * 32.174) / 144


def solve(f, hi=2e5, n=200):                                                       # f falls with q; returns the rate where f = 0
    if f(0) <= 0: return 0.0
    lo = 0.0
    for _ in range(n):
        m = (lo + hi) / 2; lo, hi = (m, hi) if f(m) > 0 else (lo, m)
    return lo


W, C = table("Wells", 5, 6, 20), table("Calibration", 5, 6, 20)
dm = list(wb["Daily_Monitor"].iter_rows(min_row=3, values_only=True)); h3, h4 = dm[0], dm[1]; body = [r for r in dm[2:] if r[0]]
M = {}
for w, X in W.items():
    c, a = C[w], h3.index(w); water = "WATER" in X["TYPE"]
    end = next((j for j in range(a + 1, len(h3)) if h3[j]), len(h4)); col = {str(h4[j]).split("\n")[0]: j for j in range(a, end) if h4[j]}
    ok = [r for r in body if r[col["QC"]] == "OK"]; valid = [r for r in body if r[col["Pressure"]] == "VALID"]
    win = [r for r in ok if X["CAL_START"] <= r[0] <= X["CAL_END"]]
    near(f"{w} N_OK", c["N_OK"], len(win)); q = st.mean(r[a] for r in win) if win else None; p = st.mean(r[a + 1] for r in win) if win else None
    near(f"{w} TEST_RATE", c["TEST_RATE"], q); near(f"{w} TEST_WHP", c["TEST_WHP"], p)
    near(f"{w} MED_RATE", c["MED_RATE"], st.median(r[a] for r in valid) if valid else None); near(f"{w} MED_WHP", c["MED_WHP"], st.median(r[a + 1] for r in valid) if valid else None)
    near(f"{w} PRES", c["PRES"], X["PRES"]); near(f"{w} TEST_WHT", c["TEST_WHT"], X["WHT"])
    if not water or q is None: continue
    dens = rho(X, p); head = dens / 144 * X["TVD_PERF"]; v, re_, f, dpf = friction(q, X, dens); pwf = p + head - dpf; II = q / (pwf - X["PRES"]) if pwf > X["PRES"] else None
    ln = math.log(X["RE"] / X["RW"]) - .75; kh = X["PERM"] * X["HEIGHT"] / (141.2 * X["BW"] * X["MU_W"])
    for k, e in dict(RHO=dens, PH=head, VEL=v, RE_NO=re_, FDARCY=f, DPF=dpf, PWF_TEST=pwf, DP_RES=pwf - X["PRES"], II_CAL=II, KFRIC=dpf / q ** 2, II_THEORY=kh / ln, SKIN_IMPL=kh / II - ln if II else None).items(): near(f"{w} {k}", c[k], e)
    cum = hall = 0; M[w] = (X, dens, head, II, col, a)
    for r in body:
        good = r[col["QC"]] == "OK"; day = f"{w} {r[0]:%d-%b-%Y}"
        pw = r[a + 1] + head - friction(r[a], X, dens)[3] if good else None
        mod = solve(lambda x: II * (r[a + 1] + head - (friction(x, X, dens)[3] if x else 0) - X["PRES"]) - x, 5e4, 40) if good and II else None      # friction at every rate tried
        if good: cum += r[a]; hall += pw - X["PRES"]
        for name, e in (("Pwf native (psig)", pw), ("Model rate @IWHP", mod), ("Actual / model", r[a] / mod if mod else None), ("Cum inj OK (bbl)", cum), ("Hall sum (psi.d)", hall)):
            near(f"{day} {name}", r[col[name]], e, 2e-4 if "odel" in name else 1e-6)       # the sheet corrects the friction three times: model rate within 0.02 %
sel = wb["Control"]["C18"].value; X, dens, head, II, col, a = M[sel]
P = list(wb["Plot"].iter_rows(min_row=5, max_row=4 + len(body), max_col=8, values_only=True)); ratio = [r[col["Actual / model"]] for r in body]
for i, (r, b) in enumerate(zip(P, body)):
    good = b[col["QC"]] == "OK"; day = f"Plot {b[0]:%d-%b-%Y}"; na = lambda x: x if good else "#N/A"
    L = [x for x in ratio[max(0, i - 29):i + 1] if num(x) and x > 0]
    for name, g, e in (("date", r[0], b[0]), ("rate", r[1], na(b[a])), ("model", r[2], na(b[col["Model rate @IWHP"]])), ("ratio", r[3], na(ratio[i])), ("30-day average", r[4], st.mean(L) if L else "#N/A"),
                       ("cumulative", r[5], b[col["Cum inj OK (bbl)"]]), ("Hall", r[6], b[col["Hall sum (psi.d)"]]), ("IWHP", r[7], na(b[a + 1]))): near(f"{day} {name}", g, e)
S = list(wb["Sensitivity"].iter_rows(min_row=1, max_row=45, max_col=14, values_only=True)); cases = S[1][9:14]
near("Sensitivity well", S[3][1], sel)
for r in S[3:36]:
    q = r[3]; v, re_, f, dpf = friction(q, X, dens) if q else (0, None, None, 0)
    for name, g, e in [("velocity", r[4], v), ("Reynolds", r[5], re_), ("Darcy f", r[6], f), ("friction", r[7], dpf), ("IPR", r[8], X["PRES"] + q / II)] + [(f"VLP {c}", r[9 + j], c + head - dpf) for j, c in enumerate(cases)]: near(f"Sensitivity {q} {name}", g, e)
worst = 0
for r, c in zip(S[40:45], cases):
    e = solve(lambda q: c + head - (friction(q, X, dens)[3] if q else 0) - X["PRES"] - q / II)
    worst = max(worst, abs(r[4] / e - 1) if e else 0); near(f"operating point {c}", r[4], e, 2e-4); near(f"operating BHP {c}", r[5], X["PRES"] + r[4] / II)
for b in bad[:20]: print("  DIFF", b)
print(f"check_model: {n} values compared, {len(bad)} different; operating points within {100 * worst:.3f} % of the exact solution")
sys.exit(1 if bad else 0)

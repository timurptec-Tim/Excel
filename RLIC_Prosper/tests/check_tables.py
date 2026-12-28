"""Recompute Well_Summary, Comparison, What_If and Date_Check from the raw daily data in plain Python and compare every number.
Usage: python3 tests/check_tables.py <workbook.xlsx with stored values>
The physics is solved independently (bisection with the friction factor updated at every rate), not copied from the sheet formulas.
"""
import sys, math, datetime as dt, statistics as st
import openpyxl
from water import rho as density

wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
bad, n = [], 0


def near(what, got, exp, rel=1e-6, abs_=1e-6):
    global n
    n += 1
    if exp in (None, ""):
        ok = got in (None, "")
    elif isinstance(exp, (int, float)) and isinstance(got, (int, float)):
        ok = abs(got - exp) <= max(abs_, rel * abs(exp))
    else:
        ok = got == exp
    if not ok:
        bad.append((what, got, exp))


def keyed(ws, keyrow, first, last):
    keys = [c.value for c in ws[keyrow]]
    return {r[keys.index("WELL")].value: {k: c.value for k, c in zip(keys, r) if k} for r in ws.iter_rows(min_row=first, max_row=last)}


WEL, CAL = keyed(wb["Wells"], 5, 6, 20), keyed(wb["Calibration"], 5, 6, 20)
dm = list(wb["Daily_Monitor"].iter_rows(min_row=3, values_only=True))
h3, h4, body = dm[0], dm[1], [r for r in dm[2:] if r[0]]
DAY = {}
for w in WEL:
    s = h3.index(w); col = {h4[s + i]: s + i for i in range(6)}
    DAY[w] = [(r[0], r[col["Rate"]], r[col["IWHP"]], r[col["Day status"]], r[col["QC"]]) for r in body]
water = [w for w in WEL if "WATER" in WEL[w]["TYPE"]]


def head(X):
    rho = density(X, X["P0"], tvd=X["TVD0"])                            # mean pressure of the calibration point
    return rho, rho / 144 * X["TVD_PERF"]


def fric(q, X):
    if q <= 0: return 0.0
    d, (rho, _) = X["TBG_ID"], head(X)
    v = q * 5.615 / 86400 / (math.pi / 4 * (d / 12) ** 2); re_ = 1488 * rho * v * (d / 12) / X["MU_W"]
    f = .25 / math.log10(X["TBG_ROUGH"] / (3.7 * d) + 5.74 / re_ ** .9) ** 2
    return X["FRIC_MULT"] * f * (X["MD_PERF"] / (d / 12)) * rho * v * v / (2 * 32.174) / 144


def ii(q, p, X):
    den = p + head(X)[1] - fric(q, X) - X["PRES"]
    return q / den if den > 0 else None


def rate(p, X, i):
    lo, hi = 0.0, 1e5
    for _ in range(100):
        m = (lo + hi) / 2
        lo, hi = (m, hi) if p + head(X)[1] - fric(m, X) - X["PRES"] - m / i > 0 else (lo, m)
    return lo


def ok_days(w, a, b): return [r for r in DAY[w] if a <= r[0] <= b and r[4] == "OK"]


test = {w: [st.mean(x) for x in zip(*[(r[1], r[2]) for r in ok_days(w, WEL[w]["CAL_START"], WEL[w]["CAL_END"])])] for w in WEL}
for w in WEL: WEL[w]["P0"], WEL[w]["TVD0"] = test[w][1], WEL[w]["TVD_PERF"]
# ---------------------------------------------------------------- Well_Summary
su = wb["Well_Summary"]; total = sum(test[w][0] for w in water)
for r, w in enumerate(WEL, 5):
    v = [c.value for c in su[r]]; q = [x[4] for x in DAY[w]]; miss = sum(x in ("MISSING RATE", "NO DATA") for x in q)
    near(f"sum {w} name", v[0], w); near(f"sum {w} rate", v[4], test[w][0]); near(f"sum {w} iwhp", v[5], test[w][1])
    near(f"sum {w} share", v[6], test[w][0] / total if w in water else "n/a")
    near(f"sum {w} II", v[7], ii(*test[w], WEL[w]) if w in water else "n/a")
    near(f"sum {w} uptime", v[8], sum(x[3] == "ACTIVE" for x in DAY[w]) / (len(q) - miss))
    near(f"sum {w} days", v[9:16], [q.count("OK"), q.count("SHUT-IN") + q.count("INACTIVE (CHOKE)"), miss, q.count("RATE OUTLIER") + q.count("WHP OUTLIER"),
                                   q.count("PRESSURE MISSING") + q.count("PRESSURE REJECTED"), q.count("CHECK CHOKE"), len(q)])
    near(f"sum {w} days add up", sum(v[9:15]), v[15])
    near(f"sum {w} last day", v[16], max(x[0] for x in DAY[w] if (x[1] or 0) > 0)); near(f"sum {w} volume", v[17], sum(x[1] for x in DAY[w] if (x[1] or 0) > 0))
near("sum total rate", su["E20"].value, total); near("sum share", su["G20"].value, 1.0)
near("sum systems", sum(su.cell(r, 5).value for r in range(24, 40) if su.cell(r, 3).value == "WATER INJECTOR"), total)
# ---------------------------------------------------------------- Comparison
cp = wb["Comparison"]
A, B, low, flag = (cp["B5"].value, cp["C5"].value), (cp["B6"].value, cp["C6"].value), cp["B7"].value, cp["B8"].value
for r, w in enumerate(WEL, 13):
    v = [c.value for c in cp[r]]; da, db = ok_days(w, *A), ok_days(w, *B)
    qa, pa, qb, pb = st.mean(x[1] for x in da), st.mean(x[2] for x in da), st.mean(x[1] for x in db), st.mean(x[2] for x in db)
    near(f"cmp {w} counts", (v[0], v[1], v[5]), (w, len(da), len(db)))
    for nm, g, e in (("qa", v[2], qa), ("pa", v[3], pa), ("qb", v[6], qb), ("pb", v[7], pb), ("dq", v[9], qb - qa), ("dq%", v[10], qb / qa - 1), ("dp", v[11], pb - pa)):
        near(f"cmp {w} {nm}", g, e)
    if w in water:
        ia, ib = ii(qa, pa, WEL[w]), ii(qb, pb, WEL[w])
        near(f"cmp {w} IIa", v[4], ia, 5e-4); near(f"cmp {w} IIb", v[8], ib, 5e-4); near(f"cmp {w} dII", v[12], ib / ia - 1, abs_=5e-4)
        # the sheet keeps the friction coefficient of the test point: up to 0.1 % of the rate
        near(f"cmp {w} by IWHP", v[13], rate(pb, WEL[w], ia) - qa, abs_=max(3.0, 1e-3 * qa)); near(f"cmp {w} parts add up", v[13] + v[14], qb - qa)
        near(f"cmp {w} result", v[15], "LOSS" if ib / ia - 1 < -flag else "GAIN" if ib / ia - 1 > flag else "STABLE")
top = next(c.row for c in cp["A"] if c.value == "Year starting")
for r, w in enumerate(water, top + 1):
    v = [c.value for c in cp[r]]; got = []
    for k in range(4):
        a = cp.cell(top, 2 + k).value; near(f"year {k} start", a, dt.datetime(2023 + k, 10, 15))
        d = ok_days(w, a, a.replace(year=a.year + 1) - dt.timedelta(1))
        e = (st.mean(x[1] for x in d), st.mean(x[2] for x in d)) if len(d) >= low else (None, None)
        near(f"year {w} {k} q", v[1 + k], e[0]); near(f"year {w} {k} p", v[5 + k], e[1])
        near(f"year {w} {k} II", v[9 + k], ii(*e, WEL[w]) if e[0] else None, 6e-4)      # head at the calibration IWHP, not at that of the year
        if e[0]: got.append(ii(*e, WEL[w]))
    near(f"year {w} change", v[13], got[-1] / got[0] - 1, abs_=8e-4)
top = next(c.row for c in cp["A"] if str(c.value).startswith("Limit for"))
for r, w in enumerate(water, top + 1):
    v = [c.value for c in cp[r]]; d = [x for x in DAY[w] if x[4] == "OK"]; T = test[w][0]; i = ii(*test[w], WEL[w]); K = fric(T, WEL[w]) / T ** 2
    m = []
    for x in d:
        a = x[2] + head(WEL[w])[1] - WEL[w]["PRES"]; m.append((math.sqrt(1 + 4 * i * i * K * a) - 1) / (2 * i * K))   # daily model: fixed friction coefficient
    e = [x[1] / y - 1 for x, y in zip(d, m)]; me, mc = st.mean(map(abs, e)), st.mean(abs(x[1] / T - 1) for x in d)
    mx, my = st.mean(x[1] for x in d), st.mean(m)
    rr = sum((x[1] - mx) * (y - my) for x, y in zip(d, m)) / math.sqrt(sum((x[1] - mx) ** 2 for x in d) * sum((y - my) ** 2 for y in m))
    for nm, g, x in (("n", v[1], len(d)), ("bias", v[2], st.mean(e)), ("typical", v[3], me), ("5%", v[4], sum(abs(x) <= .05 for x in e) / len(e)),
                     ("10%", v[5], sum(abs(x) <= .10 for x in e) / len(e)), ("constant", v[6], mc), ("better", v[7], "YES" if me < mc else "NO"), ("corr", v[8], rr)):
        near(f"fit {w} {nm}", g, x)
# ---------------------------------------------------------------- What_If
wi = wb["What_If"]; ps = [wi.cell(9, c).value for c in range(4, 9)]; p0, dp = wi["B5"].value, wi["B6"].value
gains = {w: rate(p0 + dp, WEL[w], ii(*test[w], WEL[w])) - rate(p0, WEL[w], ii(*test[w], WEL[w])) for w in water}
for r, w in enumerate(water, 10):
    v = [c.value for c in wi[r]]; i = ii(*test[w], WEL[w])
    for p, g in zip(ps, v[3:8]): near(f"if {w} rate@{p}", g, rate(p, WEL[w], i), 5e-4)       # the sheet updates the friction factor once per rate
    near(f"if {w} gain", v[8], gains[w], abs_=1.5); near(f"if {w} gain%", v[9], gains[w] / rate(p0, WEL[w], i), abs_=3e-4)
    lo, hi = 1 + sum(g > gains[w] + 1.5 for g in gains.values()), sum(g > gains[w] - 1.5 for g in gains.values()); near(f"if {w} rank", v[10], min(max(v[10], lo), hi))   # wells within 1.5 bbl/d may swap
top = next(c.row for c in wi["A"] if str(c.value).startswith("Test size")); size = [wi.cell(top, 5 + 2 * k).value for k in range(6)]
KEY = ["PRES", "TVD_PERF", "TBG_ID", "TBG_ROUGH", "SAL_PPM", "MU_W"]; NAME = [wi.cell(top - 1, 5 + 2 * k).value.rsplit(" (", 1)[0] for k in range(6)]
eff = {}
for r, w in enumerate(water, top + 2):
    v = [c.value for c in wi[r]]; base = ii(*test[w], WEL[w]); eff[w] = []
    near(f"inp {w} max Pres", v[3], base and test[w][1] + head(WEL[w])[1] - fric(test[w][0], WEL[w]))
    for k, key in enumerate(KEY):
        for j, sg in enumerate((-1, 1)):
            X = dict(WEL[w]); X[key] = X[key] * size[k] ** sg if key == "TBG_ROUGH" else max(0, X[key] + sg * size[k]) if key == "SAL_PPM" else X[key] + sg * size[k]
            i = ii(*test[w], X); e = i / base - 1 if i else "impossible"; eff[w].append(e)
            near(f"inp {w} {key} {sg:+d}", v[4 + 2 * k + j], e, abs_=1e-6)
    mag = [max(abs(x) if x != "impossible" else 99 for x in eff[w][2 * k:2 * k + 2]) for k in range(6)]
    near(f"inp {w} most important", v[16], NAME[mag.index(max(mag))])
sel = next(c.row for c in wi["A"] if str(c.value).startswith("Well (from")); w = wi.cell(sel, 2).value
order = sorted(range(6), key=lambda k: -max(abs(x) if x != "impossible" else 99 for x in eff[w][2 * k:2 * k + 2]))
for i, k in enumerate(order):
    near(f"rank {i} name", wi.cell(sel + 2 + i, 1).value, NAME[k]); near(f"rank {i} low", wi.cell(sel + 2 + i, 2).value, eff[w][2 * k]); near(f"rank {i} high", wi.cell(sel + 2 + i, 3).value, eff[w][2 * k + 1])
# ---------------------------------------------------------------- Date_Check (measured and native side; PROSPER needs a run)
dc = wb["Date_Check"]; top = next(c.row for c in dc["A"] if c.value == "PT_WELL"); need = dc["B7"].value
for i, w in enumerate(WEL):
    for k in range(6):
        v = [c.value for c in dc[top + 1 + 6 * i + k]]; a, b = dc.cell(5, 2 + k).value, dc.cell(6, 2 + k).value; d = ok_days(w, a, b)
        enough = len(d) >= max(1, min(need, (b - a).days + 1)); q, p = (st.mean(x[1] for x in d), st.mean(x[2] for x in d)) if enough else (None, None)
        near(f"date {w} {k} id", (v[0], v[1], v[2], v[3], v[4]), (w, k + 1, a, b, len(d))); near(f"date {w} {k} q", v[5], q); near(f"date {w} {k} p", v[6], p)
        near(f"date {w} {k} in window", v[7], "YES" if a <= WEL[w]["CAL_END"] and b >= WEL[w]["CAL_START"] else "no")
        if w in water and enough:
            e = rate(p, WEL[w], ii(*test[w], WEL[w])); near(f"date {w} {k} native", v[8], e, 2e-4)
            near(f"date {w} {k} Pwf", v[9], p + head(WEL[w])[1] - fric(e, WEL[w]), abs_=0.1); near(f"date {w} {k} native error", v[13], e / q - 1, abs_=2e-4)
for b in bad[:25]: print("  DIFF", b)
print(f"check_tables: {n} values compared, {len(bad)} different")
sys.exit(1 if bad else 0)

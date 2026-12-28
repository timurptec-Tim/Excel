"""Put known faults into a COPY (losses, hidden losses, slow declines, shut-ins, gauges with a known friction) and check Early_Warning and Friction_Match against plain Python.
Usage: python3 tests/check_watch.py <workbook.xlsx> <filled copy to write.xlsx>
"""
import sys, math, os, random, re, subprocess, statistics as st, datetime as dt
import numpy as np, openpyxl
from water import rho as density

SRC, OUT = sys.argv[1:3]
random.seed(5)
wb, val = openpyxl.load_workbook(SRC), openpyxl.load_workbook(SRC, data_only=True)
ks = [c.value for c in val["Wells"][5]]
WEL = {r[1]: dict(zip(ks, r)) for r in val["Wells"].iter_rows(min_row=6, max_row=20, values_only=True)}
WROW = {r[1].value: r[0].row for r in val["Wells"].iter_rows(min_row=6, max_row=20)}
water = [w for w in WEL if "WATER" in WEL[w]["TYPE"]]
T99 = {4: 4.60409, 5: 4.03214, 6: 3.70743, 7: 3.49948, 8: 3.35539, 9: 3.24984, 10: 3.16927, 11: 3.10581, 12: 3.05454, 13: 3.01228}
T95 = {1: 12.7062, 2: 4.30265, 3: 3.18245, 4: 2.77645, 5: 2.57058, 6: 2.44691, 7: 2.36462, 8: 2.306, 9: 2.26216, 10: 2.22814, 11: 2.20099}


def calpoint(b):                                    # density is taken at the calibration point: read the test IWHP
    k_ = [c.value for c in b["Calibration"][5]]
    for q in b["Calibration"].iter_rows(min_row=6, max_row=20, values_only=True): WEL[q[0]]["P0"] = q[k_.index("TEST_WHP")] or 0
def rho(X): return density(X, X["P0"])
def ph(X, whp, t, tvd=None): return density(X, whp, t) / 144 * (tvd or X["TVD_PERF"])      # a step at its own temperature
def head(X, tvd=None): return rho(X) / 144 * (tvd or X["TVD_PERF"])
def reyn(q, X, d=None): d = d or X["TBG_ID"]; return 1488 * rho(X) * (q * 5.615 / 86400 / (math.pi / 4 * (d / 12) ** 2)) * (d / 12) / X["MU_W"]
def ff(q, X, d=None, e=None): d = d or X["TBG_ID"]; return .25 / math.log10((e or X["TBG_ROUGH"]) / (3.7 * d) + 5.74 / reyn(q, X, d) ** .9) ** 2
def fric(q, X, d=None, e=None):
    d = d or X["TBG_ID"]; v = q * 5.615 / 86400 / (math.pi / 4 * (d / 12) ** 2)
    return X["FRIC_MULT"] * ff(q, X, d, e) * (X["MD_PERF"] / (d / 12)) * rho(X) * v * v / (2 * 32.174) / 144


calpoint(val)
# ---- faults in the daily data (rows of Daily_Monitor: 5 = first day)
dm = wb["Daily_Monitor"]; h3 = {c.value: c.column for c in val["Daily_Monitor"][3] if c.value}; last = max(r for r in range(5, dm.max_row + 1) if isinstance(dm.cell(r, 1).value, dt.datetime))
def each(w, days, f):
    for r in range(last - days + 1, last + 1):
        q, p = dm.cell(r, h3[w]), dm.cell(r, h3[w] + 1)
        if isinstance(q.value, (int, float)) and isinstance(p.value, (int, float)): q.value, p.value = f(q.value, p.value, last - r)
def loss(k): return lambda q, p, d: (round(q * k), p)
def hidden(w, k): X = WEL[w]; return lambda q, p, d: (q, round(p + (p + head(X) - fric(q, X) - X["PRES"]) * (1 / k - 1), 1) if q > 0 else p)
each("XX-2", 24, loss(.88)); each("XX-11", 80, loss(.85)); each("XX-12", 80, loss(.60)); each("XX-15A", 80, hidden("XX-15A", .88)); each("XX-8B", 45, lambda q, p, d: (0, 0)); each("XX-17", 80, loss(1.15))
each("XX-1", 520, lambda q, p, d: (round(q * (1 - .055 * (520 - d) / 365.25)), p))
each("XX-7", 520, lambda q, p, d: (round(q * (1 - .15 * (520 - d) / 365.25)), p))
for r in range(5, last - 30 * 8): dm.cell(r, h3["XX-16A"]).value = None
WEL["XX-18"]["PRES"] = 2600; wb["Wells"].cell(WROW["XX-18"], ks.index("PRES") + 1).value = 2600
wb["Operating_Limits"]["C5"] = .65
ew, fm = wb["Early_Warning"], wb["Friction_Match"]
def key_row(ws, key): return next(c.row for c in ws["A"] if c.value == key)
ke, kf = key_row(ew, "EW_WELL"), key_row(fm, "FM_WELL")
ew.cell(ke + 1 + water.index("XX-9"), 3).value = 60
OWN = {"XX-9": 60.0}; PCH = os.environ.get("RLIC_PCHANGE")            # optional: a reservoir pressure change (psi per year) typed for the two slow decliners
if PCH: OWN.update({"XX-1": float(PCH), "XX-7": float(PCH)}); [ew.cell(ke + 1 + water.index(w), 3).__setattr__("value", float(PCH)) for w in ("XX-1", "XX-7")]
# ---- step-rate tests: (well, tests, rates, true friction ratio, noise, gauge offset, gauge TVD, gauge?)
CAMP = [("XX-2", 3, [3000, 4500, 6000, 7500, 9000], [1.4] * 3, 1.0, 5, None), ("XX-11", 3, [3000, 4500, 6000, 7500, 9000], [1.0] * 3, 1.0, -4, None), ("XX-12", 1, [3000, 3400, 3800, 4200], [1.2], 4.0, 0, None),
        ("XX-15A", 1, [4000, 8000], [1.3], .5, 0, None), ("XX-7", 2, [3000, 5000, 7000, 9000, 10500], [.5] * 2, .5, 0, None), ("XX-17", 2, [3000, 4500, 6000, 7500, 9000], [1.6] * 2, 1.0, -30, 3500),
        ("XX-9", 4, [3000, 5000, 7000, 9000], [1.0, 1.0, 1.5, 1.5], .8, 2, None), ("XX-10", 6, [3000, 4500, 6000, 7500, 9000], None, 1.0, 0, None)]
sd = wb["SRIT_Data"]; sk = [sd.cell(5, c).value for c in range(1, 60)]; col = {k: i + 1 for i, k in enumerate(sk) if k}; r, G, PT = 16, {}, {}
for w, nt, qs, F, noise, off, gt in CAMP:
    X = WEL[w]
    for t in range(nt):
        day = dt.datetime(2022, 2, 1) + dt.timedelta(270 * t); pres = 1850 + 25 * t; g0 = off + (3 * t if nt > 1 else 0)
        for k, q in enumerate(qs):
            pw = pres + q / 22; true = (F[t] if F else 1) * fric(q, X); whp = round(pw - ph(X, pw - 1750, 90) + true, 2)
            g = round(whp + ph(X, whp, 90, gt) - true * (gt or X["TVD_PERF"]) / X["TVD_PERF"] - g0 + random.gauss(0, noise), 2) if F else None
            for key, v_ in (("SD_WELL", w), ("SD_DATE", day), ("SD_STEP", k + 1), ("SD_RATE", q), ("SD_WHP", whp), ("SD_WHT", 90), ("SD_BHP", g), ("SD_USE", "Y"), ("SD_GTVD", gt)): sd.cell(r, col[key]).value = v_
            r += 1
            if g is not None: G.setdefault(w, []).append((day, q, gt, whp, g))
            else: PT.setdefault(w, {}).setdefault(day, []).append((q, whp))
frm = dt.datetime(2023, 6, 1); fm.cell(kf + 1 + water.index("XX-9"), 3).value = frm; G["XX-9"] = [x for x in G["XX-9"] if x[0] >= frm]
wb["Control"]["C18"] = "XX-2"
wb.save(OUT)
tmp = OUT + ".d"; os.makedirs(tmp, exist_ok=True)
subprocess.run(["soffice", "--headless", "--norestore", f"-env:UserInstallation=file://{tmp}/prof", "--convert-to", "xlsx", "--outdir", tmp, OUT], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
v = openpyxl.load_workbook(os.path.join(tmp, os.path.basename(OUT)), data_only=True)
calpoint(v)                                         # the faults move the test point of some wells
for w, L in G.items(): X = WEL[w]; G[w] = [(d_, q, fric(q, X) * (gt or X["TVD_PERF"]) / X["TVD_PERF"], whp + ph(X, whp, 90, gt) - g) for d_, q, gt, whp, g in L]
for w, T_ in PT.items(): X = WEL[w]; PT[w] = {d_: [(q, whp + ph(X, whp, 90) - fric(q, X)) for q, whp in L] for d_, L in T_.items()}
def keyed(ws, top, width): kk = [ws.cell(top, c).value for c in range(1, width + 1)]; return {q[0]: dict(zip(kk, q)) for q in ws.iter_rows(min_row=top + 1, max_row=top + 13, max_col=width, values_only=True)}
E, M = keyed(v["Early_Warning"], ke, 29), keyed(v["Friction_Match"], kf, 35)
bad, n = [], 0
def near(what, got, exp, rel=1e-5, abs_=1e-6):
    global n; n += 1
    ok = got in (None, "") if exp is None else abs(got - exp) <= max(abs_, rel * abs(exp)) if isinstance(exp, (int, float)) and isinstance(got, (int, float)) else got == exp
    if not ok: bad.append((what, got, exp))


def words(what, got, exp, tol=1.01):                                          # a sentence: same words, numbers within their rounding
    global n; n += 1; num = r"[+-]?\d[\d,]*\.?\d*"; f = lambda t: ([float(x.replace(",", "")) for x in re.findall(num, t)], re.sub(num, "#", t)); (a, x), (b, y) = f(str(got)), f(exp)
    if x != y or any(abs(i - j) > tol for i, j in zip(a, b)): bad.append((what, got, exp))
year = lambda d: d.year + ((d - dt.datetime(d.year, 1, 1)).total_seconds() / 86400) / 366


# ---------------------------------------------------------------- Early_Warning
WS = v["Early_Warning"]; topof = lambda t: next(c.row for c in WS["A"] if c.value == t)
TAB = {k: topof(t) + 1 for k, t in (("DAYS", "Valid days"), ("II", "Median II (bbl/d/psi)"), ("RATE", "Median rate (bbl/d)"), ("IWHP", "Median IWHP (psig)"), ("MID", "Middle of the point (blank = no II)"), ("X", "Chart: year"), ("Y", "Chart: II, reference = 100 (kept within 50 to 130)"))}
points = {}; NBK = max(c.column for c in WS[TAB["DAYS"] - 1] if isinstance(c.value, int)) - 1      # points kept for the charts; the table uses the latest 15
D = v["Daily_Monitor"]; h4 = [c.value for c in D[4]]; end = v["Early_Warning"]["C5"].value; near("last day", end, D.cell(last, 1).value)
cal = {q[0]: q for q in v["Calibration"].iter_rows(min_row=6, max_row=20, values_only=True)}; ck = [c.value for c in v["Calibration"][5]]
O = {q[0]: dict(zip([c.value for c in v["Operating_Limits"][13]], q)) for q in v["Operating_Limits"].iter_rows(min_row=14, max_row=28, values_only=True)}
WANT = {"XX-2": "WATCH", "XX-11": "ALARM", "XX-12": "ALARM", "XX-15A": "ALARM", "XX-7": "ALARM", "XX-1": "DECLINING", "XX-8B": "NO RECENT DATA", "XX-17": "II UP", "XX-16A": "TOO LITTLE HISTORY", "XX-18": "NO MODEL"}
okd = {}
for w in water:
    X, e = WEL[w], E[w]; c0 = h3[w]; cc = {h4[c - 1]: c for c in range(c0, c0 + 11) if h4[c - 1]}
    day = [(q[0], q[cc["Rate"] - 1], q[cc["IWHP"] - 1], q[cc["Pressure"] - 1], q[cc["QC"] - 1]) for q in D.iter_rows(min_row=5, max_row=last, values_only=True)]
    slope, src = 0.0, "constant"
    if w in OWN: slope, src = OWN[w], "your value"
    if w in PT:
        P = []
        for d_, L in PT[w].items(): b, a = np.polyfit([q for q, _ in L], [p for _, p in L], 1); P.append((d_.toordinal(), a))
        x, y = np.array(P).T; b, a = np.polyfit(x, y, 1); s = math.sqrt(((y - a - b * x) ** 2).sum() / (len(x) - 2)); clear = abs(b) > T95[len(x) - 2] * s / math.sqrt(((x - x.mean()) ** 2).sum())
        if clear: slope, src = b * 365.25, "SRITs"
    near(f"{w} pressure change", e["EW_PU"], slope, 1e-4, 1e-3); near(f"{w} pressure source", e["EW_PS"], src)
    II, R, H, Mid, N = [], [], [], [], []
    for k in range(NBK):
        hi = end - dt.timedelta(30 * k); L = [z for z in day if hi - dt.timedelta(30) < z[0] <= hi and z[3] == "VALID"]; N.append(len(L)); Mid.append((hi - dt.timedelta(15)).toordinal())
        if len(L) >= 10:
            II.append(st.median(q / (p + head(X) - fric(q, X) - X["PRES"] - slope / 365.25 * (d - X["CAL_END"]).days) for d, q, p, *_ in L)); R.append(st.median(z[1] for z in L)); H.append(st.median(z[2] for z in L))
        else: II.append(None); R.append(None); H.append(None)
        if k < 2: okd.setdefault(w, []).append((len(L), sum(z[4] == "OK" for z in L)))
    mids = [end - dt.timedelta(30 * k + 15) for k in range(NBK)]; j = water.index(w); points[w] = (II, R, H, mids)
    for k in range(NBK):                                                       # working tables, read by the table and all charts
        cell = lambda key: WS.cell(TAB[key] + j, 2 + k).value
        near(f"{w} last day of point {k}", WS.cell(TAB["DAYS"] - 3, 2 + k).value, end - dt.timedelta(30 * k)); near(f"{w} days {k}", cell("DAYS"), N[k]); near(f"{w} II {k}", cell("II"), II[k]); near(f"{w} rate {k}", cell("RATE"), R[k]); near(f"{w} IWHP {k}", cell("IWHP"), H[k])
        near(f"{w} middle {k}", cell("MID"), None if II[k] is None else Mid[k] - dt.datetime(1899, 12, 30).toordinal()); near(f"{w} year {k}", cell("X"), year(mids[k]))
        near(f"{w} chart {k}", cell("Y"), "#N/A" if II[k] is None or not e["EW_REF"] or e["EW_REF"] <= 0 else max(50, min(130, 100 * II[k] / e["EW_REF"])))
    near(f"{w} latest rate", e["EW_Q"], R[0]); near(f"{w} latest IWHP", e["EW_H"], H[0]); c = dict(zip(ck, cal[w])); qk = R[0] or c["MED_RATE"]; near(f"{w} friction coefficient", e["EW_K"], fric(qk, X) / qk ** 2)
    if II[0] is not None: near(f"{w} against the calibrated II", e["EW_CAL"], II[0] / c["II_CAL"] - 1 if c["II_CAL"] else None)
    fixed = {"NO MODEL": "BHP is not above Pres: check Pres and the tubing data on Wells", "NO RECENT DATA": f"Shut in, or data missing: only {N[0]} valid days in the latest point", "TOO LITTLE HISTORY": "Needs at least 6 of the 12 reference points"}
    if e["EW_STATUS"] in fixed: words(f"{w} advice", e["EW_DO"], fixed[e["EW_STATUS"]])
    near(f"{w} valid days", e["EW_DAYS"], N[0]); near(f"{w} latest II", e["EW_II"], II[0])
    if w in WANT and not (PCH and w in OWN): near(f"{w} status", e["EW_STATUS"], WANT[w])
    ref = [(Mid[k], II[k], R[k], H[k]) for k in range(3, 15) if II[k] is not None]; m = len(ref); near(f"{w} reference points", e["EW_N"], m)
    if m < 6 or w == "XX-18": continue
    x, y = np.array([z[0] for z in ref], float), np.array([z[1] for z in ref]); b, a = np.polyfit(x - x.mean(), y, 1); s = math.sqrt(((y - a - b * (x - x.mean())) ** 2).sum() / (m - 2)); lim = max(.05, T99[m - 2] * s * math.sqrt(1 + 1 / m) / y.mean())
    near(f"{w} scatter", e["EW_SE"], s); near(f"{w} reference rate", e["EW_QR"], np.mean([z[2] for z in ref])); near(f"{w} reference IWHP", e["EW_HR"], np.mean([z[3] for z in ref]))
    near(f"{w} reference", e["EW_REF"], y.mean()); near(f"{w} limit", e["EW_LIM"], lim); slow = -b > T99[m - 2] * s / math.sqrt(((x - x.mean()) ** 2).sum()); near(f"{w} reference falling", e["EW_RT"], "YES" if slow else "no")
    al = [(Mid[k], II[k]) for k in range(15) if II[k] is not None]; X1, Y1 = np.array([z[0] for z in al], float), np.array([z[1] for z in al]); b, a = np.polyfit(X1 - X1.mean(), Y1, 1); s = math.sqrt(((Y1 - a - b * (X1 - X1.mean())) ** 2).sum() / (len(al) - 2))
    yr = b * 365.25 / Y1.mean(); clear = abs(b) > T99[len(al) - 2] * s / math.sqrt(((X1 - X1.mean()) ** 2).sum()) and abs(yr) >= .05
    near(f"{w} II per day", e["EW_SL"], b, 1e-4, 1e-9); near(f"{w} per year", e["EW_TR"], yr, 1e-4, 1e-6); near(f"{w} clear", e["EW_TRC"], "YES" if clear else "no")
    if II[0] is None: continue
    ch, c1 = II[0] / y.mean() - 1, II[1] / y.mean() - 1 if II[1] else None
    near(f"{w} change", e["EW_CH"], ch); near(f"{w} change before", e["EW_CH1"], c1); near(f"{w} rate change", e["EW_DQ"], R[0] / np.mean([z[2] for z in ref]) - 1); near(f"{w} IWHP change", e["EW_DP"], H[0] - np.mean([z[3] for z in ref]))
    near(f"{w} status rule", e["EW_STATUS"], ("ALARM" if c1 is not None and c1 < -lim else "WATCH") if ch < -lim else "DECLINING" if clear and b < 0 else "II UP" if ch > lim else "STABLE")
    pn = X["PRES"] + slope / 365.25 * ((end - X["CAL_END"]).days - 15); room = min(O[w]["OL_HLIM"] + head(X) - fric(R[0], X), O[w]["OL_GLIM"]) - pn; near(f"{w} pressure now", e["EW_PN"], pn, abs_=.01)
    # months until the rate of today no longer fits under the limit: II falls along its line, the reservoir pressure moves on; found by trying, not with the formula of the sheet
    fits = lambda t: (II[0] + b * t) * (room - slope / 365.25 * t) > R[0]
    t = 0.0
    while fits(t) and t < 4e5: t += 5
    lo, hi = max(0, t - 5), t
    for _ in range(60): mid = (lo + hi) / 2; lo, hi = (mid, hi) if fits(mid) else (lo, mid)
    near(f"{w} months", e["EW_MON"], (hi / 30.4375 if t else 0) if clear and b < 0 and (slow or ch >= -lim) else None, 1e-4, 1e-3)
    mon = (hi / 30.4375 if t else 0) if clear and b < 0 and (slow or ch >= -lim) else None; by = "maximum IWHP" if O[w]["OL_HLIM"] + head(X) - fric(R[0], X) <= O[w]["OL_GLIM"] else "fracture"; near(f"{w} which limit", e["EW_BYL"], by if mon is not None else None)
    pc = lambda x: f"{abs(x) * 100:.0f} %"; dq, dp = R[0] / np.mean([z[2] for z in ref]) - 1, H[0] - np.mean([z[3] for z in ref]); soon = f", limit ({by}) in about {mon:.0f} months" if mon is not None and mon <= 60 else ""; stt, off = e["EW_STATUS"], II[0] / c["II_CAL"] - 1
    words(f"{w} advice", e["EW_DO"], f"II down {pc(ch)}, " + ("hidden in the rate (" + ("no change" if abs(dq) < .005 else ("-" if dq < 0 else "+") + pc(dq)) + ")" + (f" because IWHP is up {dp:.0f} psi" if dp > 5 else "") if dq > ch / 2 else f"rate down {pc(dq)}") + (f", slow decline of {pc(yr)} a year" + soon if slow and clear else "")
          + (". Check the gauges; the next point confirms it" if stt == "WATCH" else ". Check the gauges, then run an SRIT") if stt in ("ALARM", "WATCH") else f"II falls {pc(yr)} a year{soon}. Plan an SRIT" if stt == "DECLINING" else f"II up {pc(ch)}: stimulated, a fracture open, or a meter fault?" if stt == "II UP" else
          f"Stable, but {pc(off)} {'below' if off < 0 else 'above'} the calibrated II: recalibrate" if abs(off) > .05 else "Nothing to do")
    if clear and b < 0: print(f"  {w}: II {II[0]:.1f}, {b * 365.25:+.2f} a year, reservoir pressure {slope:+.0f} psi a year: limit in {hi / 30.4375:.1f} months")
w, e = "XX-2", E["XX-2"]; r0 = next(c.row for c in WS["AT"] if c.value == "Year") + 1; II, R, H, mids = points[w]; at = lambda c, k: WS.cell(r0 + k, c).value; near("chart well", WS.cell(r0 - 2, 2).value, w)      # charts of the selected well
for k in range(NBK): near(f"chart year {k}", at(46, k), year(mids[k])); near(f"chart II {k}", at(47, k), II[k] or "#N/A"); near(f"chart rate {k}", at(51, k), R[k] or "#N/A"); near(f"chart IWHP {k}", at(52, k), H[k] or "#N/A")
near("chart reference line", (at(48, 0), at(48, 1), at(49, 0), at(49, 1)), (at(46, 14), at(46, 0), e["EW_REF"], e["EW_REF"])); near("chart limit line", abs(at(50, 0) - e["EW_REF"] * (1 - e["EW_LIM"])) + abs(at(50, 1) - at(50, 0)), 0)
near("no time stored as text", [(ws.title, c.coordinate) for ws in val.worksheets for q in ws.iter_rows() for c in q if c.value == "00:00:00"][:3], [])
near("hidden loss is called hidden", "hidden in the rate" in E["XX-15A"]["EW_DO"] and "IWHP is up" in E["XX-15A"]["EW_DO"], True); near("a slow decline is called slow", PCH or "slow decline of" in E["XX-7"]["EW_DO"] and "limit (maximum IWHP) in about" in E["XX-7"]["EW_DO"] and "slow" not in E["XX-11"]["EW_DO"] and E["XX-11"]["EW_MON"] in (None, ""), PCH or True); near("open loss is not", "rate down" in E["XX-11"]["EW_DO"], True)
print(f"  XX-12 lost 40 %: valid / QC = OK days in its last two points: {okd['XX-12']}"); near("the QC keeps the days after a lasting loss", okd["XX-12"][0][0] >= 25 and okd["XX-12"][0][1] >= 25, True)

# ---------------------------------------------------------------- Friction_Match
WANTF = {"XX-2": "CHANGE", "XX-11": "AGREES", "XX-12": "WEAK", "XX-15A": "TOO FEW POINTS", "XX-7": "CHECK DATA", "XX-17": "CHANGE", "XX-9": "CHANGE"}
TRUE = {"XX-2": 1.4, "XX-11": 1.0, "XX-7": .5, "XX-17": 1.6, "XX-9": 1.5}
for w in water:
    X, f = WEL[w], M[w]; c = dict(zip(ck, cal[w])); near(f"{w} roughness, II, run", (f["FM_E0"], f["FM_I0"] or None, f["FM_STATE"]), (X["TBG_ROUGH"], c["II_CAL"] or None, "NOT RUN"))
    if f["FM_STATUS"] in ("NO GAUGE DATA", "TOO FEW POINTS"): words(f"{w} friction advice", f["FM_DO"], "Needs at least three different rates on one date" if w in G else "Needs downhole gauge pressures (SRIT_Data): surface-only SRITs cannot separate friction from II")
    near(f"{w} friction status", f["FM_STATUS"], WANTF.get(w, "NO GAUGE DATA")); P = G.get(w, []); near(f"{w} gauge points", f["FM_N"], len(P))
    if not P: continue
    days = sorted({z[0] for z in P}); near(f"{w} gauge tests", f["FM_G"], len(days)); df = len(P) - len(days) - 1; near(f"{w} highest rate", f["FM_QMAX"], max(z[1] for z in P))
    if df < 1: near(f"{w} no ratio", f["FM_F"], None); continue
    A = np.array([[z[2]] + [float(z[0] == d) for d in days] for z in P]); y = np.array([z[3] for z in P]); beta, *_ = np.linalg.lstsq(A, y, rcond=None); res = y - A @ beta; s = math.sqrt((res ** 2).sum() / df); pm = T95[df] * s * math.sqrt(np.linalg.inv(A.T @ A)[0, 0]); F = beta[0]
    near(f"{w} friction ratio", f["FM_F"], F); near(f"{w} +-", f["FM_PM"], pm, 1e-4); near(f"{w} scatter", f["FM_S"], s, 1e-4); near(f"{w} head", f["FM_C"], np.mean(y - F * A[:, 0]), abs_=1e-4)
    if w in TRUE: near(f"{w} truth within +-", abs(F - TRUE[w]) <= 2 * pm, True); print(f"  {w}: friction put in {TRUE[w]}, found {F:.3f} +- {pm:.3f}; roughness {f['FM_E1'] if isinstance(f['FM_E1'], str) else round(f['FM_E1'], 5)}, or ID {f['FM_D1']:.3f} in")
    cx = [z[2] - np.mean([t[2] for t in P if t[0] == z[0]]) for z in P]; cy = [z[3] - np.mean([t[3] for t in P if t[0] == z[0]]) for z in P]
    for nm, k, x in (("Sxx", "FM_SXX", np.dot(cx, cx)), ("Sxy", "FM_SXY", np.dot(cx, cy)), ("Syy", "FM_SYY", np.dot(cy, cy))): near(f"{w} {nm}", f[k], x, 1e-5, 1e-4)
    qm = max(z[1] for z in P); near(f"{w} Reynolds", f["FM_RE"], reyn(qm, X)); near(f"{w} factor now", f["FM_F0"], ff(qm, X)); near(f"{w} factor that fits", f["FM_F1"], F * X["FRIC_MULT"] * ff(qm, X)); near(f"{w} friction now", f["FM_P0"], c["DPF"]); near(f"{w} II change", f["FM_DI"], f["FM_I1"] / f["FM_I0"] - 1)
    hd = np.mean(y - F * A[:, 0]); words(f"{w} friction advice", f["FM_DO"], {"WEAK": "Not precise enough: add a test, if possible with a higher rate", "AGREES": "The calculated friction agrees with the gauges: nothing to change", "CHECK DATA": "Less friction than in a smooth pipe: check tubing ID, rate meter and gauges"}.get(f["FM_STATUS"]) or
          f"Set Wells!TBG_ROUGH to {f['FM_E1']:.5f}" + (" and FRIC_MULT to 1" if X["FRIC_MULT"] != 1 else "") + ", then recalibrate" + (f". If it is scale: ID {f['FM_D1']:.2f} in" if F > 1 else ""), .0101) if abs(hd) <= 15 else words(f"{w} friction advice", f["FM_DO"][f["FM_DO"].index(". Head"):], f". Head {abs(hd):.0f} psi too {'high' if hd > 0 else 'low'}: check gauge depth, TVD, salinity")
    target = F * X["FRIC_MULT"] * ff(qm, X)
    if isinstance(f["FM_E1"], float): near(f"{w} roughness reproduces the friction", ff(qm, X, e=f["FM_E1"]), target, 1e-6)
    else: near(f"{w} no roughness can fit", target < ff(qm, X, e=1e-12), True)
    near(f"{w} ID reproduces the friction", fric(qm, X, d=f["FM_D1"]), F * fric(qm, X), 1e-3)
    c = dict(zip(ck, cal[w])); near(f"{w} friction matched", f["FM_P1"], F * c["DPF"]); near(f"{w} II matched", f["FM_I1"], c["TEST_RATE"] / (c["PWF_TEST"] + c["DPF"] * (1 - F) - X["PRES"]))
near("head difference reported", "Head " in M["XX-17"]["FM_DO"] and "psi too low" in M["XX-17"]["FM_DO"] and "Head " not in M["XX-2"]["FM_DO"], True)
# charts of the selected well (XX-2): measured points and friction test by test
F_ = v["Friction_Match"]; pf = next(r for r in range(1, 80) if F_.cell(r, 47).value == "Measured friction") + 1; g2 = sorted(G["XX-2"], key=lambda z: (z[0], z[1])); mean = {d: (np.mean([z[2] for z in g2 if z[0] == d]), np.mean([z[3] for z in g2 if z[0] == d])) for d in {z[0] for z in g2}}
for i, z in enumerate(g2): near(f"chart point {i}", F_.cell(pf + i, 47).value, z[3] - mean[z[0]][1] + M["XX-2"]["FM_F"] * mean[z[0]][0], 1e-4); near(f"chart rate {i}", F_.cell(pf + i, 46).value, z[1])
near("no more points", F_.cell(pf + len(g2), 47).value, "#N/A")
X, f = WEL["XX-2"], M["XX-2"]; near("friction chart well", F_.cell(pf - 2, 2).value, "XX-2"); TN = {(q[0], q[1]): q[[c.value for c in v["SRIT_Data"][5]].index("SD_TEST")] for q in v["SRIT_Data"].iter_rows(min_row=6, max_row=200, values_only=True) if q[0]}
for i in range(13): x = i / 12 * 1.1 * f["FM_QMAX"]; y = fric(x, X) if i else 0; near(f"friction line {i}", F_.cell(pf + i, 48).value, x); near(f"calculated line {i}", F_.cell(pf + i, 49).value, y); near(f"matched line {i}", F_.cell(pf + i, 50).value, y * f["FM_F"])
for i, d in enumerate(sorted(mean)):
    P = [z for z in g2 if z[0] == d]; cx, cy = np.array([z[2] - mean[d][0] for z in P]), np.array([z[3] - mean[d][1] for z in P]); b = cx @ cy / (cx @ cx)
    near(f"test {i} year", F_.cell(pf + i, 51).value, year(d)); near(f"test {i} friction", F_.cell(pf + i, 52).value, b); near(f"test {i} +-", F_.cell(pf + i, 53).value, T95[len(P) - 2] * math.sqrt((cy @ cy - b * b * (cx @ cx)) / (len(P) - 2) / (cx @ cx)), 1e-3); near(f"test {i} no.", F_.cell(pf + i, 54).value, TN["XX-2", d])
one = [F_.cell(pf + i, 52).value for i in range(3)]; near("friction of each test", all(abs(x - 1.4) < .1 for x in one), True)
err = [(nm, c.coordinate) for nm, mc, mr in (("Early_Warning", 29, ke + 16), ("Friction_Match", 35, kf + 16), ("SRIT_Data", 49, 9999)) for q in v[nm].iter_rows(max_col=mc, max_row=min(mr, v[nm].max_row)) for c in q if isinstance(c.value, str) and c.value[:2] in ("#D", "#V", "#R", "#N")]
near("formula errors", err[:3], [])
for w in water: print(f"  {w:7}{E[w]['EW_STATUS']:19}{E[w]['EW_DO']}")
for w in water:
    if w in G: print(f"  {w:7}{M[w]['FM_STATUS']:19}{M[w]['FM_DO']}")
for b in bad[:20]: print("  DIFF", b)
print(f"check_watch: {n} values compared, {len(bad)} different")
sys.exit(1 if bad else 0)

"""Type limits, step-rate tests and pressure spikes into a COPY and check Operating_Limits and Stimulation against plain Python.
Usage: python3 tests/check_limits.py <workbook.xlsx> <filled copy to write.xlsx>
Every limit governs at least one well. The physics is solved by bisection with the friction factor updated at every rate.
"""
import sys, math, os, re, subprocess, statistics as st, datetime as dt
import openpyxl
from water import rho as density

SRC, OUT = sys.argv[1:3]
wb = openpyxl.load_workbook(SRC)
val = openpyxl.load_workbook(SRC, data_only=True)


def keyed(ws, key, width):
    top = next(c.row for c in ws["A"] if c.value == key); ks = [ws.cell(top, c).value for c in range(1, width + 1)]
    return top, ks, {r[0]: dict(zip(ks, r)) for r in ws.iter_rows(min_row=top + 1, max_row=top + 15, max_col=width, values_only=True) if r[0]}


ks = [c.value for c in val["Wells"][5]]
WEL = {r[1]: dict(zip(ks, r)) for r in val["Wells"].iter_rows(min_row=6, max_row=20, values_only=True)}
WROW = {r[1].value: r[0].row for r in val["Wells"].iter_rows(min_row=6, max_row=20)}
_ck = [c.value for c in val["Calibration"][5]]
for q in val["Calibration"].iter_rows(min_row=6, max_row=20, values_only=True): WEL[q[0]]["P0"] = q[_ck.index("TEST_WHP")]
water, gas = [w for w in WEL if "WATER" in WEL[w]["TYPE"]], [w for w in WEL if "GAS" in WEL[w]["TYPE"]]


def rho(X): return density(X, X["P0"])                                      # at the calibration point
def ph(X, whp, t): return density(X, whp, t) / 144 * X["TVD_PERF"]           # a step at its own temperature
def head(X): return rho(X) / 144 * X["TVD_PERF"]
def fric(q, X):
    if q <= 0: return 0.0
    d = X["TBG_ID"]; v = q * 5.615 / 86400 / (math.pi / 4 * (d / 12) ** 2); re_ = 1488 * rho(X) * v * (d / 12) / X["MU_W"]
    return X["FRIC_MULT"] * .25 / math.log10(X["TBG_ROUGH"] / (3.7 * d) + 5.74 / re_ ** .9) ** 2 * (X["MD_PERF"] / (d / 12)) * rho(X) * v * v / (2 * 32.174) / 144
def rate(p, X, i):
    lo, hi = 0.0, 2e5
    for _ in range(100): m = (lo + hi) / 2; lo, hi = (m, hi) if p + head(X) - fric(m, X) - X["PRES"] - m / i > 0 else (lo, m)
    return lo


# ---- what the user would type
FG0, H0, MARGIN, C, SKIN, SMALL = .65, 900, 100, 100, 0, 500
FG = {"XX-1": .58, "XX-12": 1.0, "XX-15A": .5, "XX-4": .75}
HM = {"XX-2": 480, "XX-12": 1500, "XX-3": 1190, "XX-4": 1400, "XX-17": 700, "XX-8B": 700}
QM = {"XX-11": 8000}
MINE = {"XX-9": 1.4, "XX-16A": 1.02}
# II of each test (one a year), pressure 1800 psig; a number in brackets = BHP drop of the last step (fracture opens)
TESTS = {"XX-7": [(25, 60), (25, 0)], "XX-8B": [(26, 0), (25.5, 0), (20, 0)], "XX-17": [(24, 0), (24, 0), (29, 0), (24, 0), (24, 0), (24, 0), (19, 0)], "XX-10": [(21, 0), (21.05, 0)], "XX-12": [(22, 0), (23, 0), (22.98, 0)]}
WEL["XX-18"]["PRES"] = 2600                          # above the measured BHP: no model possible
wb["Wells"].cell(WROW["XX-18"], ks.index("PRES") + 1).value = 2600
ol, sm = wb["Operating_Limits"], wb["Stimulation"]
okey, oks, _ = keyed(val["Operating_Limits"], "OL_WELL", 43)
skey, sks, _ = keyed(val["Stimulation"], "SM_WELL", 41)
ol["C5"], ol["C6"] = FG0, H0
for i, w in enumerate(water + gas):
    for d, k in ((FG, "OL_FG"), (HM, "OL_HMAX"), (QM, "OL_QMAX")):
        if w in d: ol.cell(okey + 1 + i, oks.index(k) + 1).value = d[w]
for i, w in enumerate(water):
    if w in MINE: sm.cell(skey + 1 + i, sks.index("SM_X") + 1).value = MINE[w]
sd, r, T = wb["SRIT_Data"], 16, {}
jit = (2, -3, 1, -1, 2)
for w, L in TESTS.items():
    for t, (i, drop) in enumerate(L):
        P = []
        for k in range(5):
            q = 3000 + 1500 * k; b = 1800 + q / i + jit[(k + t) % 5] - (drop if k == 4 else 0); day = dt.datetime(2019 + t, 3, 1)
            whp = round(b - ph(WEL[w], b - 1700, 90) + fric(q, WEL[w]), 3)
            for c, v in enumerate((w, day, k + 1, q, whp, 90)): sd.cell(r, c + 1).value = v
            r += 1; P.append((q, whp + ph(WEL[w], whp, 90) - fric(q, WEL[w])))
        on = P[:4] if drop else P; n = len(on); mq, mp = st.mean(q for q, _ in on), st.mean(p for _, p in on); sxx = sum((q - mq) ** 2 for q, _ in on)
        b1 = sum((q - mq) * (p - mp) for q, p in on) / sxx; s = math.sqrt(sum((p - mp - b1 * (q - mq)) ** 2 for q, p in on) / (n - 2))
        T.setdefault(w, []).append((day, 1 / b1, {3: 3.18245, 2: 4.30265}[n - 2] * s / math.sqrt(sxx) / b1 ** 2, on[-1][1] if drop else None))
# pressure spikes on three days outside the calibration window (outlier days: they must still count)
dm = wb["Daily_Monitor"]; h3 = {c.value: c.column for c in openpyxl.load_workbook(SRC, data_only=True)["Daily_Monitor"][3] if c.value}
SPIKE = [("XX-19A", 100, 905.0, 7000), ("XX-19A", 200, 930.0, 7000), ("XX-19A", 210, 980.0, 0), ("XX-1", 300, 620.0, 9000), ("XX-3", 50, 1300.0, 24)]
for w, row, p, q in SPIKE: dm.cell(row, h3[w]).value, dm.cell(row, h3[w] + 1).value = q, p
wb["Control"]["C18"] = "XX-17"
wb.save(OUT)
tmp = OUT + ".d"; os.makedirs(tmp, exist_ok=True)
subprocess.run(["soffice", "--headless", "--norestore", f"-env:UserInstallation=file://{tmp}/prof", "--convert-to", "xlsx", "--outdir", tmp, OUT], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
v = openpyxl.load_workbook(os.path.join(tmp, os.path.basename(OUT)), data_only=True)
O, S = keyed(v["Operating_Limits"], "OL_WELL", 43)[2], keyed(v["Stimulation"], "SM_WELL", 41)[2]
raw = {w: [(r[0], r[h3[w] - 1], r[h3[w]]) for r in v["Daily_Monitor"].iter_rows(min_row=5, max_col=max(h3.values()) + 2, values_only=True) if r[0]] for w in water + gas}
start, end = WEL["XX-1"]["CAL_START"], WEL["XX-1"]["CAL_END"]

bad, n, worst = [], 0, 0.0
def near(what, got, exp, rel=1e-6, abs_=1e-6):
    global n; n += 1
    ok = got in (None, "") if exp is None else abs(got - exp) <= max(abs_, rel * abs(exp)) if isinstance(exp, (int, float)) and isinstance(got, (int, float)) else got == exp
    if not ok: bad.append((what, got, exp))


def words(what, got, exp, tol=1.01):                                          # a sentence: same words, numbers within the rounding of the model
    global n; n += 1; num = r"[+-]?\d[\d,]*\.?\d*"; f = lambda t: ([float(x.replace(",", "")) for x in re.findall(num, t)], re.sub(num, "#", t)); (a, x), (b, y) = f(str(got)), f(exp)
    if x != y or any(abs(i - j) > max(tol, 4e-4 * abs(j)) for i, j in zip(a, b)): bad.append((what, got, exp))


def allowed(i, X, g, h, qv, qm):
    c = [("fracture", i * max(0, g - X["PRES"])), ("maximum IWHP", rate(h, X, i)), ("velocity", qv)] + ([("maximum rate", qm)] if qm else [])
    by, q = min(c, key=lambda x: x[1]); return q, by, X["PRES"] + q / i - head(X) + fric(q, X), dict(c)


gains, tier = {}, {}
bars = {r[0]: (r[45], r[46]) for r in v["Operating_Limits"].iter_rows(min_row=14, max_row=28, max_col=47, values_only=True)}
EXAMPLES = {r[0] for r in v["SRIT_Data"].iter_rows(min_row=6, values_only=True) if r[0] and any(isinstance(x, str) and x.startswith("EXAMPLE") for x in r[:12])}
for w in water:
    X, o, s = WEL[w], O[w], S[w]; hist = T.get(w, [])
    qt, pt = o["OL_Q"], o["OL_H"]; g = pt + head(X) - fric(qt, X); dp = g - X["PRES"]; i = qt / dp if dp > 0 else None
    op = [t for t in hist if t[3] is not None]; typed = FG.get(w, FG0) * X["TVD_PERF"] - 14.7; fp = min(typed, op[-1][3]) if op else typed
    G, H = fp - MARGIN, HM.get(w, H0); qv = C / math.sqrt(rho(X)) * math.pi / 4 * (X["TBG_ID"] / 12) ** 2 * 86400 / 5.615; qm = QM.get(w)
    near(f"{w} BHP today", o["OL_G"], g); near(f"{w} allowed BHP", o["OL_GLIM"], G); near(f"{w} source", o["OL_SRC"], f"SRIT {op[-1][0].year}" if op and op[-1][3] < typed else "gradient"); near(f"{w} max IWHP", o["OL_HLIM"], H)
    days = [(d, p > H, p + head(X) - fric(q, X) > G) for d, q, p in raw[w] if isinstance(q, (int, float)) and q > 0 and isinstance(p, (int, float))]
    near(f"{w} days above IWHP", o["OL_NH"], sum(a for _, a, _ in days)); near(f"{w} days above BHP", o["OL_NG"], sum(b for *_, b in days) if i or dp <= 0 else None)
    near(f"{w} last day", o["OL_LAST"], max((d for d, a, b in days if a or b), default=None)); near(f"{w} velocity", o["OL_QV"], qv)
    near(f"{w} fracture pressure", o["OL_FP"], fp); near(f"{w} gradient today", o["OL_GR"], (g + 14.7) / X["TVD_PERF"]); near(f"{w} test with an opening", (o["OL_SD"] if o["OL_SD"] not in (0, dt.time(0)) else None, o["OL_SP"] or None) if not op else o["OL_SD"], (None, None) if not op else op[-1][0])
    if op: near(f"{w} held without opening", o["OL_SP"], op[-1][3])
    near(f"{w} runs", (o["OL_STATE"], s["SM_STATE"]), ("NOT RUN", "NOT RUN")); near(f"{w} rate for the job", s["SM_Q0"], qt); near(f"{w} chart, today", bars[w][0], qt)
    if not i: words(f"{w} advice", o["OL_DO"], "No calibrated II: check the test point and Pres on Calibration"); near(f"{w} chart, allowed", bars[w][1], 0)
    if not i: near(f"{w} status", o["OL_STATUS"], "NO MODEL"); near(f"{w} decision", s["SM_DEC"], "NO MODEL"); near(f"{w} no rate", o["OL_QA"], None); continue
    q, by, h, each = allowed(i, X, G, H, qv, qm)
    stat = "CHECK LIMITS" if G <= X["PRES"] else "ABOVE LIMIT" if g > G or pt > H or qt > min(qv, qm or 9e9) else "OK"
    near(f"{w} status", o["OL_STATUS"], stat); near(f"{w} allowed rate", o["OL_QA"], q, 2e-4); near(f"{w} limited by", o["OL_BY"], by); near(f"{w} allowed IWHP", o["OL_HA"], h, abs_=.15)
    near(f"{w} rate at max IWHP", o["OL_QH"], each["maximum IWHP"], 2e-4); near(f"{w} rate at fracture", o["OL_QF"], each["fracture"]); near(f"{w} allowed BHP reached", o["OL_GA"], X["PRES"] + q / i, abs_=.15)
    near(f"{w} rate left", o["OL_DQ"], q - qt, abs_=2.5); near(f"{w} IWHP left", o["OL_DH"], h - pt, abs_=.15)
    near(f"{w} IWHP at the fracture limit", o["OL_HF"], X["PRES"] + each["fracture"] / i - head(X) + (fric(each["fracture"], X) if each["fracture"] else 0), abs_=.15); near(f"{w} lowest rate limit", o["OL_QLIM"], min(qv, qm or 9e9)); near(f"{w} gradient, IWHP first", o["OL_GN"], (X["PRES"] + each["maximum IWHP"] / i + MARGIN + 14.7) / X["TVD_PERF"], 2e-4)
    near(f"{w} chart, allowed", bars[w][1], q, 2e-4); near(f"{w} allowed rate for the job", s["SM_QA"], q, 2e-4)
    words(f"{w} advice", o["OL_DO"], "The well could not inject within these limits: check them and Wells!PRES" if stat == "CHECK LIMITS" else
          (f"BHP is {g - G:.0f} psi above the allowed BHP" if g > G else f"IWHP is {pt - H:.0f} psi above the maximum" if pt > H else "Rate is above the maximum rate" if qm and qt > qm else "Velocity is above the erosional limit") + f": reduce IWHP to {h:.0f}" if stat == "ABOVE LIMIT" else
          f"At its limit ({by})" if h - pt < 1 else f"IWHP can go to {h:.0f} (+{q - qt:,.0f} bbl/d), then {by} limits", 3)
    worst = max(worst, abs(o["OL_QH"] / each["maximum IWHP"] - 1))
    # stimulation: evidence, ratio, rates
    II = [t[1] for t in hist]; L = math.log(X["RE"] / X["RW"]) - .75; skin = X["PERM"] * X["HEIGHT"] / (141.2 * X["BW"] * X["MU_W"] * i) - L; ratio, ev = 1.0, "NONE"
    if len(II) >= 2:
        ref = sorted(II)[-2 if len(II) > 5 else -1]; pr = hist[II.index(ref)][2]; clear = ref - II[-1] > math.hypot(pr, hist[-1][2])
        near(f"{w} reference", s["SM_IB"], ref, 1e-5); near(f"{w} lost", s["SM_LOSS"], II[-1] / ref - 1, abs_=1e-5); near(f"{w} clear", s["SM_CLEAR"], "YES" if clear else "no"); near(f"{w} ref date", s["SM_DB"], hist[II.index(ref)][0])
    else: clear = False
    if w in MINE: ratio, ev = MINE[w], "YOUR VALUE"
    elif clear: ratio, ev = ref / II[-1], "SRIT LOSS"
    elif (L + skin) / (L + SKIN) > 1: ratio, ev = (L + skin) / (L + SKIN), "SKIN ONLY"
    near(f"{w} latest test", (s["SM_DL"] or None, None if not II else abs(s["SM_IL"] / II[-1] - 1) < 1e-5), (hist[-1][0], True) if II else (None, None)); near(f"{w} skin ratio", s["SM_SX"], (L + skin) / (L + SKIN), 1e-5); near(f"{w} II today", s["SM_II"], i)
    words(f"{w} why", s["SM_WHY"], "Your own estimate" if ev == "YOUR VALUE" else f"SRIT {hist[II.index(ref)][0].year}: II {ref:.1f}; SRIT {hist[-1][0].year}: II {II[-1]:.1f}. Job assumed to bring it back" if ev == "SRIT LOSS" else
          ("EXAMPLE tests ignored; " if w in EXAMPLES else "SRITs show no clear loss; " if len(II) >= 2 else "No two SRITs to compare; ") + f"skin {skin:.1f} from k and h on Wells", .11)
    near(f"{w} tests", s["SM_N"], len(II)); near(f"{w} skin", s["SM_S"], skin, abs_=1e-5); near(f"{w} evidence", s["SM_EV"], ev); near(f"{w} ratio", s["SM_R"], ratio, 1e-5); near(f"{w} II after", s["SM_IA"], i * ratio, 1e-5)
    q1 = rate(pt, X, i * ratio); near(f"{w} gain today's IWHP", s["SM_G0"], q1 - qt, abs_=2.5); near(f"{w} rate today's IWHP", s["SM_Q1"], q1, 2e-4)
    qb, by2, h2, _ = allowed(i * ratio, X, G, H, qv, qm)
    near(f"{w} after job", s["SM_QB"], qb, 2e-4); near(f"{w} after limited by", s["SM_BY"], by2); near(f"{w} IWHP after", s["SM_HB"], h2, abs_=.2); near(f"{w} pressure adds", s["SM_GP"], q - qt, abs_=2.5); near(f"{w} job adds", s["SM_GS"], qb - q, abs_=4)
    dec = "NO DAMAGE SEEN" if ratio <= 1 else "CHECK LIMITS" if stat == "CHECK LIMITS" else ("POSSIBLE" if ev == "SKIN ONLY" else "CANDIDATE") if qb - q >= SMALL else "NO GAIN"
    near(f"{w} decision", s["SM_DEC"], dec)
    if dec in ("CANDIDATE", "POSSIBLE"): gains[w], tier[w] = qb - q, dec
for w, h in (("XX-3", 1190), ("XX-4", 1400)): near(f"{w} last day above its maximum", O[w]["OL_LAST"], max((d for d, q, p in raw[w] if isinstance(q, (int, float)) and q > 0 and isinstance(p, (int, float)) and p > h), default=None))
near("XX-3 status", (O["XX-3"]["OL_STATUS"], O["XX-3"]["OL_NH"]), ("ABOVE LIMIT", sum(1 for _, q, p in raw["XX-3"] if q and p and p > 1190))); near("XX-4 status (equation of state: see check_acidgas.py)", (O["XX-4"]["OL_STATUS"], O["XX-4"]["OL_BY"], O["XX-4"]["OL_HA"]), ("OK", "maximum IWHP", 1400)); near("XX-4 allowed BHP", O["XX-4"]["OL_GLIM"], .75 * 6500 - 14.7 - 100)
top = [r for r in v["Stimulation"].iter_rows(min_row=11, max_row=23, max_col=15, values_only=True)]; order = sorted(gains, key=lambda w: (tier[w] != "CANDIDATE", -gains[w])); total = 0
for k, w in enumerate(order):
    total += gains[w]; near(f"rank {k + 1}", (top[k][0], top[k][1], top[k][2]), (w, tier[w], k + 1)); near(f"rank {k + 1} adding up", top[k][6], total, abs_=20)
near("others have no rank", {r[2] for r in top[len(order):]} <= {None, ""}, True); near("every well once", sorted(r[0] for r in top), sorted(water))
for r in v["Stimulation"].iter_rows(min_row=11, max_row=23, max_col=48, values_only=True):       # the ranked list repeats the table by well; bars: today (or what is allowed, if less), pressure, job
    w, s, o = r[0], S[r[0]], O[r[0]]; near(f"ranked {w}", r[7:9] + r[9:15] + (r[4], r[3]), tuple(s[k] for k in ("SM_Q0", "SM_GP", "SM_QB", "SM_HB", "SM_BY", "SM_II", "SM_IA", "SM_G0", "SM_GS", "SM_EV")))
    a = o["OL_QA"]; near(f"ranked {w} bars", tuple(round(x, 3) for x in r[45:48]), tuple(round(x, 3) for x in ((min(s["SM_Q0"], a), max(0, a - s["SM_Q0"]), max(0, s["SM_GS"])) if isinstance(a, (int, float)) else (s["SM_Q0"], 0, 0))))
    dec, small = s["SM_DEC"], f"{s['SM_GP'] or 0:,.0f}"; near(f"ranked {w} decision", r[1], dec)
    words(f"ranked {w} advice", r[5], (f"Above its limit today: first reduce IWHP to {o['OL_HA']:.0f}" if o["OL_STATUS"] == "ABOVE LIMIT" else f"First raise IWHP to {o['OL_HA']:.0f} (+{small} bbl/d, no job)" if s["SM_GP"] >= SMALL else "Little left from pressure: the job is what adds rate") + ("; confirm skin with a fall-off test" if dec == "POSSIBLE" else "") if dec in ("CANDIDATE", "POSSIBLE") else
          {"NO GAIN": f"The job adds only {s['SM_GS'] or 0:,.0f} bbl/d: {s['SM_BY']} limits", "LIMITS MISSING": "Fill in Operating_Limits first", "NO DAMAGE SEEN": "Nothing to remove: no job"}.get(dec, r[5]))
# envelope chart of the selected well
ol = v["Operating_Limits"]; w = "XX-17"; X, o = WEL[w], O[w]; etop = next(c.row for c in ol["AW"] if c.value == "IWHP"); i = o["OL_Q"] / (o["OL_G"] - X["PRES"]); pts = [(ol.cell(etop + 1 + k, 49).value, ol.cell(etop + 1 + k, 50).value) for k in range(21)]
near("envelope well", next(c.value for c in ol["H"] if c.value == w), w); near("envelope last rate", pts[-1][1], 1.15 * max(x for x in (o["OL_QF"], o["OL_QH"], o["OL_Q"]) if x), 1e-6)
near("envelope starts at IWHP 0 or at rate 0", abs(pts[0][0]) < 15 or pts[0][1] == 0 and pts[0][0] > 0, True)
for k, (p, q) in enumerate(pts): near(f"envelope {k}", p, X["PRES"] + q / i - head(X) + (fric(q, X) if q > 0 else 0), abs_=1e-3); near(f"envelope rate {k}", q, pts[0][1] + k / 20 * (pts[-1][1] - pts[0][1]))
at = lambda c, k: ol.cell(etop + 1 + k, c).value
near("envelope fracture line", (at(51, 0), at(52, 0), at(51, 1), at(52, 1)), (o["OL_HF"], 0, o["OL_HF"], pts[-1][1])); near("envelope IWHP line", (at(53, 0), at(54, 0), at(53, 1), at(54, 1)), (o["OL_HLIM"], 0, o["OL_HLIM"], pts[-1][1]))
near("envelope today", (at(55, 0), at(56, 0)), (o["OL_H"], o["OL_Q"])); near("envelope allowed", (at(57, 0), at(58, 0)), (o["OL_HA"], o["OL_QA"]))
wi = {r[0]: r for r in v["What_If"].iter_rows(min_row=10, max_row=22, max_col=12, values_only=True)}
for w in water: near(f"What_If {w}", wi[w][11], O[w]["OL_HA"] or O[w]["OL_HLIM"])
# charts: categories and values must cover the same rows (a header one row too high shifts every bar)
from openpyxl.utils import range_boundaries
span = lambda ref: range_boundaries(ref.split("!")[1].replace("$", ""))
charts = 0
for ws in openpyxl.load_workbook(SRC).worksheets:
    for ch in ws._charts:
        for se in ch.series:
            c_ = getattr(se, "cat", None) or getattr(se, "xVal", None); v_ = se.val if getattr(se, "cat", None) is not None else getattr(se, "yVal", None)
            if c_ is None or v_ is None: continue
            a, b = span((c_.numRef or c_.strRef).f), span(v_.numRef.f); charts += 1
            near(f"chart on {ws.title}: {v_.numRef.f} against {(c_.numRef or c_.strRef).f}", (a[1], a[3]) == (b[1], b[3]) or (a[0], a[2]) == (b[0], b[2]) and a[1] == a[3], True)
print(f"  {charts} chart series: categories and values aligned")
err = [(nm, c.coordinate) for nm, mc in (("Operating_Limits", 42), ("Stimulation", 48), ("What_If", 17)) for r in v[nm].iter_rows(max_col=mc) for c in r if isinstance(c.value, str) and c.value[:2] in ("#D", "#V", "#R", "#N")]
near("formula errors", err[:3], [])
used = {O[w]["OL_BY"] for w in water if O[w]["OL_BY"]}; near("every limit governs a well", used, {"fracture", "maximum IWHP", "velocity", "maximum rate"})
for w in water + gas: print(f"  {w:7}{str(O[w]['OL_STATUS']):15}{O[w]['OL_DO']}")
for r in top: print("  ", r[0], "|", r[1], "|", r[2], "|", r[3], "|", r[4] if not isinstance(r[4], float) else round(r[4]), "|", r[5])
for b in bad[:20]: print("  DIFF", b)
print(f"check_limits: {n} values compared, {len(bad)} different; rate at max IWHP within {100 * worst:.4f} % of the exact solution")
sys.exit(1 if bad else 0)

"""Inputs as people really leave them: missing, text, long decimals, a time of day, an example test next to a real one. Two filled COPIES are calculated and compared with plain Python.
Usage: python3 tests/check_inputs.py <workbook.xlsx> <work folder>
"""
import sys, os, re, subprocess, datetime as dt
import numpy as np, openpyxl

SRC, WORK = sys.argv[1:3]; os.makedirs(WORK, exist_ok=True)
N = [0, 0]
def near(name, a, b, rel=1e-6, abs_=1e-6):
    a, b = (None if x == "" else x for x in (a, b))
    ok = a == b or (isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) <= max(abs_, rel * abs(b)))
    N[0] += 1; N[1] += not ok
    if not ok: print(f"  DIFFERENT {name}: workbook {a!r}, expected {b!r}")
def calc(wb, name):
    p = os.path.join(WORK, name); wb.save(p); d = p + ".d"; os.makedirs(d, exist_ok=True)
    subprocess.run(["soffice", "--headless", "--norestore", f"-env:UserInstallation=file://{d}/prof", "--convert-to", "xlsx", "--outdir", d, p], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=400)
    return openpyxl.load_workbook(os.path.join(d, name), data_only=True)
def table(ws, key, n=60, w=60):
    k = next(c.row for c in ws["A"] if c.value == key); K = [ws.cell(k, c).value for c in range(1, w)]
    return {ws.cell(r, 1).value: {a: ws.cell(r, i + 1).value for i, a in enumerate(K) if a} for r in range(k + 1, k + 1 + n) if ws.cell(r, 1).value}
def errors(v):
    out = {}
    for ws in v:
        for q in ws.iter_rows():
            for c in q:
                if isinstance(c.value, str) and re.fullmatch(r"#(VALUE!|DIV/0!|NAME\?|REF!|NUM!|NULL!)|Err:\d+", c.value): out.setdefault(ws.title, []).append(c.coordinate + c.value)
    return {k: x[:6] for k, x in out.items()}
def wells(wb):
    ws = wb["Wells"]; K = {c.value: c.column for c in ws[5]}
    return ws, K, {ws.cell(r, 2).value or "": r for r in range(6, 21)}


# ================================================================ 1. missing and impossible inputs, one kind per well
wb = openpyxl.load_workbook(SRC); ws, K, W = wells(wb); base = openpyxl.load_workbook(SRC, data_only=True)
nm = {r: base["Wells"].cell(r, 2).value for r in range(6, 21)}; W = {v: k for k, v in nm.items()}; names = list(W)
flow = {"FRIC_MULT": "friction multiplier", "MD_PERF": "MD", "TVD_PERF": "TVD", "TBG_ID": "tubing ID", "TBG_ROUGH": "roughness", "SAL_PPM": "salinity", "MU_W": "viscosity"}
put = lambda w, k, v: ws.cell(W[w], K[k]).__setattr__("value", v)
put(names[0], "PRES", None)
for w, k in zip(names[1:8], flow): put(w, k, None)
put(names[8], "PERM", None); put(names[9], "HEIGHT", None); put(names[10], "PRES", "1900 psi"); put(names[11], "MD_PERF", 3500)
dm = wb["Daily_Monitor"]; h3 = {base["Daily_Monitor"].cell(3, c).value: c for c in range(2, 200) if base["Daily_Monitor"].cell(3, c).value}
for r in range(5, 1101): dm.cell(r, h3[names[12]]).value = None                                # never injected
put(names[14], "GAS_SG", None); put(names[14], "WHT", None)
ol = wb["Operating_Limits"]; ok_ = next(c.row for c in ol["A"] if c.value == "OL_WELL"); g_ = [ol.cell(ok_, c).value for c in range(1, 45)]
ol["C5"] = .7                                                                                    # typed fracture gradient: a well without Pres must not win the ranking
gs = wb["AG_SRIT_Data"]; r_ = next(r for r in range(6, 200) if not gs.cell(r, 1).value)          # gas test row with text, switched off
for c, v in enumerate((names[14], dt.datetime(2026, 9, 1), 1, 20, "n/a", 95, "N"), 1): gs.cell(r_, c).value = v
wb["Control"]["C18"] = names[0]; v = calc(wb, "missing.xlsx")
C = table(v["Calibration"], "WELL"); B = table(base["Calibration"], "WELL"); E = table(v["Early_Warning"], "EW_WELL", 13); S = table(v["Stimulation"], next(c.value for c in v["Stimulation"]["A"] if c.value and str(c.value).endswith("_WELL")), 13)
near("missing inputs: no formula error on any sheet", errors(v), {})
miss = {nm[r]: v["Wells"].cell(r, K["MISSING"]).value or "" for r in range(6, 21)}
want = {names[0]: "Pres", **{w: t for w, t in zip(names[1:8], flow.values())}, names[8]: "k", names[9]: "h", names[10]: "Pres", names[11]: "MD smaller than TVD", names[12]: "", names[13]: "", names[14]: "injection temp, gas gravity"}
for w in names: near(f"{w}: named on Wells", miss[w], want[w])
for w in [names[0], names[10], *names[1:8]]:
    near(f"{w}: no II, no skin, no PI for PROSPER from incomplete inputs", (C[w]["II_CAL"], C[w]["SKIN_IMPL"], C[w]["PI_PUSH"]) if C[w]["II_CAL"] != "" else (None,) * 3, (None,) * 3)
    near(f"{w}: Early_Warning says what is missing", (E[w]["EW_STATUS"], E[w]["EW_DO"]), ("NO MODEL", "Missing on Wells: " + want[w])); near(f"{w}: no II in Early_Warning", E[w]["EW_II"], None)
for w in names[1:8]: near(f"{w}: no BHP either", (C[w]["PWF_TEST"] or None, C[w]["PH"] or None), (None, None))
for w in (names[8], names[9]): near(f"{w}: II as before, but no skin without k and h", (round(C[w]["II_CAL"], 6), C[w]["SKIN_IMPL"] or None, C[w]["II_THEORY"] or None), (round(B[w]["II_CAL"], 6), None, None))
near("never injected: said so", (E[names[12]]["EW_STATUS"], E[names[12]]["EW_DO"]), ("NO RECENT DATA", "No valid injection day in the whole history"))
k0 = list(next(iter(S.values())))
for w in (names[0], names[8], names[9], names[10]): print(f"  Stimulation {w}: " + "; ".join(str(S[w][k]) for k in k0[:8]))
near("no job recommended or refused without its inputs", [S[w][k0[1]] for w in (names[0], names[8], names[9], names[10])], ["NO MODEL", "NOT KNOWN", "NOT KNOWN", "NO MODEL"])
sn = v["Sensitivity"]; near("Sensitivity of a well without Pres: no line, no operating point, reason given", (sn["I10"].value, sn["E41"].value or None, "missing on Wells: Pres" in str(sn["A18"].value)), ("#N/A", None, True))
G = [r for r in v["AG_SRIT"].iter_rows(values_only=True)]; G0 = [r for r in base["AG_SRIT"].iter_rows(values_only=True)]
gk = next(i for i, r in enumerate(G) if r[0] == "AT_WELL"); ix = {k: i for i, k in enumerate(G[gk]) if k}
near("gas test: a text in a row that is not used does not disable another well's tests", [(r[ix["AT_RESULT"]], r[ix["AT_HMIN"]], r[ix["AT_QMAX"]]) for r in G[gk + 2:gk + 3]], [(r[ix["AT_RESULT"]], r[ix["AT_HMIN"]], r[ix["AT_QMAX"]]) for r in G0[gk + 2:gk + 3]])

# ================================================================ 2. step-rate tests: long decimals, time of day, example next to real
wb = openpyxl.load_workbook(SRC); sd = wb["SRIT_Data"]; sk = [c.value for c in sd[5]]; col = {k: i + 1 for i, k in enumerate(sk) if k}
r = next(r for r in range(6, 400) if not sd.cell(r, 1).value)
exw = [sd.cell(q, 1).value for q in range(6, r)]; print("  example tests of:", sorted(set(exw)))
a, b, c_, e_ = names[3], names[4], names[5], exw[0]
R0, P0 = [3200, 4700, 6300, 7800, 9900], [205, 302, 404, 480, 560]
def add(w, rates, whps, day, clock=0):
    global r
    for i, (q, p) in enumerate(zip(rates, whps)):
        for k, x in (("SD_WELL", w), ("SD_DATE", day + dt.timedelta(hours=clock * (i + 1))), ("SD_STEP", i + 1), ("SD_RATE", q), ("SD_WHP", p), ("SD_WHT", 95), ("SD_USE", "Y")): sd.cell(r, col[k]).value = x
        r += 1
D = dt.datetime(2025, 9, 1)
add(a, [q + 2 / 3 for q in R0], P0, D)                      # averages of three readings
add(b, [round(q + 2 / 3, 1) for q in R0], P0, D)            # the same, rounded to 0.1
add(c_, [round(q + 2 / 3, 1) for q in R0], P0, D, 2)        # the same, every step with its own time of day
add(e_, [3000, 4500, 6000, 7500], [190, 262, 336, 412], dt.datetime(2024, 5, 1))      # a real test OLDER than the example test
X = [q for q in R0]; add(names[6], [5000 + 1 / 3] * 2 + X[2:], [205, 206, 300, 410, 520], D)       # two steps at the same long rate
# one step a day (usual on site), shut-in rows between them, the next test 53 days later, everything typed in mixed order
g_ = names[7]; day7 = [(D + dt.timedelta(k), k + 1, q, p) for k, (q, p) in enumerate(zip(R0[::-1], P0[::-1]))] + [(D + dt.timedelta(57 + k), k + 1, q, p - 5) for k, (q, p) in enumerate(zip(R0, P0))]
for d, k, q, p in [day7[i] for i in (2, 0, 7, 4, 1, 9, 3, 5, 8, 6)] + [(None, 0, 0, 180), (D + dt.timedelta(5), 0, 0, 181)]:
    for key, x in (("SD_WELL", g_), ("SD_DATE", d), ("SD_STEP", k), ("SD_RATE", q), ("SD_WHP", p), ("SD_WHT", 95), ("SD_USE", "Y")): sd.cell(r, col[key]).value = x
    r += 1
wsv, K2, _ = wells(wb)
for w in (b, c_):                                           # same inputs as well a, so that the three tests must agree
    for k in ("PRES", "MD_PERF", "TVD_PERF", "TBG_MD", "TBG_ID", "SAL_PPM", "WHT"): wsv.cell(W[w], K2[k]).value = wsv.cell(W[a], K2[k]).value
    cols = [h3[a] + i for i in range(3)]
    for q in range(5, 1101):
        for i in range(3): wb["Daily_Monitor"].cell(q, h3[w] + i).value = wb["Daily_Monitor"].cell(q, h3[a] + i).value
wb["Operating_Limits"]["C5"] = None; v = calc(wb, "srit.xlsx")
near("step-rate cases: no formula error on any sheet", errors(v), {})
sv = [dict(zip(sk, q)) for q in v["SRIT_Data"].iter_rows(min_row=6, max_row=r - 1, values_only=True)]
T = [q for q in v["SRIT_Analysis"].iter_rows(values_only=True)]; tk = next(i for i, q in enumerate(T) if q[0] == "ST_WELL"); TT = [dict(zip(T[tk], q)) for q in T[tk + 1:tk + 60] if q[0]]
tst = lambda w, d: next(t for t in TT if t["ST_WELL"] == w and t["ST_DATE"].date() == d.date())
steps = lambda w, d: sorted((s for s in sv if s["SD_WELL"] == w and s["SD_DATE"].date() == d.date()), key=lambda s: s["SD_RATE"])
for w in (a, b, c_):
    s = steps(w, D); t = tst(w, D); near(f"{w}: five steps, one test", (len({x['SD_TEST'] for x in s}), t["ST_N"]), (1, 5)); near(f"{w}: friction part", t["ST_FS"], (lambda y: (y[1]["SD_DPF"] - y[0]["SD_DPF"]) / (y[1]["SD_DPF"] - y[0]["SD_DPF"] + (y[1]["SD_RATE"] - y[0]["SD_RATE"]) / t["ST_II"]))([[x for x in s if x["SD_STATUS"] == "fit"][i] for i in (0, -1)]), 1e-6)
    q, p = np.array([x["SD_RATE"] for x in s]), np.array([x["SD_PWF"] for x in s]); n = 5
    for i in range(3, 5):                                    # independent rule: a step more than B5 below the line of all lower steps opens the fracture
        g, h = np.polyfit(q[:i], p[:i], 1)
        near(f"{w}: line of the lower steps {i + 1}", s[i]["SD_LINE"], h + g * q[i], 1e-9)
        if p[i] < h + g * q[i] - v["SRIT_Analysis"]["B5"].value: n = i; break
    near(f"{w}: steps above the opening", [x["SD_STATUS"] for x in s], ["fit"] * n + ["above fracture"] * (5 - n)); g, h = np.polyfit(q[:n], p[:n], 1)
    near(f"{w}: II", t["ST_II"], 1 / g); near(f"{w}: reservoir pressure", t["ST_PRES"], h, 1e-6); near(f"{w}: order of the steps", [round(x["SD_ORD"] - x["SD_TEST"] * 100) for x in s], [1, 2, 3, 4, 5]); near(f"{w}: highest rate", t["ST_QMAX"], q[-1])
    print(f"  {w}: II {t['ST_II']:.2f}, reservoir pressure {t['ST_PRES']:.0f}, opened between {t['ST_FLO']:.0f} and {t['ST_FHI']:.0f} psig")
near("long decimals and a time of day change nothing", [round(tst(w, D)["ST_II"], 2) for w in (b, c_)], [round(tst(a, D)["ST_II"], 2)] * 2)
s = steps(names[6], D); near("two steps at the same long rate keep their own place", sorted(round(x["SD_ORD"] - x["SD_TEST"] * 100) for x in s), [1, 2, 3, 4, 5])
A = {q[0]: q for q in T[:tk - 3] if q[0] in names}
G7 = [t for t in TT if t["ST_WELL"] == g_]; near(f"{g_}: one step a day, two tests 53 days apart", ([t["ST_N"] for t in G7], len({round(t["ST_II"], 3) for t in G7}), A[g_][1]), ([5, 5], 1, 2))
near(f"{g_}: shut-in rows are named and start no test", [(s["SD_STATUS"], s["SD_TEST"] or None) for s in sv if s["SD_WELL"] == g_ and s["SD_RATE"] == 0], [("shut-in", None)] * 2)
near(f"{g_}: friction part of the pressure rise", all(0 < t["ST_FS"] < .5 for t in G7), True)
near(f"{e_}: the real test counts, not the newer example", (A[e_][2].date(), A[e_][3] in ("GOOD", "WEAK"), A[e_][1], A[e_][8] or None), (dt.date(2024, 5, 1), True, 1, None))
near("example tests of wells without a real test still shown as EXAMPLE", all(A[w][3] == "EXAMPLE" for w in set(exw) - {e_}), True)
print(f"check_inputs: {N[0]} values compared, {N[1]} different"); sys.exit(N[1] > 0)

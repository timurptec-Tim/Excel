"""Step-rate test files (one row per step: well, date, test ID, step, m3/hr, bar, degC; rate 0 = shut-in) pasted into SRIT_Data of a COPY, and every test compared with plain Python.
Usage: python3 -I tests/check_srit_files.py <workbook.xlsx> <work folder> <file.xlsx> [<file.xlsx> ...]
[env RLIC_TUBING=<ID in inches>: the same tests with another tubing on Wells]
Units are converted as a user would: m3/hr x 150.955 = bbl/d, bar x 14.5038 = psig, degC -> degF. Row order and text dates stay as they are in the file.
"""
import sys, os, re, math, subprocess, datetime as dt, statistics as st
from collections import defaultdict
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from water import rho

SRC, WORK, FILES = sys.argv[1], sys.argv[2], sys.argv[3:]; os.makedirs(WORK, exist_ok=True)
N = [0, 0]; T95 = {1: 12.7062, 2: 4.30265, 3: 3.18245, 4: 2.77645, 5: 2.57058, 6: 2.44691}
def near(name, a, b, rel=1e-6, abs_=1e-6):
    a = None if a == "" else a; ok = a == b or (isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) <= max(abs_, rel * abs(b)))
    N[0] += 1; N[1] += not ok
    if not ok: print(f"  DIFFERENT {name}: workbook {a!r}, expected {b!r}")
def day(v):
    if isinstance(v, dt.datetime): return v
    for f in ("%d/%m/%Y", "%Y-%m-%d"):
        try: return dt.datetime.strptime(str(v).strip(), f)
        except ValueError: pass
COL = dict(well="^Well", date="Date$", id=r"Test.ID", step="Step No|Test No|Rate_No", m3="m3/hr", bar="bar", tht="THT")
def read(path):
    for ws in openpyxl.load_workbook(path, data_only=True):
        H = [str(c.value or "").strip() for c in ws[1]]; ix = {}
        for i, h in enumerate(H):
            for k, p in COL.items():
                if k not in ix and re.search(p, h): ix[k] = i; break
        for r in ws.iter_rows(min_row=2, values_only=True):
            if r[ix["well"]]: yield {k: r[i] for k, i in ix.items()}


base = openpyxl.load_workbook(SRC, data_only=True); ws = base["Wells"]; k = [c.value for c in ws[5]]; WEL = {q[1]: dict(zip(k, q)) for q in ws.iter_rows(min_row=6, max_row=20, values_only=True)}
TUB = float(os.environ.get("RLIC_TUBING", 0))
for x in WEL.values():
    if TUB and "WATER" in str(x["TYPE"]): x["TBG_ID"] = TUB
ck = [c.value for c in base["Calibration"][5]]; CAL = {q[0]: dict(zip(ck, q)) for q in base["Calibration"].iter_rows(min_row=6, max_row=20, values_only=True)}
def name(w):                                                                     # RLIC-007, RLIC-8, RLIC-15 ... -> XX-7, XX-8B, XX-15A
    a, b = re.match(r"RLIC-0*(\d+)([A-Z]?)$", w.strip().upper()).groups(); m = [x for x in WEL if re.fullmatch(rf"XX-{a}{b or '[A-Z]?'}", x)]
    return m[0] if m and "WATER" in WEL[m[0]]["TYPE"] else "XX-" + a + b
def head(X, whp, t): return rho(X, whp, t) / 144 * X["TVD_PERF"]
def fric(q, X):
    d, dens = X["TBG_ID"], rho(X, CAL[X["WELL"]]["TEST_WHP"]); v = q * 5.615 / 86400 / (math.pi / 4 * (d / 12) ** 2); re_ = 1488 * dens * v * (d / 12) / X["MU_W"]
    return X["FRIC_MULT"] * .25 / math.log10(X["TBG_ROUGH"] / (3.7 * d) + 5.74 / re_ ** .9) ** 2 * (X["MD_PERF"] / (d / 12)) * dens * v * v / (2 * 32.174) / 144


for path in FILES:
    R = list(read(path)); wb = openpyxl.load_workbook(SRC); sd = wb["SRIT_Data"]
    for r in range(6, 19 if TUB else 6): wb["Wells"].cell(r, k.index("TBG_ID") + 1).value = TUB
    for r in range(6, 30):
        for c in range(1, 11): sd.cell(r, c).value = None
    for i, x in enumerate(R):                                                    # exactly what is in the file, in its order
        d = day(x["date"]); q = x["m3"]; vals = [name(x["well"]), d, x["step"], None if q is None else q * 150.955, x["bar"] * 14.5038, None if x.get("tht") is None else x["tht"] * 1.8 + 32]
        for c, v in enumerate(vals, 1): sd.cell(6 + i, c).value = v
        sd.cell(6 + i, 9).value = x["id"]
    out = os.path.join(WORK, os.path.basename(path)); wb.save(out); od = out + ".d"; os.makedirs(od, exist_ok=True)
    subprocess.run(["soffice", "--headless", "--norestore", f"-env:UserInstallation=file://{od}/prof", "--convert-to", "xlsx", "--outdir", od, out], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=400)
    v = openpyxl.load_workbook(os.path.join(od, os.path.basename(out)), data_only=True); sk = [c.value for c in v["SRIT_Data"][5]]; S = [dict(zip(sk, q)) for q in v["SRIT_Data"].iter_rows(min_row=6, max_row=5 + len(R), values_only=True)]
    A = list(v["SRIT_Analysis"].iter_rows(values_only=True)); tk = next(i for i, q in enumerate(A) if q[0] == "ST_WELL"); T = {q[2]: dict(zip(A[tk], q)) for q in A[tk + 1:tk + 401] if q[0]}; flag, gap, good, part = (v["SRIT_Analysis"][c].value for c in ("B5", "B10", "B6", "B11"))
    G = defaultdict(list)                                                        # tests as the FILE names them
    for x, s in zip(R, S):
        w = s["SD_WELL"]
        if not x["m3"]: near(f"{w} {x['id']} shut-in row", (s["SD_STATUS"], s["SD_TEST"] or None), ("shut-in", None)); continue
        if w not in WEL: near(f"{w} not in the workbook", s["SD_STATUS"], "CHECK ROW"); continue
        X = WEL[w]; q, p = x["m3"] * 150.955, x["bar"] * 14.5038; t = None if x.get("tht") is None else x["tht"] * 1.8 + 32; bh = p + head(X, p, t) - fric(q, X)
        near(f"{w} {x['id']} step {x['step']} BHP", s["SD_PWF"], bh, abs_=.02); G[w, x["id"]].append((q, p, bh, s, day(x["date"])))
    res = defaultdict(int); two = 0
    for (w, i), L in G.items():
        nos = sorted({z[3]["SD_TEST"] for z in L}); dates = sorted(z[4] for z in L)
        if any((b - a).days > gap for a, b in zip(dates, dates[1:])): two += 1; near(f"{w} {i}: a step with a date far away is not mixed in", len(nos) > 1, True); print(f"  {w} {i}: dates {', '.join(f'{z:%d-%b-%Y}' for z in dates)} -> {len(nos)} tests"); continue
        near(f"{w} {i}: its {len(L)} steps form one test", len(nos), 1); t = T[nos[0]]; near(f"{w} {i}: and only its own", t["ST_N"], len(L)); L.sort(key=lambda z: z[0]); n = len(L)
        for m in range(3, len(L)):
            x, y = [z[0] for z in L[:m]], [z[2] for z in L[:m]]; g = st.linear_regression(x, y)
            if L[m][2] < g.intercept + g.slope * L[m][0] - flag: n = m; break
        near(f"{w} {i}: steps on the line", t["ST_NFIT"], n)
        if n < 3: near(f"{w} {i} result", (t["ST_RESULT"], t["ST_II"] or None), ("TOO FEW STEPS", None)); res["TOO FEW STEPS"] += 1; continue
        x, y = [z[0] for z in L[:n]], [z[2] for z in L[:n]]; g = st.linear_regression(x, y); sse = sum((b - g.intercept - g.slope * a) ** 2 for a, b in zip(x, y)); s = math.sqrt(sse / (n - 2)); mx = st.mean(x); sxx = sum((a - mx) ** 2 for a in x)
        dF = fric(x[-1], WEL[w]) - fric(x[0], WEL[w]); rise = dF + g.slope * (x[-1] - x[0]); fs = min(1, dF / rise) if rise > 0 else None; near(f"{w} {i} friction part", t["ST_FS"], fs, 1e-4, 1e-4); res[t["ST_RESULT"]] += 1
        exp = "MOSTLY FRICTION" if (fs or 0) > part else "NOT POSSIBLE" if g.slope <= 0 else None
        if g.slope <= 0: near(f"{w} {i} result", (t["ST_RESULT"], t["ST_II"] or None, t["ST_OKD"]), (exp, None, 0)); continue
        near(f"{w} {i} II", t["ST_II"], 1 / g.slope, 2e-4); near(f"{w} {i} reservoir pressure", t["ST_PRES"], g.intercept, abs_=.03); pm = T95[n - 2] * s * math.sqrt(1 / n + mx * mx / sxx); near(f"{w} {i} +-", t["ST_PRPM"], pm, 2e-3, .05)
        near(f"{w} {i} II +-", t["ST_IIPM"], T95[n - 2] * s / math.sqrt(sxx) / g.slope ** 2, 2e-3, .005); near(f"{w} {i} result", t["ST_RESULT"], exp or ("GOOD" if pm <= good and T95[n - 2] * s / math.sqrt(sxx) / g.slope <= .5 else "WEAK")); near(f"{w} {i} counts", t["ST_OKD"] > 0, exp is None); near(f"{w} {i} highest rate", t["ST_QMAX"], max(z[0] for z in L))
    for r in A[26:39]:                                                           # by well: the latest test that has an II
        L = [t for t in T.values() if t["ST_WELL"] == r[0] and t["ST_RESULT"] in ("GOOD", "WEAK")]; typed = [t for t in T.values() if t["ST_WELL"] == r[0]]
        near(f"{r[0]} usable tests", r[1], len(L))
        if not L: near(f"{r[0]} nothing usable", (r[3], "tubing ID" in str(r[18])), ("NONE USABLE" if typed else "NO TEST", any(t["ST_RESULT"] == "MOSTLY FRICTION" for t in typed)))
        if L: b = max(L, key=lambda t: t["ST_DATE"]); near(f"{r[0]} latest test", (r[2], r[4], r[6]), (b["ST_DATE"], b["ST_II"], b["ST_PRES"]))
    err = [(x.title, c.coordinate, c.value) for x in v for q in x.iter_rows() for c in q if isinstance(c.value, str) and re.match(r"#(VALUE|DIV|NAME|REF|NUM)|Err:", c.value)]; near("no formula errors on any sheet", err[:4], [])
    II = [t["ST_II"] for t in T.values() if t["ST_RESULT"] in ("GOOD", "WEAK")] or [0]; PR = [t["ST_PRES"] for t in T.values() if t["ST_RESULT"] in ("GOOD", "WEAK")] or [0]
    print(f"{os.path.basename(path)}: {len(R)} rows, {len(G)} tests in the file, results {dict(res)}, split {two}; II {min(II):.0f} to {max(II):.0f} (median {st.median(II):.0f}), reservoir pressure {min(PR):.0f} to {max(PR):.0f} psig")
print(f"check_srit_files: {N[0]} values compared, {N[1]} different"); sys.exit(N[1] > 0)

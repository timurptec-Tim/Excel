"""Fill SRIT_Data of a COPY with a generated ten-year campaign and check SRIT_Data, SRIT_Analysis and SRIT_Trend against plain Python.
Usage: python3 tests/check_srit.py <workbook.xlsx> <filled copy to write.xlsx>
Truth is known: every well has its own II history and reservoir pressure drift. Rows are shuffled; some steps are excluded, some have a gauge, some open a fracture.
"""
import sys, math, random, shutil, subprocess, os, datetime as dt, statistics as st
import openpyxl
from water import rho

SRC, OUT = sys.argv[1:3]
random.seed(11)
wb = openpyxl.load_workbook(SRC)
val = openpyxl.load_workbook(SRC, data_only=True)


def keyed(ws, keyrow, first, last):
    keys = [c.value for c in ws[keyrow]]
    return {r[keys.index("WELL")].value: {k: c.value for k, c in zip(keys, r) if k} for r in ws.iter_rows(min_row=first, max_row=last)}


WEL, CAL = keyed(val["Wells"], 5, 6, 20), keyed(val["Calibration"], 5, 6, 20)
water = [w for w in WEL if "WATER" in WEL[w]["TYPE"]]


def ph(X, whp, t): return rho(X, whp, t) / 144 * X["TVD_PERF"]             # head of a step at its own temperature and IWHP
def fric(q, X):
    d, dens = X["TBG_ID"], rho(X, CAL[X["WELL"]]["TEST_WHP"]); v = q * 5.615 / 86400 / (math.pi / 4 * (d / 12) ** 2); re_ = 1488 * dens * v * (d / 12) / X["MU_W"]
    return X["FRIC_MULT"] * .25 / math.log10(X["TBG_ROUGH"] / (3.7 * d) + 5.74 / re_ ** .9) ** 2 * (X["MD_PERF"] / (d / 12)) * dens * v * v / (2 * 32.174) / 144


def fit(P):
    n = len(P); mq, mp = st.mean(q for q, _ in P), st.mean(p for _, p in P); sxx = sum((q - mq) ** 2 for q, _ in P)
    b = sum((q - mq) * (p - mp) for q, p in P) / sxx; a = mp - b * mq; sse = sum((p - a - b * q) ** 2 for q, p in P)
    s = math.sqrt(sse / (n - 2)) if n > 2 else None
    return a, b, s, (s * math.sqrt(1 / n + mq * mq / sxx), s / math.sqrt(sxx)) if s is not None else None


T95 = {1: 12.7062, 2: 4.30265, 3: 3.18245, 4: 2.77645, 5: 2.57058}
rows, truth = [], {}
for i, w in enumerate(water):
    X = WEL[w]
    for t in range(20):
        day = dt.datetime(2017, 1, 15) + dt.timedelta(182 * t + i)
        II = (32 - i) * (1 - (0.03 if i % 3 == 0 else 0.0) * t * 0.6) * (0.75 if i == 4 and t >= 12 else 1); Pr = 1700 + 12 * t - 6 * i
        truth[w, day] = (II, Pr); frac = t % 6 == 5
        for k in range(5 if t % 7 else 4):
            q = 3000 + 1500 * k + random.randint(-90, 90); dp = q / II
            if frac and k == 4: dp -= 60
            tw = random.choice((70, 80, 90, 100, 115, None)); bh = Pr + dp; whp = bh - ph(X, 500, tw) + fric(q, X); whp = bh - ph(X, whp, tw) + fric(q, X) + random.gauss(0, 3)
            gauge = whp + ph(X, whp, tw) - fric(q, X) + random.gauss(4, 1) if t % 5 == 2 else None
            rows.append([w, day, k + 1, q, round(whp, 1), tw, round(gauge, 1) if gauge else None, "N" if (t % 9 == 4 and k == 1) else ("Y" if t % 2 else None), None])
random.shuffle(rows)
rows.insert(40, ["XX-1", dt.datetime(2030, 1, 1), 1, None, 300, 90, None, "Y", None])        # incomplete row: must be reported, not used
ws = wb["SRIT_Data"]
for r in range(6, 6 + max(len(rows), 12)):
    for c in range(9):
        ws.cell(r, c + 1).value = rows[r - 6][c] if r - 6 < len(rows) else None
wb["Control"]["C18"] = "XX-15A"
wb.save(OUT)
tmp = OUT + ".d"; os.makedirs(tmp, exist_ok=True)
subprocess.run(["soffice", "--headless", "--norestore", f"-env:UserInstallation=file://{tmp}/prof", "--convert-to", "xlsx", "--outdir", tmp, OUT], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=400)
v = openpyxl.load_workbook(os.path.join(tmp, os.path.basename(OUT)), data_only=True)

bad, n = [], 0
def near(what, got, exp, rel=1e-5, abs_=1e-6):
    global n; n += 1
    ok = got in (None, "") if exp in (None, "") else abs(got - exp) <= max(abs_, rel * abs(exp)) if isinstance(exp, (int, float)) and isinstance(got, (int, float)) else got == exp
    if not ok: bad.append((what, got, exp))
def table(ws, key, width):
    top = next(c.row for c in ws["A"] if c.value == key); ks = [ws.cell(top, c).value for c in range(1, width + 1)]
    return [dict(zip(ks, r)) for r in ws.iter_rows(min_row=top + 1, max_col=width, values_only=True)]


# expected, from the raw rows only
E, flag = {}, {}
for idx, (w, d, k, q, p, _t, g, use, _n) in enumerate(rows):
    if q is None: continue
    E.setdefault((w, d), []).append((q, g if g is not None else p + ph(WEL[w], p, _t) - fric(q, WEL[w]), p, use != "N", idx, g))
R = {}
for key, S in E.items():
    S.sort(); used = [s for s in S if s[3]]; brk = None
    for i in range(3, len(used)):
        a, b, _, _ = fit([(x[0], x[1]) for x in used[:i]])
        if used[i][1] - (a + b * used[i][0]) < -25 and brk is None: brk = i
    on = used[:brk] if brk else used; a, b, s, e = fit([(x[0], x[1]) for x in on]) if len(on) > 1 else (None,) * 4
    good = len(on) >= 3 and b > 0
    R[key] = dict(n=len(used), nfit=len(on), II=1 / b if good else None, P=a if good else None, s=s if good else None, pm=T95[len(on) - 2] * e[0] if good else None,
                  ipm=T95[len(on) - 2] * e[1] / b ** 2 if good else None, brk=brk, last=on[-1], nxt=used[brk] if brk else None, qmax=used[-1][0])
    dF = fric(on[-1][0], WEL[key[0]]) - fric(on[0][0], WEL[key[0]]); R[key]["fs"] = dF / (dF + b * (on[-1][0] - on[0][0])) if len(on) > 1 and all(x[5] is None for x in used) else None      # no matter when a gauge gives the BHP
    for x in S: flag[x[4]] = "not used" if not x[3] else "above fracture" if brk and x[0] >= used[brk][0] else "fit"
sd = table(v["SRIT_Data"], "SD_WELL", 49)
for i, r in enumerate(rows):
    near(f"step {i} status", sd[i]["SD_STATUS"], flag.get(i, "CHECK ROW"))
ST = [r for r in table(v["SRIT_Analysis"], "ST_WELL", 38) if r["ST_WELL"] and isinstance(r["ST_NO"], (int, float))]
near("number of tests", len([r for r in ST if r["ST_N"]]), len(R))
for r in ST:
    key = (r["ST_WELL"], r["ST_DATE"])
    if key not in R: near(f"{key} incomplete test", r["ST_RESULT"], "TOO FEW STEPS"); continue
    e = R[key]; X = WEL[key[0]]
    for a, b in (("ST_N", "n"), ("ST_NFIT", "nfit"), ("ST_II", "II"), ("ST_PRES", "P"), ("ST_QMAX", "qmax")): near(f"{key} {a}", r[a], e[b])
    for a, b in (("ST_IIPM", "ipm"), ("ST_PRPM", "pm"), ("ST_MISS", "s")): near(f"{key} {a}", r[a], e[b], 2e-4, 2e-3)
    near(f"{key} friction part", r["ST_FS"], e["fs"], 1e-4); near(f"{key} result", r["ST_RESULT"], "TOO FEW STEPS" if e["nfit"] < 3 else "MOSTLY FRICTION" if (e["fs"] or 0) > .5 else "GOOD" if e["pm"] <= 50 and e["ipm"] <= .5 * e["II"] else "WEAK")
    near(f"{key} opened above", r["ST_FLO"], e["last"][1] if e["brk"] else None); near(f"{key} opened below", r["ST_FHI"], e["nxt"][1] if e["brk"] else None)
    near(f"{key} IWHP", r["ST_FWHP"], e["last"][2]); near(f"{key} gradient", r["ST_FGR"], (e["last"][1] + 14.7) / X["TVD_PERF"])
tr = v["SRIT_Trend"]; top = next(c.row for c in tr["A"] if c.value == "Trend by well") + 2; summ = {r[0]: r for r in tr.iter_rows(min_row=top + 1, max_row=top + 13, values_only=True)}
bw = {r[0]: r for r in v["SRIT_Analysis"].iter_rows(min_row=27, max_row=39, max_col=20, values_only=True)}
for w in water:
    H = sorted((d, R[a, d]) for a, d in R if a == w and R[a, d]["II"]); x = [d.toordinal() for d, _ in H]; y = [e["II"] for _, e in H]; m = len(H)
    a, b, s, e = fit(list(zip(x, y))); ch = [y[i] / y[i - 1] - 1 for i in range(1, m)]; j = ch.index(min(ch)); g = summ[w]
    near(f"trend {w} n", g[1], m); near(f"trend {w} first", g[2], y[0]); near(f"trend {w} last", g[3], y[-1]); near(f"trend {w} change", g[4], y[-1] / y[0] - 1, abs_=1e-5)
    near(f"trend {w} per year", g[8], b * 365.25 / st.mean(y), abs_=1e-6); near(f"trend {w} max", g[5], max(y))
    from math import inf
    tcrit = {18: 2.10092, 17: 2.10982, 19: 2.09302, 16: 2.11991, 15: 2.13145}[m - 2]
    near(f"trend {w} verdict", g[9], "no clear trend" if abs(b) <= tcrit * e[1] else "DECLINING" if b < 0 else "IMPROVING")
    near(f"trend {w} drop", g[10], ch[j], abs_=1e-5); near(f"trend {w} drop from", g[11], H[j][0]); near(f"trend {w} drop seen", g[12], H[j + 1][0])
    near(f"trend {w} P", (round(g[13], 2), round(g[14], 2)), (round(H[0][1]["P"], 2), round(H[-1][1]["P"], 2)))
    L, pv = H[-1], H[-2]; near(f"well {w} latest", (bw[w][1], bw[w][2]), (m, L[0])); near(f"well {w} II", bw[w][4], L[1]["II"]); near(f"well {w} before", bw[w][8], pv[1]["II"])
    near(f"well {w} clear change", bw[w][10], "YES" if abs(L[1]["II"] - pv[1]["II"]) > math.hypot(L[1]["ipm"], pv[1]["ipm"]) else "no")
    near(f"well {w} advice", bw[w][18].split(" (now")[0], "Weak test: do not change inputs on this alone" if L[1]["pm"] > 50 else "Reservoir pressure agrees with Wells!PRES" if abs(L[1]["P"] - WEL[w]["PRES"]) <= L[1]["pm"] else f"Set Wells!PRES to {int(L[1]['P'] + .5):,}")
sel = list(tr.iter_rows(min_row=7, max_row=36, max_col=10, values_only=True)); H = sorted((d, R[a, d]) for a, d in R if a == "XX-15A" and R[a, d]["II"])
for i, (d, e) in enumerate(H): near(f"selected {i}", (sel[i][0], round(sel[i][2], 4), round(sel[i][6], 2)), (d, round(e["II"], 4), round(e["P"], 2)))
near("selected ends", sel[len(H)][0], None)
# tables only: the chart helper columns and rows hold #N/A on purpose (no point)
area = (("SRIT_Data", 49, 9999), ("SRIT_Analysis", 37, 9999), ("SRIT_Trend", 21, top + 14))
err = [(nm, c.coordinate) for nm, mc, mr in area for r in v[nm].iter_rows(max_col=mc, max_row=min(mr, v[nm].max_row)) for c in r if isinstance(c.value, str) and c.value[:2] in ("#D", "#V", "#R", "#N")]
near("formula errors", err[:3], [])
tI = [R[k]["II"] / truth[k][0] - 1 for k in R if R[k]["II"]]; tP = [R[k]["P"] - truth[k][1] for k in R if R[k]["II"] and not any(x[5] for x in E[k])]
print(f"truth recovered over {len(tI)} tests: II within {100 * st.median(map(abs, tI)):.1f} % (median), {100 * sorted(map(abs, tI))[int(.95 * len(tI))]:.1f} % (95 % of tests); reservoir pressure {st.median(map(abs, tP)):.0f} psi (median), {sorted(map(abs, tP))[int(.95 * len(tP))]:.0f} psi (95 %)")
for b in bad[:15]: print("  DIFF", b)
print(f"check_srit: {len(rows)} steps, {len(R)} tests, {n} values compared, {len(bad)} different")
sys.exit(1 if bad else 0)

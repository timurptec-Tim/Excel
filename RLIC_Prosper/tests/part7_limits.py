"""Part 7: operating limits and stimulation in PROSPER (RunLimits): the search, both passes, put-back, stale, failures."""
import os
exec(open(os.path.join(HERE_T, "tests_common.py")).read())


def tab(sheet, key, width):
    a = rows(sheet, f"A1:{col_letter(width)}80"); k = next(i for i, r in enumerate(a) if r[0] == key)
    return {r[0]: dict(zip(a[k], r), ROW=k + 2 + i) for i, r in enumerate(a[k + 1:k + 16]) if r[0] in wells}, {x: col_letter(i + 1) for i, x in enumerate(a[k])}


def lim(): return tab("Operating_Limits", "OL_WELL", 43)[0]
def stim(): return tab("Stimulation", "SM_WELL", 41)[0]
def lset(w, key, v): t, c = tab("Operating_Limits", "OL_WELL", 43); setc("Operating_Limits", f"{c[key]}{t[w]['ROW']}", v)
def sset(w, key, v): t, c = tab("Stimulation", "SM_WELL", 41); setc("Stimulation", f"{c[key]}{t[w]['ROW']}", v)
def near(a, b, tol=1e-6): return isinstance(a, float) and abs(a - b) <= tol * max(1, abs(b))
def mock_bhp(q, whp, tvd): return whp + ph(tvd) - K * q * q


def solve(pi, pres, tvd, h, g, qlim, k=1.0):
    """Exact answer of the mock: highest IWHP within all limits."""
    lo, hi = 0.0, h
    good = lambda p: mock_bhp(mock_rate(pi, pres, p, tvd), p, tvd) <= g and mock_rate(pi, pres, p, tvd) / k <= qlim
    if good(h): return h, mock_rate(pi, pres, h, tvd) / k
    for _ in range(80): m = (lo + hi) / 2; lo, hi = (m, hi) if good(m) else (lo, m)
    return lo, mock_rate(pi, pres, lo, tvd) / k


pit = cell("Prosper_Map", f"G{map_row('PUSH', 'PI', 'WATER')}")
check("limits: maximum IWHP as given: 600 psig water, 1,600 psig CO2 wells", all(x["OL_HLIM"] == (600 if w in WATER else 1600) for w, x in lim().items()), {w: x["OL_HLIM"] for w, x in lim().items()})
check("limits: the pressure is known, the gradient is not -> it says from which gradient 600 psig is safe", "600 psig is safe from" in lim()["XX-1"]["OL_DO"] and near(lim()["XX-1"]["OL_GN"], (lim()["XX-1"]["OL_QH"] / cal()["XX-1"]["II_CAL"] + cal()["XX-1"]["PRES"] + 114.7) / 4000), lim()["XX-1"]["OL_DO"])
set_all("RUN", "Y", only=("XX-1", "XX-2", "XX-11", "XX-3"))
check("limits: nothing typed -> LIMITS MISSING everywhere, no allowed rate", all(x["OL_STATUS"] == "LIMITS MISSING" and x["OL_QA"] == "" for x in lim().values()) and all(x["SM_DEC"] == "LIMITS MISSING" and x["SM_RANK"] == "" if "SM_RANK" in x else x["SM_DEC"] == "LIMITS MISSING" for x in stim().values()))
run("RunLimits")
check("limits: nothing typed -> no run, a warning, nothing calculated", all(x["OL_STATE"] == "NOT RUN" and x["OL_PQ"] == "" for x in lim().values()) and any("nothing to run" in str(x[5]) for x in logrows()), logrows()[-3:])
# limits: fracture governs XX-1, max IWHP XX-2, max rate XX-11; XX-3 is acid gas
setc("Operating_Limits", "C5", 0.62); setc("Operating_Limits", "C6", 1500)
lset("XX-2", "OL_HMAX", 620); lset("XX-11", "OL_QMAX", 8000); lset("XX-3", "OL_FG", 0.70); lset("XX-3", "OL_HMAX", 1500); doc.calculateAll()
t = lim()
check("limits: a well uses its own limit, else the setting", t["XX-1"]["OL_HLIM"] == 1500 and t["XX-2"]["OL_HLIM"] == 620 and near(t["XX-1"]["OL_GLIM"], .62 * 4000 - 14.7 - 100) and near(t["XX-3"]["OL_GLIM"], .70 * 6500 - 14.7 - 100))
native3 = {k: t["XX-3"][k] for k in ("OL_STATUS", "OL_QA", "OL_HA", "OL_BY")}
check("limits: CO2 well has its own native limit (equation of state), like the water wells", native3["OL_STATUS"] == "OK" and native3["OL_BY"] == "maximum IWHP" and native3["OL_HA"] == 1500 and 30 < native3["OL_QA"] < 40 and "MMscf/d" in t["XX-3"]["OL_DO"], (native3, t["XX-3"]["OL_DO"]))
run("CalibratePI"); pis = {w: res()[w]["CAL_PI"] for w in ("XX-1", "XX-2", "XX-11")}
n0 = len(logrows()); run("RunLimits"); lg = logrows()[n0:]
t, s = lim(), stim()
for w, by in (("XX-1", "fracture"), ("XX-2", "maximum IWHP"), ("XX-11", "maximum rate")):
    h, q = solve(pis[w], 2000, 4100, t[w]["OL_HLIM"], t[w]["OL_GLIM"], t[w]["OL_QLIM"])
    check(f"limits: {w} PROSPER finds the highest allowed point ({by})", t[w]["OL_STATE"] == "OK" and t[w]["OL_PBY"] == by and 0 <= h - t[w]["OL_PH"] < 2.5 and near(t[w]["OL_PQ"], q, 1.5e-3), (h, q, t[w]["OL_PH"], t[w]["OL_PQ"], t[w]["OL_PBY"], t[w]["OL_RUN"]))
    check(f"limits: {w} the point respects every limit", t[w]["OL_PB"] <= t[w]["OL_GLIM"] + 1e-9 and t[w]["OL_PQ"] <= t[w]["OL_QLIM"] and t[w]["OL_PH"] <= t[w]["OL_HLIM"])
    r_ = s[w]["SM_R"]; h2, q2 = solve(pis[w] * r_, 2000, 4100, t[w]["OL_HLIM"], t[w]["OL_GLIM"], t[w]["OL_QLIM"])
    check(f"stimulation: {w} second pass = PI after the job within the same limits", s[w]["SM_STATE"] == "OK" and r_ > 1 and 0 <= h2 - s[w]["SM_PH"] < 2.5 and near(s[w]["SM_PQ"], q2, 1.5e-3) and near(s[w]["SM_PG"], s[w]["SM_PQ"] - t[w]["OL_PQ"]), (r_, h2, q2, s[w]["SM_PH"], s[w]["SM_PQ"], s[w]["SM_RUN"]))
    last = [x for x in lg if x[1] == w and x[2] == "SET" and x[3] == pit][-1][4]
    check(f"stimulation: {w} today's PI is put back", abs(float(str(last)) - pis[w]) < 1e-6, (last, pis[w]))
check("limits: few PROSPER calculations", all(int(str(x["OL_RUN"]).split()[0]) <= 12 for x in (t["XX-1"], t["XX-2"], t["XX-11"], t["XX-3"])), [t[w]["OL_RUN"] for w in ("XX-1", "XX-2", "XX-11", "XX-3")])
h, q = solve(10, 2000, 4100, 1500, t["XX-3"]["OL_GLIM"], 9e9, 300)
g = t["XX-3"]
check("limits: CO2 well, PROSPER's allowed point stands beside the native one", g["OL_STATE"] == "OK" and near(g["OL_PH"], h, 2e-3) and near(g["OL_PQ"], q, 2e-3) and near(g["OL_PD"], g["OL_PQ"] / g["OL_QA"] - 1) and all(g[k] == v for k, v in native3.items()), (h, q, g))
check("limits: wells without RUN = Y are left alone", t["XX-12"]["OL_STATE"] == "NOT RUN")
check("limits: never saves, no log errors", not any("SAVEFILE" in str(x[3]) for x in lg) and backups() == [] and nok(lg) == [], nok(lg)[:3])
# changes make it STALE
lset("XX-1", "OL_HMAX", 700); doc.calculateAll()
check("limits: a changed limit -> STALE for that well only", lim()["XX-1"]["OL_STATE"] == "STALE" and stim()["XX-1"]["SM_STATE"] == "STALE" and lim()["XX-2"]["OL_STATE"] == "OK" and lim()["XX-1"]["OL_PD"] == "")
lset("XX-1", "OL_HMAX", ""); doc.calculateAll()
check("limits: change undone -> valid again", lim()["XX-1"]["OL_STATE"] == "OK", lim()["XX-1"]["OL_STATE"])
sset("XX-1", "SM_X", 1.5); doc.calculateAll()
x = stim()["XX-1"]
check("stimulation: your own value goes first and only its own run is stale", x["SM_EV"] == "YOUR VALUE" and x["SM_R"] == 1.5 and x["SM_STATE"] == "STALE" and lim()["XX-1"]["OL_STATE"] == "OK")
sset("XX-2", "SM_X", 1.0); doc.calculateAll()
check("stimulation: ratio 1 -> NO DAMAGE SEEN", stim()["XX-2"]["SM_DEC"] == "NO DAMAGE SEEN")
run("RunLimits")
check("stimulation: ratio 1 -> no second pass, old result cleared", stim()["XX-2"]["SM_STATE"] == "NOT RUN" and stim()["XX-2"]["SM_PQ"] == "" and lim()["XX-2"]["OL_STATE"] == "OK" and stim()["XX-1"]["SM_STATE"] == "OK")
rk = rows("Stimulation", "A11:O23"); c = [r for r in rk if r[1] in ("CANDIDATE", "POSSIBLE")]
check("stimulation: measured candidates first, then skin only, each by gain, adding up", list(rk[:len(c)]) == c and rk[0][0] == "XX-1" and rk[0][1] == "CANDIDATE" and [r[2] for r in c] == list(range(1, len(c) + 1)) and all(a[4] >= b[4] or (a[1], b[1]) == ("CANDIDATE", "POSSIBLE") for a, b in zip(c, c[1:])) and all((r[1] == "POSSIBLE") == (r[3] == "SKIN ONLY") for r in c) and near(c[-1][6], sum(r[4] for r in c)), [r[:5] for r in rk])
# failures
rb_ = map_row("RESULT", "BHP"); g1 = cell("Prosper_Map", f"G{rb_}"); setc("Prosper_Map", f"G{rb_}", "PROSPER.OUT.NOBHP"); run("RunLimits")
t, s = lim(), stim()
check("limits: BHP not readable -> FAILED, no numbers left", all(t[w]["OL_STATE"] == "FAILED" and t[w]["OL_PQ"] == "" for w in ("XX-1", "XX-2", "XX-3")) and s["XX-1"]["SM_STATE"] == "FAILED" and s["XX-1"]["SM_PQ"] == "", (t["XX-1"]["OL_RUN"], s["XX-1"]["SM_RUN"]))
check("limits: a failed PROSPER run on a CO2 well leaves only the native result", t["XX-3"]["OL_PD"] == "" and all(t["XX-3"][k] == v for k, v in native3.items()), t["XX-3"])
setc("Prosper_Map", f"G{rb_}", g1)
lset("XX-1", "OL_FG", 0.42); doc.calculateAll(); run("RunLimits")
check("limits: allowed BHP below reservoir pressure -> CHECK LIMITS and a clear stop", lim()["XX-1"]["OL_STATUS"] == "CHECK LIMITS" and lim()["XX-1"]["OL_STATE"] == "FAILED" and "even without wellhead pressure" in lim()["XX-1"]["OL_RUN"], (lim()["XX-1"]["OL_STATUS"], lim()["XX-1"]["OL_RUN"]))
lset("XX-1", "OL_FG", ""); approve_all(); run("RunLimits")
t = lim(); pi = [x for x in logrows() if x[1] == "XX-1" and x[2] == "SET" and x[3] == pit][-1][4]
h, q = solve(float(str(pi)), 1900, 4000, 1500, t["XX-1"]["OL_GLIM"], t["XX-1"]["OL_QLIM"])
check("limits: approved well runs on the Excel inputs, nothing saved", t["XX-1"]["OL_STATE"] == "OK" and 0 <= h - t["XX-1"]["OL_PH"] < 2.5 and near(t["XX-1"]["OL_PQ"], q, 1.5e-3) and backups() == [] and saved("XX-1") == "", (h, q, t["XX-1"]["OL_PH"], t["XX-1"]["OL_PQ"]))
check("limits: What_If shows the ceiling", near(rows("What_If", "L10:L10")[0][0], t["XX-1"]["OL_HA"]))
check("limits: no formula errors", errors_in("Operating_Limits", "A1:AP35") == "" and errors_in("Stimulation", "A1:AO70") == "", (errors_in("Operating_Limits", "A1:AP35")[:100], errors_in("Stimulation", "A1:AO70")[:100]))

finish_part()

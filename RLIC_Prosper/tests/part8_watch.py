"""Part 8: tubing friction in PROSPER (RunFriction) and the early warning on changed daily data."""
import os
exec(open(os.path.join(HERE_T, "tests_common.py")).read())


def tab(sheet, key, width, maxr=80):
    a = rows(sheet, f"A1:{col_letter(width)}{maxr}"); k = next(i for i, r in enumerate(a) if r[0] == key)
    return [dict(zip(a[k], r), ROW=k + 2 + i) for i, r in enumerate(a[k + 1:]) if r[0] in wells], {x: col_letter(i + 1) for i, x in enumerate(a[k])}


def fr(): return {r["FM_WELL"]: r for r in tab("Friction_Match", "FM_WELL", 35, 26)[0]}
def warn(): return {r["EW_WELL"]: r for r in tab("Early_Warning", "EW_WELL", 29, 28)[0]}
def steps(w, d): return [r for r in tab("SRIT_Data", "SD_WELL", 49)[0] if r["SD_WELL"] == w and r["SD_DATE"] == d]
def near(a, b, tol=1e-6): return isinstance(a, float) and abs(a - b) <= tol * max(1, abs(b))
def fk(e): c = 5.74 / 300000 ** .9; return K * (math.log(.0006 / 14.6446 + c) / math.log(e / 14.6446 + c)) ** 2       # friction coefficient of the mock at a roughness
def tag(d, k): return cell("Prosper_Map", f"G{map_row(d, k)}")
def last_set(lg, w, t): return float(str([x for x in lg if x[1] == w and x[2] == "SET" and x[3] == t][-1][4]))


pit, prt, rgt = cell("Prosper_Map", f"G{map_row('PUSH', 'PI', 'WATER')}"), tag("PUSH", "PRES"), tag("PUSH", "TBG_ROUGH")
set_all("RUN", "Y", only=("XX-1", "XX-2", "XX-11", "XX-3"))
check("friction: example data -> NO GAUGE DATA everywhere", all(x["FM_STATUS"] == "NO GAUGE DATA" and x["FM_STATE"] == "NOT RUN" for x in fr().values()))
run("RunFriction")
check("friction: nothing to run -> a warning, nothing calculated", any("nothing to run" in str(x[5]) for x in logrows()) and all(x["FM_RUN"] == "" for x in fr().values()))
# two tests on XX-1 (friction 1.3 x calculated) and one on XX-2 (0.5 x); reservoir pressure of the tests BELOW Wells!PRES on purpose
c = tab("SRIT_Data", "SD_WELL", 49)[1]; X1 = cal(); r = 6
S("SRIT_Data").getCellRangeByName("A6:J30").clearContents(1 + 2 + 4); doc.calculateAll()
for w, day, F in (("XX-1", 45700.0, 1.3), ("XX-1", 46000.0, 1.3), ("XX-2", 46000.0, .5)):
    for i, q in enumerate((3000, 4500, 6000, 7500, 9000)):
        for k, v in (("SD_WELL", w), ("SD_DATE", day), ("SD_STEP", i + 1), ("SD_RATE", q), ("SD_WHP", 100 + q / 25), ("SD_WHT", 90 + i)): setc("SRIT_Data", f"{c[k]}{r}", v)
        r += 1
doc.calculateAll()
for x in tab("SRIT_Data", "SD_WELL", 49)[0]:
    setc("SRIT_Data", f"{c['SD_BHP']}{x['ROW']}", x["SD_WHP"] + X1[x["SD_WELL"]]["PH"] - (1.3 if x["SD_WELL"] == "XX-1" else .5) * x["SD_DPF"] + (1, -1, 0, -1, 1)[int(x["SD_STEP"]) - 1])
doc.calculateAll(); doc.calculateAll(); t = fr()
check("friction: ratios found in Excel", abs(t["XX-1"]["FM_F"] - 1.3) < .05 and t["XX-1"]["FM_STATUS"] == "CHANGE" and t["XX-2"]["FM_STATUS"] == "CHECK DATA" and t["XX-2"]["FM_E1"] == "none", [(x["FM_STATUS"], x["FM_F"], x["FM_E1"]) for x in (t["XX-1"], t["XX-2"])])
n0 = len(logrows()); run("RunFriction"); lg = logrows()[n0:]; t = fr(); a, old, b = steps("XX-1", 46000.0), steps("XX-1", 45700.0), steps("XX-2", 46000.0)
bhp = lambda x, k, tvd=4100: x["SD_WHP"] + ph(tvd) - k * x["SD_RATE"] ** 2
check("friction: PROSPER BHP at the measured rate, roughness now", t["XX-1"]["FM_STATE"] == "OK" and all(abs(x["SD_FB0"] - bhp(x, K)) < .15 for x in a), (t["XX-1"]["FM_RUN"], [(x["SD_FB0"], bhp(x, K)) for x in a]))
check("friction: second pass uses the roughness that fits", all(abs(x["SD_FB1"] - bhp(x, fk(t["XX-1"]["FM_E1"]))) < .15 for x in a) and a[4]["SD_FB1"] < a[4]["SD_FB0"] - 5, (t["XX-1"]["FM_E1"], a[4]))
check("friction: only the latest test runs by default", all(x["SD_FB0"] == "" and x["SD_FB1"] == "" for x in old))
check("friction: no roughness fits -> one pass only", t["XX-2"]["FM_STATE"] == "OK" and all(isinstance(x["SD_FB0"], float) and x["SD_FB1"] == "" for x in b) and t["XX-2"]["FM_R1"] == "" and "roughness now" in t["XX-2"]["FM_RUN"], t["XX-2"]["FM_RUN"])
def ratio(L, k, F): m = sum(x["SD_DPF"] for x in L) / len(L); return sum((x["SD_DPF"] - m) * k * x["SD_RATE"] ** 2 for x in L) / sum((x["SD_DPF"] - m) * x["SD_DPF"] for x in L) / F
check("friction: PROSPER friction against the measured one, free of the head", near(t["XX-1"]["FM_R0"], ratio(a, K, t["XX-1"]["FM_F"]), 3e-3) and near(t["XX-1"]["FM_R1"], ratio(a, fk(t["XX-1"]["FM_E1"]), t["XX-1"]["FM_F"]), 3e-3), (t["XX-1"]["FM_R0"], t["XX-1"]["FM_R1"]))
check("friction: PI, reservoir pressure and roughness are put back", all((last_set(lg, w, pit), last_set(lg, w, prt), last_set(lg, w, rgt)) == (10, 2000, .0006) for w in ("XX-1", "XX-2")), [(last_set(lg, "XX-1", x)) for x in (pit, prt, rgt)])
check("friction: a wrong Wells!PRES does not matter", min(x["SD_PWF"] for x in a) < 2000 and {float(str(x[4])) for x in lg if x[1] == "XX-1" and x[3] == prt and x[2] == "SET"} != {2000.0}, min(x["SD_PWF"] for x in a))
calcs = sum("CALC" in str(x[3]) for x in lg if x[1] == "XX-1")
check("friction: each step runs at its own temperature", {90, 91, 92, 93, 94} <= {round(float(str(x[4]))) for x in lg if x[1] == "XX-1" and x[3] == tag("RUN", "WHT") and x[2] == "SET"})
check("friction: other wells left alone, nothing saved, no log errors", t["XX-11"]["FM_RUN"] == "" and not any("SAVEFILE" in str(x[3]) for x in lg) and saved("XX-1") == "" and backups() == [] and nok(lg) == [], nok(lg)[:3])
print("   log rows:", len(lg), "calculations on XX-1:", calcs)
# stale, all tests
g = f"{c['SD_BHP']}{a[2]['ROW']}"; g0 = cell("SRIT_Data", g); setc("SRIT_Data", g, g0 + 3); doc.calculateAll()
check("friction: a changed gauge -> STALE, no ratio", fr()["XX-1"]["FM_STATE"] == "STALE" and fr()["XX-1"]["FM_R0"] == "" and fr()["XX-2"]["FM_STATE"] == "OK")
setc("SRIT_Data", g, g0); setc("Friction_Match", "C7", "ALL"); doc.calculateAll(); run("RunFriction")
check("friction: ALL runs both tests", all(isinstance(x["SD_FB0"], float) and isinstance(x["SD_FB1"], float) for x in steps("XX-1", 45700.0) + steps("XX-1", 46000.0)) and fr()["XX-1"]["FM_RUN"].startswith("10 step"), fr()["XX-1"]["FM_RUN"])
# failures
rb_ = map_row("RESULT", "BHP"); g1 = cell("Prosper_Map", f"G{rb_}"); setc("Prosper_Map", f"G{rb_}", "PROSPER.OUT.NOBHP"); n0 = len(logrows()); run("RunFriction"); lg = logrows()[n0:]
check("friction: BHP not readable -> FAILED, no numbers left, model put back", fr()["XX-1"]["FM_STATE"] == "FAILED" and all(x["SD_FB0"] == "" for x in steps("XX-1", 46000.0)) and (last_set(lg, "XX-1", pit), last_set(lg, "XX-1", prt)) == (10, 2000), fr()["XX-1"]["FM_RUN"])
setc("Prosper_Map", f"G{rb_}", g1); rr = map_row("PUSH", "TBG_ROUGH"); setc("Prosper_Map", f"A{rr}", "N"); run("RunFriction")
check("friction: no roughness tag -> a clear stop", fr()["XX-1"]["FM_STATE"] == "FAILED" and "TBG_ROUGH" in fr()["XX-1"]["FM_RUN"], fr()["XX-1"]["FM_RUN"])
setc("Prosper_Map", f"A{rr}", "Y"); approve_all(); n0 = len(logrows()); run("RunFriction"); lg = logrows()[n0:]; a = steps("XX-1", 46000.0)
check("friction: approved well runs on the Excel inputs, nothing saved", fr()["XX-1"]["FM_STATE"] == "OK" and all(abs(x["SD_FB0"] - bhp(x, K, 4000)) < .15 for x in a) and last_set(lg, "XX-1", prt) == wget("XX-1", "PRES") and saved("XX-1") == "" and backups() == [], (fr()["XX-1"]["FM_RUN"], a[0]["SD_FB0"], bhp(a[0], K, 4000)))
# following the advice closes the loop
e1 = fr()["XX-1"]["FM_E1"]; wset("XX-1", "TBG_ROUGH", e1); doc.calculateAll(); doc.calculateAll(); x = fr()["XX-1"]
check("friction: the advised roughness makes model and gauges agree", x["FM_STATUS"] == "AGREES" and abs(x["FM_F"] - 1) < .03 and x["FM_STATE"] == "STALE", (e1, x["FM_F"], x["FM_STATUS"]))
check("friction: no formula errors", errors_in("Friction_Match", "A1:AI26") == "" and errors_in("SRIT_Data", "A1:AV1300") == "", (errors_in("Friction_Match", "A1:AI26")[:100], errors_in("SRIT_Data", "A1:AV1300")[:100]))
# ---- early warning
e = warn(); end = cell("Early_Warning", "C5")
check("warning: last point ends on the last day with injection", end == max(r_[16] for r_ in rows("Well_Summary", "A5:Q17") if isinstance(r_[16], float)), end)
R0 = dmrow(dt.date(1899, 12, 30) + dt.timedelta(int(end))); q_, qc = dmcol("XX-12", "Rate"), dmcol("XX-12", "QC")
for i in range(75):
    v = cell("Daily_Monitor", f"{q_}{R0 - i}")
    if isinstance(v, float): setc("Daily_Monitor", f"{q_}{R0 - i}", v * .62)
doc.calculateAll(); doc.calculateAll(); x = warn(); ok_days = sum(r_[0] == "OK" for r_ in rows("Daily_Monitor", f"{qc}{R0 - 29}:{qc}{R0}"))
check("warning: 38 % lost -> ALARM although the daily QC accepts the lower rate as the new normal", x["XX-12"]["EW_STATUS"] == "ALARM" and x["XX-12"]["EW_CH"] < -.3 and x["XX-12"]["EW_DAYS"] >= 25 and ok_days >= 25, (x["XX-12"]["EW_STATUS"], x["XX-12"]["EW_CH"], ok_days))
check("warning: the other wells do not change", all(x[w]["EW_STATUS"] == e[w]["EW_STATUS"] and near(x[w]["EW_CH"], e[w]["EW_CH"]) for w in WATER if w not in ("XX-12", "XX-1")))
setc("Early_Warning", "C5", end - 80); doc.calculateAll()
check("warning: an older last day shows what was known then", warn()["XX-12"]["EW_STATUS"] not in ("ALARM", "WATCH"), warn()["XX-12"]["EW_STATUS"])
setc("Early_Warning", "C5", end); doc.calculateAll(); pc = tab("Early_Warning", "EW_WELL", 29, 28)
setc("Early_Warning", f"{pc[1]['EW_PT']}{next(r_['ROW'] for r_ in pc[0] if r_['EW_WELL'] == 'XX-2')}", 100); doc.calculateAll(); y = warn()["XX-2"]
check("warning: a rising reservoir pressure raises the II, for that well only", y["EW_PS"] == "your value" and y["EW_PU"] == 100 and y["EW_CH"] > x["XX-2"]["EW_CH"] + .1 and near(warn()["XX-11"]["EW_CH"], x["XX-11"]["EW_CH"]), (y["EW_CH"], x["XX-2"]["EW_CH"]))
check("warning: no formula errors", errors_in("Early_Warning", "A1:AC30") == "", errors_in("Early_Warning", "A1:AC30")[:100])

finish_part()

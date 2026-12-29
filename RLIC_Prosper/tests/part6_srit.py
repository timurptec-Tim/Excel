"""Part 6: step-rate tests in PROSPER (RunSRIT), with the wells, tests and failure paths that matter."""
import os
exec(open(os.path.join(HERE_T, "tests_common.py")).read())


def tab(sheet, key, width):
    a = rows(sheet, f"A1:{col_letter(width)}80"); k = next(i for i, r in enumerate(a) if r[0] == key)
    return [dict(zip(a[k], r)) for r in a[k + 1:] if r[0] != ""]


def steps(n): return sorted((r for r in tab("SRIT_Data", "SD_WELL", 49) if r["SD_TEST"] == n), key=lambda r: r["SD_RATE"])
def tests(): return {int(r["ST_NO"]): r for r in tab("SRIT_Analysis", "ST_WELL", 38) if isinstance(r["ST_NO"], float)}
def near(a, b, tol=1e-6): return isinstance(a, float) and abs(a - b) <= tol * max(1, abs(b))
def step_row(i): return 6 + i


set_all("RUN", "Y", only=("XX-1", "XX-2", "XX-3"))
t = tests()
check("srit: example tests are marked EXAMPLE and give a result", len(t) == 2 and all(x["ST_DATA"] == "EXAMPLE" and x["ST_RESULT"] == "GOOD" for x in t.values()) and near(t[1]["ST_PRES"], 1774.54, 1e-4) and near(t[1]["ST_II"], 18.435, 1e-3), t[1])
check("srit: the made-up example opens a fracture at its last step", [x["SD_STATUS"] for x in steps(2)] == ["fit"] * 4 + ["above fracture"] and t[2]["ST_FLO"] < t[2]["ST_FHI"])
check("srit: advice never uses example data", rows("SRIT_Analysis", "D27:D27")[0][0] == "EXAMPLE" and "Example data" in rows("SRIT_Analysis", "S27:S27")[0][0])
run("CalibratePI"); pi = res()["XX-1"]["CAL_PI"]
n0 = len(logrows())
run("RunSRIT")
t, a = tests(), steps(1)
check("srit: only the latest test runs by default", t[1]["ST_STATE"] == "OK" and t[2]["ST_STATE"] == "NOT RUN", (t[1]["ST_RUN"], t[2]["ST_STATE"]))
check("srit: today's model = calibrated PI at each step's IWHP", near(t[1]["ST_PI"], pi) and all(near(x["SD_Q_NOW"], mock_rate(pi, 2000, x["SD_WHP"], 4100)) for x in a), (t[1]["ST_PI"], pi, a[0]))
check("srit: SRIT model = II and reservoir pressure of the test", all(near(x["SD_Q_SRIT"], mock_rate(t[1]["ST_II"], t[1]["ST_PRES"], x["SD_WHP"], 4100)) for x in a), a[0])
e = lambda key: sum(abs(x[key] / x["SD_RATE"] - 1) for x in a) / 5
check("srit: typical errors add up", near(t[1]["ST_E_NOW"], e("SD_Q_NOW")) and near(t[1]["ST_E_SRIT"], e("SD_Q_SRIT")) and t[1]["ST_RUN"].startswith("5 of 5 steps"), (t[1]["ST_E_NOW"], e("SD_Q_NOW"), t[1]["ST_RUN"]))
lg = logrows()[n0:]
sets = [x for x in lg if x[1] == "XX-1" and x[2] == "SET"]; pit, prt = cell("Prosper_Map", f"G{map_row('PUSH', 'PI', 'WATER')}"), cell("Prosper_Map", f"G{map_row('PUSH', 'PRES')}")
last = lambda tag: float(str([x for x in sets if x[3] == tag][-1][4]))
check("srit: today's PI and reservoir pressure are put back in PROSPER memory", abs(last(pit) - pi) < 1e-6 and last(prt) == 2000, (last(pit), pi, last(prt)))
check("srit: each step runs at its own temperature", {92, 93, 94, 95, 96} <= {round(float(str(x[4]))) for x in sets if x[3] == cell("Prosper_Map", f"G{map_row('RUN', 'WHT')}")})
check("srit: never saves", not any("SAVEFILE" in str(x[3]) for x in lg) and saved("XX-1") == "")
check("srit: selected test shows PROSPER next to the measurement", [r[0] for r in rows("SRIT_Analysis", "J5:J9")] == [x["SD_Q_NOW"] for x in a] and [r[0] for r in rows("SRIT_Analysis", "K5:K9")] == [x["SD_Q_SRIT"] for x in a])
check("srit: no log errors", len(nok(lg)) == 0, nok(lg)[:3])
# edits make the run STALE
setc("SRIT_Data", f"E{step_row(2)}", 350); doc.calculateAll()
check("srit: an edited step -> STALE, no errors shown", tests()[1]["ST_STATE"] == "STALE" and tests()[1]["ST_E_NOW"] == "", tests()[1]["ST_STATE"])
setc("SRIT_Data", f"E{step_row(2)}", 345); doc.calculateAll()
check("srit: edit undone -> valid again", tests()[1]["ST_STATE"] == "OK")
# ALL tests, one real test on another well, one excluded step, one fractured step
real = [(3100, 190), (4600, 262), (6100, 338), (7600, 418)]
for i, (q, p) in enumerate(real):
    r = step_row(10 + i); setc("SRIT_Data", f"A{r}", "XX-2"); setc("SRIT_Data", f"B{r}", 46000.0); setc("SRIT_Data", f"C{r}", i + 1); setc("SRIT_Data", f"D{r}", q); setc("SRIT_Data", f"E{r}", p)
setc("SRIT_Data", f"H{step_row(0)}", "N"); setc("SRIT_Analysis", "B8", "ALL"); doc.calculateAll(); doc.calculateAll()
run("RunSRIT")
t = tests()
check("srit: ALL runs every usable test of every well", all(t[k]["ST_STATE"] == "OK" for k in (1, 2, 3)) and t[3]["ST_DATA"] == "real", {k: (t[k]["ST_STATE"], t[k]["ST_RUN"]) for k in t})
check("srit: an excluded step is neither used nor run", steps(1)[0]["SD_STATUS"] == "not used" and steps(1)[0]["SD_Q_NOW"] == "" and t[1]["ST_NFIT"] == 4 and t[1]["ST_RUN"].startswith("4 of 4"), (steps(1)[0], t[1]["ST_RUN"]))
b = steps(2)
check("srit: the fractured step is run but not judged", isinstance(b[4]["SD_Q_NOW"], float) and near(t[2]["ST_E_SRIT"], sum(abs(x["SD_Q_SRIT"] / x["SD_RATE"] - 1) for x in b[:4]) / 4), t[2]["ST_E_SRIT"])
w2 = next(r for r in rows("SRIT_Analysis", "A27:S39") if r[0] == "XX-2")
check("srit: a real test gives advice for its well", w2[3] == t[3]["ST_RESULT"] and (w2[18].startswith("Set Wells!PRES to") or "agrees" in w2[18] or "Weak" in w2[18]), w2)
# failures
mb = map_row("PUSH", "PRES"); g0 = cell("Prosper_Map", f"G{mb}"); setc("Prosper_Map", f"G{mb}", "PROSPER.SIN.NOPRES"); setc("SRIT_Analysis", "B8", "LATEST")
run("RunSRIT")
check("srit: reservoir pressure not readable -> stopped before anything is changed", tests()[1]["ST_STATE"] == "FAILED" and "could not be read" in tests()[1]["ST_RUN"], tests()[1]["ST_RUN"])
setc("Prosper_Map", f"G{mb}", g0)
rb_ = map_row("RESULT", "BHP"); g1 = cell("Prosper_Map", f"G{rb_}"); setc("Prosper_Map", f"G{rb_}", "PROSPER.OUT.NOBHP")
run("RunSRIT")
check("srit: no readable result -> FAILED, no half results", tests()[1]["ST_STATE"] == "FAILED" and all(x["SD_Q_NOW"] == "" and x["SD_Q_SRIT"] == "" for x in steps(1)), tests()[1]["ST_RUN"])
setc("Prosper_Map", f"G{rb_}", g1)
approve_all(); run("RunSRIT")
check("srit: approved well runs on the Excel inputs", all(near(x["SD_Q_NOW"], mock_rate(tests()[1]["ST_PI"], 1900, x["SD_WHP"], 4000)) for x in steps(1)[1:]), steps(1)[1])
check("srit: still nothing saved", backups() == [])
# empty sheet
S("SRIT_Data").getCellRangeByName("A6:I30").clearContents(1 + 2 + 4); doc.calculateAll(); doc.calculateAll()
check("srit: cleared data -> no tests, no errors", tests() == {} and all(r[3] == "NO TEST" for r in rows("SRIT_Analysis", "A27:D39")) and errors_in("SRIT_Data", "A1:AF200") == "" and errors_in("SRIT_Analysis", "A1:AK200") == ""
      and errors_in("SRIT_Trend", "A1:U60") == "", (errors_in("SRIT_Analysis", "A1:AK200")[:150], errors_in("SRIT_Trend", "A1:U60")[:150], len(tests())))
n0 = len(logrows()); run("RunSRIT")
check("srit: nothing to run -> no error, one warning that says so", "0 error(s) and 1 warning(s)" in cell("Control", "C23") and any("no usable step-rate test" in str(x[5]) for x in logrows()[n0:]), cell("Control", "C23"))

finish_part()

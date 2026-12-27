"""Part 5: PROSPER at other dates (Date_Check), Calibration_History, and the calibrated PI on wells that are not saved."""
import os
exec(open(os.path.join(HERE_T, "tests_common.py")).read())


def table(sheet, key):
    """Rows under a grey key row as dicts, until the first empty row."""
    a = rows(sheet, "A1:X400"); k = next(i for i, r in enumerate(a) if r[0] == key); out = []
    for r in a[k + 1:]:
        if r[0] == "" or r[1] == "": break
        out.append(dict(zip(a[k], r)))
    return out


def dates(w): return next(r for r in table("Date_Check", "DC_WELL") if r["DC_WELL"] == w)
def points(w): return [r for r in table("Date_Check", "PT_WELL") if r["PT_WELL"] == w]
def hist(): return table("Calibration_History", "H_TIME")
def summary(w): return next(r for r in rows("Calibration_History", "A6:K20") if r[0] == w)
def near(a, b, tol=1e-6): return isinstance(a, float) and abs(a - b) <= tol * max(1, abs(b))


set_all("RUN", "Y", only=("XX-1", "XX-2", "XX-3"))
check("history: empty to start with", hist() == [] and summary("XX-1")[1] == 0)
check("dates: NOT RUN to start with", all(r["DC_RESULT"] == "NOT RUN" for r in table("Date_Check", "DC_WELL")))
check("dates: six windows per well, all outside the calibration window by default", len(points("XX-1")) == 6 and all(p["PT_INCAL"] == "no" and p["PT_N"] >= 10 for p in points("XX-1")))

# ---------------------------------------------------------------- not calibrated, not approved: the .Out file as it is
run("RunOtherDates")
d, p = dates("XX-1"), points("XX-1")
check("dates: uncalibrated run uses the PI in the .Out file and says so", d["DC_PI"] == 10 and d["DC_CAL"] == "NO" and d["DC_NOTE"] == "6 of 6 windows run", d)
check("dates: PROSPER rate = simulator at the measured IWHP", all(near(x["PT_PR_RATE"], mock_rate(10, 2000, x["PT_WHP"], 4100)) and x["PT_USED"] == x["PT_WHP"] for x in p), p[0])
check("dates: PROSPER far off, native close -> CHECK PROSPER, 6 OF 6 OFF", d["DC_RESULT"] == "6 OF 6 OFF" and all(x["PT_MEANS"] == "CHECK PROSPER" for x in p), (d["DC_RESULT"], [x["PT_MEANS"] for x in p]))
check("dates: wells with RUN = N untouched", dates("XX-11")["DC_RESULT"] == "NOT RUN")
g = points("XX-3")
check("dates: gas injector compared with the measurement only", all(isinstance(x["PT_PR_RATE"], float) and x["PT_NATIVE"] == "n/a" and x["PT_MEANS"] in ("MATCH", "PROSPER OFF") for x in g) and dates("XX-3")["DC_CAL"] == "n/a", g[0])

# ---------------------------------------------------------------- calibrated in memory only (APPROVED = N, C10 = N)
run("CalibratePI")
h, r1 = hist(), res()["XX-1"]
check("history: one row per started calibration, skipped gas well not listed", [x["H_WELL"] for x in h] == ["XX-1", "XX-2"], [x["H_WELL"] for x in h])
x = h[0]; c = cal()["XX-1"]
check("history: accepted row holds the calibration", x["H_RESULT"] == "ACCEPTED" and x["H_PI"] == r1["CAL_PI"] and x["H_BEFORE"] == 10 and x["H_PR_RATE"] == r1["PR_RATE"] and x["H_PR_BHP"] == r1["PR_BHP"]
      and x["H_RATE"] == c["TEST_RATE"] and x["H_WHP"] == c["TEST_WHP"] and x["H_NATIVE"] == c["II_CAL"] and x["H_FROM"] == wget("XX-1", "CAL_START") and x["H_TO"] == wget("XX-1", "CAL_END")
      and abs(x["H_ERR"]) <= 0.002 and x["H_SRC"] == ".Out file" and x["H_SAVED"] == "no" and x["H_PRES"] == "" and x["H_INPUTS"] == "first accepted calibration" and x["H_CHANGE"] == "", x)
run("RunOtherDates")
d, p = dates("XX-1"), points("XX-1")
check("dates: calibrated PI is used although nothing was saved", near(d["DC_PI"], r1["CAL_PI"]) and d["DC_CAL"] == "YES" and saved("XX-1") == "", (d["DC_PI"], r1["CAL_PI"]))
check("dates: rates follow the calibrated PI", all(near(x["PT_PR_RATE"], mock_rate(r1["CAL_PI"], 2000, x["PT_WHP"], 4100)) for x in p))
e = [x["PT_PR_RATE"] / x["PT_RATE"] - 1 for x in p]
check("dates: errors, averages and range add up", all(near(x["PT_EPR"], y) for x, y in zip(p, e)) and near(d["DC_AVG"], sum(map(abs, e)) / 6) and near(d["DC_MAX"], max(map(abs, e)))
      and near(d["DC_E3"], e[2]) and near(d["DC_RANGE"], max(x["PT_WHP"] for x in p) - min(x["PT_WHP"] for x in p)) and d["DC_N"] == 6, d)
check("dates: within 5 % everywhere -> HOLDS", d["DC_RESULT"] == "HOLDS" and all(x["PT_MEANS"] == "MATCH" for x in p), (d["DC_RESULT"], e))
run("WHPSensitivity")
q = rows("Sensitivity", "G41:G45")
check("sensitivity: calibrated PI is used on a well that was not saved", all(near(q[i][0], mock_rate(r1["CAL_PI"], 2000, w_, 4100)) for i, w_ in enumerate((300, 400, 500, 600, 700))), (q, r1["CAL_PI"]))

# ---------------------------------------------------------------- windows: overlap, no data, edited, lower rates
b0 = rows("Date_Check", "B5:C6")
xl = lambda *a: (dt.date(*a) - dt.date(1899, 12, 30)).days
setc("Date_Check", "B5", xl(2026, 9, 1)); setc("Date_Check", "B6", xl(2026, 9, 30)); doc.calculateAll()
d, p = dates("XX-1"), points("XX-1")
check("dates: edited window -> STALE until rerun", p[0]["PT_MEANS"] == "STALE" and d["DC_RESULT"] == "STALE" and p[1]["PT_MEANS"] == "MATCH" and p[0]["PT_EPR"] == "", (p[0]["PT_MEANS"], d["DC_RESULT"]))
setc("Date_Check", "C5", xl(2020, 1, 1)); setc("Date_Check", "C6", xl(2020, 1, 31))
rng = S("Daily_Monitor").getCellRangeByName(f"B{dmrow(dt.date(2024, 11, 1))}:B{dmrow(dt.date(2024, 11, 30))}"); m0 = rng.getDataArray()
rng.setDataArray(tuple((v[0] * 0.8 if isinstance(v[0], float) else v[0],) for v in m0)); doc.calculateAll()
k = next(i for i, x in enumerate(points("XX-1")) if x["PT_FROM"] == xl(2024, 11, 1))
run("RunOtherDates")
d, p = dates("XX-1"), points("XX-1")
check("dates: window inside the calibration window is run but not counted", p[0]["PT_INCAL"] == "YES" and p[0]["PT_MEANS"] == "MATCH" and d["DC_N"] == 4, (p[0]["PT_INCAL"], d["DC_N"]))
check("dates: window without data -> NO DATA, not run", p[1]["PT_MEANS"] == "NO DATA" and p[1]["PT_RUN"] == "" and d["DC_NOTE"] == "5 of 5 windows run", (p[1], d["DC_NOTE"]))
check("dates: both models agree, measurement 20 % lower -> WELL CHANGED?", p[k]["PT_MEANS"] == "WELL CHANGED?" and p[k]["PT_EPR"] > 0.15 and d["DC_RESULT"] == "1 OF 4 OFF", (p[k], d["DC_RESULT"]))
rng.setDataArray(m0); setc("Date_Check", "B5", b0[0][0]); setc("Date_Check", "B6", b0[1][0]); setc("Date_Check", "C5", b0[0][1]); setc("Date_Check", "C6", b0[1][1]); doc.calculateAll(); doc.calculateAll()
one = dt.date(2024, 3, 5); row_ = rows("Daily_Monitor", f"B{dmrow(one)}:G{dmrow(one)}")[0]
setc("Date_Check", "B5", xl(2024, 3, 5)); setc("Date_Check", "B6", xl(2024, 3, 5)); doc.calculateAll()
check("dates: one-day window takes that day (minimum OK days does not block it)", row_[5] == "OK" and points("XX-1")[0]["PT_RATE"] == row_[0] and points("XX-1")[0]["PT_WHP"] == row_[1], (row_, points("XX-1")[0]))
setc("Date_Check", "B5", b0[0][0]); setc("Date_Check", "B6", b0[1][0]); doc.calculateAll()

# ---------------------------------------------------------------- approved: history says what changed
approve_all()
doc.calculateAll()
run("PushCalibrateAll")
h = hist(); x = h[2]
check("history: rows are added below, earlier rows untouched", len(h) == 4 and h[0]["H_PI"] == r1["CAL_PI"] and h[0]["H_MACRO"] == "Calibrate PI" and x["H_MACRO"] == "Push + calibrate", len(h))
check("history: change against the previous accepted PI, input source named", near(x["H_CHANGE"], x["H_PI"] / h[0]["H_PI"] - 1) and "Input source FILE -> EXCEL" in x["H_INPUTS"] and x["H_SRC"] == "EXCEL" and x["H_SAVED"] == "YES" and x["H_PRES"] == 1900, x)
wset("XX-1", "PRES", 1950); wset("XX-1", "TBG_ID", 3.5); doc.calculateAll()
run("CalibratePI")
x = [r for r in hist() if r["H_WELL"] == "XX-1"][-1]
check("history: changed inputs listed with old and new value", x["H_INPUTS"] == "Reservoir pressure 1900 -> 1950; Tubing ID 3.958 -> 3.5" and x["H_CHANGE"] > 0.1, (x["H_INPUTS"], x["H_CHANGE"]))
y = [r for r in hist() if r["H_WELL"] == "XX-2"][-1]
check("history: nothing changed -> 'none', PI unchanged", y["H_INPUTS"] == "none" and abs(y["H_CHANGE"]) < 0.003, (y["H_INPUTS"], y["H_CHANGE"]))
check("dates: calibration or inputs changed -> STALE", dates("XX-1")["DC_RESULT"] == "STALE", dates("XX-1")["DC_RESULT"])
wset("XX-1", "CAL_START", xl(2026, 9, 1)); doc.calculateAll()
run("CalibratePI")
x = [r for r in hist() if r["H_WELL"] == "XX-1"][-1]
check("history: a new test window alone is not an input change", x["H_INPUTS"] == "none" and x["H_FROM"] == xl(2026, 9, 1), (x["H_INPUTS"], x["H_FROM"]))
# ---------------------------------------------------------------- calibrations that fail stay in the history as such
last_ok = summary("XX-1")
setc("Control", "C14", 1e-12); setc("Control", "C15", 2)
run("CalibratePI")
x = [r for r in hist() if r["H_WELL"] == "XX-1"][-1]
check("history: NOT CONVERGED kept with its best trial PI, no result values", x["H_RESULT"] == "NOT CONVERGED" and x["H_PI"] > 0 and x["H_PR_RATE"] == "" and x["H_CHANGE"] == "" and x["H_SAVED"] == "no", x)
setc("Control", "C14", 0.002); setc("Control", "C15", 15)
mb = map_row("RESULT", "BHP"); t0 = cell("Prosper_Map", f"G{mb}"); setc("Prosper_Map", f"G{mb}", "PROSPER.OUT.NOBHP")
run("CalibratePI")
check("history: converged without BHP -> NOT ACCEPTED", [r for r in hist() if r["H_WELL"] == "XX-1"][-1]["H_RESULT"] == "NOT ACCEPTED")
run("RunOtherDates")
check("dates: BHP not readable -> FAILED, no half results", dates("XX-1")["DC_RESULT"] == "FAILED" and all(x["PT_PR_RATE"] == "" and x["PT_MEANS"] == "FAILED" for x in points("XX-1")), (dates("XX-1"), points("XX-1")[0]))
setc("Prosper_Map", f"G{mb}", t0)
s1 = summary("XX-1"); acc = [r for r in hist() if r["H_WELL"] == "XX-1" and r["H_RESULT"] == "ACCEPTED"]
check("history summary: counts, latest, first and changes", s1[1] == len(acc) == 4 and s1[2] == 2 and s1[4] == acc[-1]["H_PI"] == last_ok[4] and s1[7] == acc[0]["H_PI"] and s1[5] == acc[-1]["H_CHANGE"]
      and s1[6] == acc[-1]["H_INPUTS"] and near(s1[8], acc[-1]["H_PI"] / acc[0]["H_PI"] - 1) and s1[3] == acc[-1]["H_TIME"], s1)
sel = [r for r in rows("Calibration_History", "M6:R17") if r[0] != ""]
check("history: selected well in time order for the chart, each calibration its own bar", [r[1] for r in sel] == [a["H_PI"] for a in acc] and [r[5] for r in sel] == ["No. 1", "No. 2", "No. 3", "No. 4"], sel)
# ---------------------------------------------------------------- temperature not settable
mw = map_row("RUN", "WHT"); t1 = cell("Prosper_Map", f"G{mw}"); setc("Prosper_Map", f"G{mw}", "PROSPER.BADTAG.Temp")
run("RunOtherDates")
check("dates: temperature not set -> stopped, nothing calculated", dates("XX-1")["DC_RESULT"] == "FAILED" and "temperature" in dates("XX-1")["DC_NOTE"], dates("XX-1")["DC_NOTE"])
setc("Prosper_Map", f"G{mw}", t1)
run("RunOtherDates")
check("dates: rerun after the fix", dates("XX-1")["DC_CAL"] == "YES" and dates("XX-1")["DC_NOTE"] == "6 of 6 windows run" and dates("XX-1")["DC_RESULT"] != "STALE", dates("XX-1"))
nb = len(backups()); run("RunOtherDates")
check("dates: never saves (no backup, no save)", len(backups()) == nb and not any("SAVEFILE" in str(x[3]) for x in logrows()[-60:]))
check("no formula errors on the two sheets", errors_in("Date_Check", "A1:X160") == "" and errors_in("Calibration_History", "A1:W120") == "", (errors_in("Date_Check", "A1:X160")[:200], errors_in("Calibration_History", "A1:W120")[:200]))

finish_part()

"""Part 9: CO2 wells: PROSPER beside the equation of state, live changes, missing data, step-rate tests."""
import os
exec(open(os.path.join(HERE_T, "tests_common.py")).read())


def eos():
    """{label: (XX-3, XX-4)} of table 1 on Acid_Gas_EOS."""
    return {str(r[0]): (r[1], r[2]) for r in rows("Acid_Gas_EOS", "A15:C46") if r[0] != ""}


def item(t, k=0): return next(v for x, v in eos().items() if x.startswith(t))[k]
def tests():
    a = rows("AG_SRIT", "A30:AB70"); k = next(i for i, r in enumerate(a) if r[0] == "AT_WELL")
    return [dict(zip(a[k], r)) for r in a[k + 1:] if r[0] != ""]


def errors(): return {sh: e for sh, e in ((sh, errors_in(sh, ar)[:100]) for sh, ar in (("Acid_Gas_EOS", "A1:AB140"), ("AG_SRIT", "A1:AB100"), ("AG_SRIT_Data", "A1:X260"), ("AG_Calc", "A1:GZ1400"), ("Operating_Limits", "A1:AQ35"))) if e}
def near(a, b, tol): return isinstance(a, float) and abs(a - b) <= tol


b0, ii0 = item("BHP (psig)"), item("II (MM")
check("CO2: BHP and II of the shipped test point", near(b0, 2278, 8) and near(ii0, .0623, .001) and item("Status") == "SENSITIVE" and errors() == {}, (b0, ii0, item("Status"), errors()))
check("CO2: nothing from PROSPER yet", item("Verdict") == "not run" and item("PROSPER BHP") == "")
set_all("RUN", "Y", only=("XX-1", "XX-3", "XX-4"))
run("RunAtTestIWHP")
r = res()["XX-3"]; t_ = cal()["XX-3"]
check("CO2: PROSPER's rate and BHP arrive on the sheet", near(item("PROSPER rate"), r["RATE"], 1e-6) and near(item("PROSPER BHP"), r["BHP"], 1e-6) if "RATE" in r else near(item("PROSPER rate"), t_["PR_RATE"], 1e-6) and near(item("PROSPER BHP"), t_["PR_BHP"], 1e-6), (item("PROSPER rate"), item("PROSPER BHP"), t_))
q, b, e, d = (item(x) for x in ("PROSPER rate", "PROSPER BHP", "BHP of this sheet", "PROSPER minus"))
# the mock PROSPER is a water well: its BHP must be called different. Same rate, lower rate -> less friction -> the sheet's BHP lies between static and today's
check("CO2: BHP compared at PROSPER's own rate, a water-like column is found out", isinstance(e, float) and near(d, b - e, 1e-6) and abs(d) > 75 and item("Verdict") == "CHECK PVT" and (e > b0) == (q < t_["TEST_RATE"]), (q, b, e, d, item("Verdict")))
check("CO2: the native PI is still not pushed to a gas well", cal()["XX-3"]["PI_PUSH"] == "" and cal()["XX-3"]["II_CAL"] == "n/a")
# live changes
wset("XX-3", "WHT", 85); doc.calculateAll()
check("CO2: cooler wellhead -> heavier gas -> higher BHP, no longer that sensitive", item("BHP (psig)") > b0 + 250 and item("1 degF warmer") < 25, (item("BHP (psig)"), item("1 degF warmer")))
check("CO2: only that well moves", near(item("BHP (psig)", 1), 2358, 8), item("BHP (psig)", 1))
wset("XX-3", "WHT", 125); doc.calculateAll()
check("CO2: hot wellhead -> cannot inject this rate -> NO INJECTIVITY, no II, no limit, no errors", item("Status") == "NO INJECTIVITY" and item("II (MM") == "" and rows("Operating_Limits", "B27:B27")[0][0] == "NO MODEL" and errors() == {}, (item("Status"), item("II (MM"), errors()))
wset("XX-3", "WHT", 100)
wset("XX-3", "CO2", 80); doc.calculateAll()
check("CO2: CO2 + H2S above 100 % -> CHECK COMPOSITION, no errors", item("Status") == "CHECK COMPOSITION" and errors() == {}, (item("Status"), errors()))
wset("XX-3", "CO2", 60); wset("XX-3", "GAS_SG", 1.10); doc.calculateAll()
check("CO2: gas gravity that cannot fit is reported with the gravity that would", "gives gravity" in item("Gas gravity") and errors() == {}, item("Gas gravity"))
wset("XX-3", "GAS_SG", 1.35)
for k, was in (("WHT", 100), ("TBG_ID", 2.992), ("PRES", 1900), ("TRES", 180), ("TVD_PERF", 6500), ("RW", .354)):
    wset("XX-3", k, ""); doc.calculateAll()
    check(f"CO2: {k} missing -> NO DATA, no errors, the other well unchanged", item("Status") == "NO DATA" and item("BHP (psig)") == "" and errors() == {} and near(item("BHP (psig)", 1), 2358, 8), (item("Status"), errors()))
    wset("XX-3", k, was)
for k in ("CO2", "H2S", "GAS_SG"): wset("XX-3", k, "")
doc.calculateAll(); check("CO2: no composition at all -> not OK, no errors", item("Status") != "OK" and errors() == {}, (item("Status"), errors()))
for k, was in (("CO2", 60), ("H2S", 30), ("GAS_SG", 1.35)): wset("XX-3", k, was)
wset("XX-3", "CAL_START", 60000); doc.calculateAll()
check("CO2: no test point -> NO DATA, but the step-rate tests stay", item("Status") == "NO DATA" and tests()[1]["AT_RESULT"] == "GOOD" and errors() == {}, (item("Status"), [x["AT_RESULT"] for x in tests()], errors()))
wset("XX-3", "CAL_START", t_["CAL_START"] if "CAL_START" in t_ else 46220); doc.calculateAll()
check("CO2: everything typed back -> same BHP and II as at the start", near(item("BHP (psig)"), b0, 1e-6) and near(item("II (MM"), ii0, 1e-9), (item("BHP (psig)"), b0))
# step-rate tests
t = tests()
check("CO2 SRIT: the low-pressure example is refused, the high-pressure one gives II and Pres back", [x["AT_RESULT"] for x in t] == ["2 PHASES POSSIBLE", "GOOD"] and near(t[1]["AT_II"], ii0, .002) and near(t[1]["AT_PRES"], 1900, 20), t)
setc("AG_SRIT", "B5", 3); doc.calculateAll()
check("CO2 SRIT: a poorer thermometer (3 F) spoils that test too", tests()[1]["AT_RESULT"] == "TEMPERATURE-SENSITIVE" and tests()[1]["AT_USE"] == "no", tests()[1])
setc("AG_SRIT", "B5", 1)
for i, r_ in enumerate(range(16, 21)):
    for c, v in zip("ABCDEF", ("XX-4", 46000, i + 1, 24 + 2 * i, 1300 + 60 * i, 98)): setc("AG_SRIT_Data", f"{c}{r_}", v)
setc("AG_SRIT_Data", "F18", ""); setc("AG_SRIT_Data", "G20", "N"); doc.calculateAll()
s = rows("AG_SRIT_Data", "A16:P20"); x = tests()[2]
check("CO2 SRIT: a step without temperature is refused, 'N' is left out, another well is a new test", [r_[15] for r_ in s] == ["used", "used", "TEMPERATURE?", "used", "not used"] and x["AT_WELL"] == "XX-4" and x["AT_NO"] == 3 and x["AT_N"] == 3 and errors() == {}, ([r_[15] for r_ in s], x, errors()))
setc("AG_SRIT_Data", "F18", 98); setc("AG_SRIT_Data", "D19", ""); setc("AG_SRIT_Data", "D17", ""); doc.calculateAll()
check("CO2 SRIT: two steps are too few", tests()[2]["AT_RESULT"] == "TOO FEW STEPS" and [r_[15] for r_ in rows("AG_SRIT_Data", "A16:P19")] == ["used", "CHECK ROW", "used", "CHECK ROW"] and errors() == {}, (tests()[2], errors()))
run("ExtendDateRange")
check("CO2: sheets survive a longer date range", near(item("BHP (psig)"), b0, 1e-6) and errors() == {}, (item("BHP (psig)"), errors()))
check("CO2: no log errors except none", nok(logrows()) == [], nok(logrows())[:3])

finish_part()

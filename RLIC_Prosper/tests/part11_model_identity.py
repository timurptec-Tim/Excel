"""Part 11: a calibration and its results stay tied to the model they were made with; odd answers, Esc, blank step temperatures and shared files."""
import os
exec(open(os.path.join(HERE_T, "tests_common.py")).read())
near = lambda a, b, t=1e-6: isinstance(a, float) and isinstance(b, float) and abs(a - b) <= t * max(1, abs(b))
touch = lambda w: os.utime(os.path.join(FILES, w + ".Out"), (os.stat(os.path.join(FILES, w + ".Out")).st_atime + 120, os.stat(os.path.join(FILES, w + ".Out")).st_mtime + 120))
sets = lambda lg, tag: [x[4] for x in lg if x[2] == "SET" and x[3] == tag]
def do(name): n = len(logrows()); run(name); return logrows()[n:]


approve_all(); set_all("RUN", "Y", only=("XX-1",))
do("PushCalibrateAll"); r, c = res()["XX-1"], cal()["XX-1"]
check("setup: XX-1 calibrated and saved", c["PI_STATE"] == "CURRENT" and "saved (backup" in r["STATUS"], r["STATUS"])
check("results carry the inputs they were made with", r["RES_SIG"] == c["CAL_SIG_NOW"] and isinstance(c["D_RATE"], float) and isinstance(c["D_BHP"], float), (r["RES_SIG"][-30:], c["D_RATE"]))

# ------------------------------------------------ results of a run stop counting when the inputs change
wset("XX-1", "TBG_ID", 3.5); doc.calculateAll(); c = cal()["XX-1"]; v_ = rows("Well_Summary", "A5:V5")[0]
check("input changed: PROSPER against test and against native say 'outdated'", (c["D_RATE"], c["D_BHP"], v_[21]) == ("outdated",) * 3, (c["D_RATE"], c["D_BHP"], v_[20:]))
wset("XX-1", "TBG_ID", 3.958); doc.calculateAll()
check("input put back: the comparison is back", isinstance(cal()["XX-1"]["D_RATE"], float))

# ------------------------------------------------ .Out file changed by somebody else, then 'Push inputs' with save
touch("XX-1"); do("PushInputs"); r, c = res()["XX-1"], cal()["XX-1"]
check("file changed outside, then pushed and saved: the calibration stays INVALID", "saved (backup" in r["STATUS"] and str(r["CAL_CHECK"]).startswith("INVALID") and c["PI_STATE"] == "OUTDATED" and near(c["PI_PUSH"], c["II_CAL"]), (r["STATUS"], r["CAL_CHECK"], c["PI_STATE"]))
do("PullInputs"); check("still INVALID at the next macro", str(res()["XX-1"]["CAL_CHECK"]).startswith("INVALID") and cal()["XX-1"]["PI_STATE"] == "OUTDATED", res()["XX-1"]["CAL_CHECK"])
do("CalibratePI"); do("PushInputs"); check("recalibrated, pushed and saved by the macros: CURRENT", cal()["XX-1"]["PI_STATE"] == "CURRENT" and res()["XX-1"]["CAL_CHECK"] == "OK", res()["XX-1"]["CAL_CHECK"])

# ------------------------------------------------ Control!C21 = N: work on the inputs in the .Out file
setc("Control", "C21", "N"); doc.calculateAll(); s0 = saved("XX-1"); lg = do("PushCalibrateAll")
check("C21 = N: 'Push + calibrate' does not start, and says why", saved("XX-1") == s0 and len(nok(lg)) == 1 and "C21" in str(nok(lg)[0][5]), lg)
do("CalibratePI"); c = cal()["XX-1"]
check("C21 = N: 'Calibrate PI' gives a CURRENT calibration on the file's inputs", c["PI_STATE"] == "CURRENT" and res()["XX-1"]["CAL_SIG"].endswith("|SRC=FILE"), c["PI_STATE"])
lg = do("PushInputs"); c = cal()["XX-1"]; pi_ = map_row("PUSH", "PI", "WATER"); tag = cell("Prosper_Map", f"G{pi_}")
check("C21 = N: 'Push inputs' puts the native II with the Excel inputs, not the PI found with other inputs", near(float(sets(lg, tag)[-1]), c["II_CAL"], 1e-5) and any("native II pushed" in str(x[5]) for x in lg), (sets(lg, tag), c["II_CAL"]))
check("C21 = N: the old calibration does not survive that push", c["PI_STATE"] == "OUTDATED" and str(res()["XX-1"]["CAL_CHECK"]).startswith("INVALID"), (c["PI_STATE"], res()["XX-1"]["CAL_CHECK"]))
setc("Control", "C21", "Y"); doc.calculateAll()

# ------------------------------------------------ a calibration that was not saved is still used by 'Run at test IWHP'
wset("XX-1", "APPROVED", "N"); doc.calculateAll(); do("CalibratePI"); r0 = res()["XX-1"]; do("RunAtTestIWHP"); r = res()["XX-1"]
check("run at test IWHP: unsaved calibrated PI is used (rate = test rate)", near(r["PR_PI"], r0["CAL_PI"]) and near(r["PR_RATE"], cal()["XX-1"]["TEST_RATE"], .003) and isinstance(cal()["XX-1"]["D_RATE"], float), (r["PR_PI"], r0["CAL_PI"], r["PR_RATE"]))
wset("XX-1", "APPROVED", "Y"); doc.calculateAll()

# ------------------------------------------------ PROSPER answers that are not values
mb = map_row("RESULT", "BHP"); t0 = cell("Prosper_Map", f"G{mb}"); setc("Prosper_Map", f"G{mb}", "PROSPER.OUT.SYS.Results[0].Sol.NoValue"); do("RunAtTestIWHP")
check("3.4E+35 ('no value') is not a BHP", res()["XX-1"]["PR_BHP"] == "" and st("XX-1").startswith("Calculation done but required results"), (res()["XX-1"]["PR_BHP"], st("XX-1")))
setc("Prosper_Map", f"G{mb}", t0)
mp = map_row("PULL", "PRES"); t0 = cell("Prosper_Map", f"G{mp}"); p0 = wget("XX-1", "PRES"); setc("Control", "C20", "Y")
for tg, what in (("PROSPER.OUT.SYS.Results[0].Sol.Text", "a text"), ("PROSPER.TEST.Empty", "nothing"), ("PROSPER.TEST.Unknown", "an error")):
    setc("Prosper_Map", f"G{mp}", tg); lg = do("PullInputs"); ic = input_check()["XX-1"]
    check(f"PROSPER returns {what} for the reservoir pressure: FAILED, INCOMPLETE, Wells not overwritten, a warning", ic["Reservoir pressure"] == "FAILED" and ic["Result"] == "INCOMPLETE" and wget("XX-1", "PRES") == p0 and not nok(lg) and any(str(x[5]).startswith("WARN") for x in lg), (ic["Result"], ic["Reservoir pressure"], wget("XX-1", "PRES"), nok(lg)[:2]))
setc("Prosper_Map", f"G{mp}", t0); setc("Control", "C20", "N"); do("PullInputs"); check("readback: tag restored -> ALL SAME", input_check()["XX-1"]["Result"] == "ALL SAME", input_check()["XX-1"])

# ------------------------------------------------ two wells with the same .Out file
wset("XX-2", "PROSPER_FILE", "xx-1.OUT"); doc.calculateAll(); lg = do("RunAtTestIWHP")
check("one file named for two wells: not opened, the other well is named", "Could not open" in st("XX-1") and any("Same PROSPER file as well XX-2" in str(x[5]) for x in lg), (st("XX-1"), nok(lg)[:1]))
wset("XX-2", "PROSPER_FILE", "XX-2.Out"); doc.calculateAll()

# ------------------------------------------------ a step without temperature
sk = [str(x) for x in rows("SRIT_Data", "A5:BZ5")[0]]; col = {k: col_letter(i + 1) for i, k in enumerate(sk) if k}; first = next(i for i in range(6, 60) if cell("SRIT_Data", f"A{i}") == "XX-1")
wset("XX-1", "WHT", 88); same_ = [i for i in range(first, 60) if cell("SRIT_Data", f"A{i}") == "XX-1"]; hit = same_[2]; old = cell("SRIT_Data", f"{col['SD_WHT']}{hit}")
S("SRIT_Data").getCellRangeByName(f"{col['SD_WHT']}{hit}").setString(""); doc.calculateAll(); lg = do("RunSRIT"); wt = cell("Prosper_Map", f"G{map_row('RUN', 'WHT')}"); ts = [float(x) for x in sets(lg, wt)]
check("step without temperature: PROSPER gets the temperature on Wells, as the sheet does", 88.0 in ts[1:], ts)
setc("SRIT_Data", f"{col['SD_WHT']}{hit}", old); wset("XX-1", "WHT", 95); doc.calculateAll()
set_all("RUN", "Y", only=("XX-7",)); lg = do("RunSRIT"); check("no step-rate test for the wells to run: a warning, not a silent success", any("no usable step-rate test" in str(x[5]) for x in lg) and "no errors" not in cell("Control", "C23"), cell("Control", "C23"))
set_all("RUN", "Y", only=("XX-1",))

# ------------------------------------------------ Esc, and calculation left on manual
call("TestSupport", "TS_Set", False, "ESC", ""); b0 = saved("XX-1"); do("CalibratePI")
check("Esc during a run: the run is ABORTED, nothing saved, calculation is automatic again", "ABORTED" in cell("Control", "C23") and saved("XX-1") == b0 and doc.isAutomaticCalculationEnabled(), cell("Control", "C23"))
call("TestSupport", "TS_Set", False, "", ""); doc.enableAutomaticCalculation(False); do("RunAtTestIWHP")
check("the next macro runs, also when calculation was left on manual", st("XX-1").startswith("System calc OK") and doc.isAutomaticCalculationEnabled(), (st("XX-1"), doc.isAutomaticCalculationEnabled()))
finish_part()

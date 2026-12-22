"""V2 macro tests: the V1 behaviour checks plus one regression test per audit finding (BUG-xx)."""
import os, glob, datetime as dt
exec(open(os.path.join(HERE_T, "tests_common.py")).read())
PASS, FAIL = [], []


def check(name, cond, info=""):
    (PASS if cond else FAIL).append(name)
    print(("  PASS " if cond else "  FAIL ") + name + ("" if cond else f"   -> {str(info)[:400]}"))


WORK = os.path.dirname(FILES)
BACKUP = os.path.join(WORK, "backup")
K = 9e-7
def ph(tvd): return 63.9227 / 144 * tvd
WATER = [w for w in wells if w not in ("XX-3", "XX-4")]
D0 = dt.date(2023, 10, 15)                       # first Daily_Monitor date (row 5)
def dmrow(d): return 5 + (d - D0).days
def backups(): return sorted(glob.glob(os.path.join(BACKUP, "*")))
def st(w): return str(res()[w]["STATUS"])
call("TestSupport", "TS_Set", False, "", "")
dm0 = rows("Daily_Monitor", "A5:N1100")            # A date, B/C XX-1 rate/IWHP, M/N XX-2 rate/IWHP
c0 = cal()

# ============================================================ BUG-05 README column
txt = " ".join(str(v) for r in rows("README", "A1:C120") for v in r)
check("BUG-05 README: OpenServer strings go in column G", "paste it in column G" in txt and "column F" in txt and "Do not type in column F" in txt)

# ============================================================ BUG-04 protected defaults
check("BUG-04 default: Control!C10 = N (no save)", cell("Control", "C10") == "N", cell("Control", "C10"))
check("BUG-04 default: every well APPROVED = N", all(wel()[w]["APPROVED"] == "N" for w in wells))
run("PushInputs")
r = res()
check("BUG-04 unapproved: nothing pushed", all(str(r[w]["STATUS"]).startswith("Not pushed: Excel inputs not approved") for w in wells), [r[w]["STATUS"] for w in wells][:2])
check("BUG-04 unapproved: no file saved", all(saved(w) == "" for w in wells))
run("RunAtTestIWHP")
r, c = res(), cal()
exp = mock_rate(10, 2000, c["XX-1"]["TEST_WHP"], 4100)        # PROSPER file values (mock defaults), not Excel placeholders
check("BUG-04 unapproved: run uses the .Out inputs", abs(r["XX-1"]["PR_RATE"] - exp) < 1e-3 * exp, (r["XX-1"]["PR_RATE"], exp))
check("BUG-04 unapproved: status says file inputs used", all("APPROVED = N" in str(r[w]["STATUS"]) and str(r[w]["STATUS"]).startswith("System calc OK") for w in wells), r["XX-1"]["STATUS"])
check("traceability: PI found in .Out recorded", r["XX-1"]["PI_FILE"] == 10, r["XX-1"]["PI_FILE"])

# ============================================================ approved workflow (V1 checks + V2 traceability)
set_all("APPROVED", "Y")
setc("Control", "C10", "Y")
setc("Control", "C26", BACKUP)
setc("Control", "C25", FILES + "/TEMPLATE_GAS.Out")
n_log = len(logrows())
run("PushInputs")
r = res()
check("push: all wells pushed and saved with backup", all(str(r[w]["STATUS"]).startswith("Inputs pushed; saved (backup: ") for w in wells), [r[w]["STATUS"] for w in wells][:2])
check("push: no log errors", len(nok(logrows()[n_log:])) == 0, nok(logrows()[n_log:])[:3])
check("push: files saved", all(saved(w) != "" for w in wells))
bk = backups()
check("BUG-04 backup: one timestamped copy per well before saving", len(bk) == 15 and all(os.path.basename(b).split("_2026")[0] in wells for b in bk), [os.path.basename(b) for b in bk][:3])
check("BUG-04 backup: path recorded in LAST_BACKUP", all(str(r[w]["LAST_BACKUP"]).startswith(BACKUP) for w in wells), r["XX-1"]["LAST_BACKUP"])
check("BUG-19 push clears the previous rate / BHP / result time", all(r[w]["PR_RATE"] == "" and r[w]["PR_BHP"] == "" and r[w]["RESULT_TIME"] == "" for w in wells), r["XX-1"])

run("RunAtTestIWHP")
r, c = res(), cal()
exp = mock_rate(c["XX-1"]["II_CAL"], 1900, c["XX-1"]["TEST_WHP"], 4000, K)
check("run: XX-1 uses pushed inputs", abs(r["XX-1"]["PR_RATE"] - exp) < 1e-3 * exp, (r["XX-1"]["PR_RATE"], exp))
check("run: PR_PI read back = native II (not calibrated yet)", abs(r["XX-1"]["PR_PI"] - c["XX-1"]["II_CAL"]) < 1e-6, r["XX-1"]["PR_PI"])
check("run: status OK all wells, Excel inputs pushed", all(str(r[w]["STATUS"]) == "System calc OK [Excel inputs pushed]" for w in wells), [(w, r[w]["STATUS"]) for w in wells if r[w]["STATUS"] != "System calc OK [Excel inputs pushed]"][:2])
check("traceability: RESULT_TIME written", all(isinstance(r[w]["RESULT_TIME"], float) for w in wells))

run("CalibratePI")
r, c = res(), cal()
bad = []
for w in WATER:
    q, whp = c[w]["TEST_RATE"], c[w]["TEST_WHP"]
    pi_exact = q / (whp + ph(4000) - K * q * q - 1900)
    if not (str(r[w]["STATUS"]).startswith("Calibrated") and abs(r[w]["ERR"]) <= 0.002 and abs(r[w]["PR_PI"] - pi_exact) / pi_exact < 0.005):
        bad.append((w, r[w]["PR_PI"], pi_exact, r[w]["STATUS"]))
check("calibrate: 13 water wells converge to exact PI (+-0.5%)", not bad, bad)
check("calibrate: saved after backup", all("saved (backup: " in str(r[w]["STATUS"]) for w in WATER), r["XX-1"]["STATUS"])
check("calibrate: gas wells skipped as warning", all(str(r[w]["STATUS"]).startswith("Skipped") for w in ("XX-3", "XX-4")))
check("calibrate: PR_RATE within tol of test", all(abs(r[w]["PR_RATE"] / c[w]["TEST_RATE"] - 1) <= 0.0021 for w in WATER))
check("BUG-08 calibration recorded: CAL_PI, CAL_TIME, signature", all(r[w]["CAL_PI"] == r[w]["PR_PI"] and isinstance(r[w]["CAL_TIME"], float) and len(str(r[w]["CAL_SIG"])) > 20 for w in WATER))
check("BUG-08 PI_STATE = CURRENT and PI_PUSH = calibrated PI", all(c[w]["PI_STATE"] == "CURRENT" and abs(c[w]["PI_PUSH"] - r[w]["CAL_PI"]) < 1e-9 for w in WATER), [(w, c[w]["PI_STATE"]) for w in WATER][:3])
print("   iterations:", sorted({r[w]["ITER"] for w in WATER}))
run("RunAtTestIWHP")
r, c = res(), cal()
check("rerun: rate = test rate (matched PI persisted)", all(abs(r[w]["PR_RATE"] / c[w]["TEST_RATE"] - 1) < 0.0021 for w in WATER))
check("rerun: ITER/ERR cleared on run", r["XX-1"]["ITER"] == "" and r["XX-1"]["ERR"] == "", r["XX-1"])
t_res = r["XX-1"]["RESULT_TIME"]
run("PullInputs")
rb = [x for x in rows("Prosper_Readback", "A4:G400") if x[0] != ""]
r = res()
check("pull: readback rows written", len(rb) >= 13 * 5, len(rb))
check("pull: PI diff ~0", all(abs(x[5]) < 1e-6 for x in rb if x[1] == "PI"))
check("pull: PRES diff 0", all(abs(x[5]) < 1e-9 for x in rb if x[1] == "PRES"))
check("BUG-19 pull keeps results and their own RESULT_TIME", r["XX-1"]["RESULT_TIME"] == t_res and isinstance(r["XX-1"]["PR_RATE"], float), (r["XX-1"]["RESULT_TIME"], t_res))

run("WHPSensitivity")
sens = rows("Sensitivity", "D41:J45")
r = res()
exp = [mock_rate(r["XX-1"]["PR_PI"], 1900, w_, 4000, K) for w_ in (300, 400, 500, 600, 700)]
check("sens: PROSPER rates written", all(abs(sens[i][3] - exp[i]) < 1e-3 * exp[i] for i in range(5)), (sens, exp))
check("sens: rate diff column numeric", all(isinstance(sens[i][5], float) for i in range(5)), sens)
check("BUG-17 sens: run well + IWHP used recorded", cell("Sensitivity", "H39") == "XX-1" and [s[6] for s in sens] == [300, 400, 500, 600, 700], (cell("Sensitivity", "H39"), [s[6] for s in sens]))
check("V2-08 sens: run status COMPLETE (5/5)", cell("Sensitivity", "I39") == "COMPLETE (5/5)", cell("Sensitivity", "I39"))
wset("XX-1", "PRES", 2200); doc.calculateAll()
check("V2-07 sens: model input changed (Pres) -> STALE, no rate diff", str(cell("Sensitivity", "I39")).startswith("STALE") and all(x[5] == "" for x in rows("Sensitivity", "D41:J45")), cell("Sensitivity", "I39"))
wset("XX-1", "PRES", 1900); doc.calculateAll()
check("V2-07 sens: input restored -> COMPLETE again", cell("Sensitivity", "I39") == "COMPLETE (5/5)", cell("Sensitivity", "I39"))
setc("Control", "C18", "XX-2"); doc.calculateAll()
sens2 = rows("Sensitivity", "D41:J45")
check("BUG-17 sens: other well selected -> STALE and no rate diff", str(cell("Sensitivity", "I39")).startswith("STALE") and all(s[5] == "" for s in sens2), (cell("Sensitivity", "I39"), [s[5] for s in sens2]))
setc("Control", "C18", "XX-1"); setc("Sensitivity", "J2", 350); doc.calculateAll()
check("BUG-17 sens: IWHP case edited -> STALE", str(cell("Sensitivity", "I39")).startswith("STALE"), cell("Sensitivity", "I39"))
setc("Sensitivity", "J2", 300); doc.calculateAll()
setc("Sensitivity", "L2", "x")
run("WHPSensitivity")
check("V2-08 sens: one IWHP case not calculated -> PARTIAL (4/5)", str(cell("Sensitivity", "I39")).startswith("PARTIAL (4/5)"), cell("Sensitivity", "I39"))
setc("Sensitivity", "L2", 500)
run("WHPSensitivity")

call("TestSupport", "TS_Set", True, "", "")
run("RunAtTestIWHP")
r = res()
check("noasync: fallback to DoCommand works", all(str(r[w]["STATUS"]).startswith("System calc OK") for w in wells))
call("TestSupport", "TS_Set", False, "XX-2.Out", "")
run("RunAtTestIWHP")
r = res()
check("calcfail: XX-2 reports failure", "failed" in str(r["XX-2"]["STATUS"]), r["XX-2"]["STATUS"])
check("calcfail: XX-2 stale results cleared", r["XX-2"]["PR_RATE"] == "" and r["XX-2"]["PR_BHP"] == "" and r["XX-2"]["RESULT_TIME"] == "", r["XX-2"])
check("calcfail: other wells OK", str(r["XX-11"]["STATUS"]).startswith("System calc OK"), r["XX-11"]["STATUS"])
call("TestSupport", "TS_Set", False, "", "")
setc("Control", "C14", 1e-12); setc("Control", "C15", 2)
r_before = res()["XX-1"]["PR_PI"]; s_before = saved("XX-1")
run("CalibratePI")
r, c = res(), cal()
check("nonconv: status NOT converged", st("XX-1").startswith("NOT converged"), st("XX-1"))
check("BUG-06 / V2-04 nonconv: memory reset read back, file PI reported", "PROSPER memory reset to the pre-calibration PI" in st("XX-1") and "(read back OK)" in st("XX-1")
      and "The .Out file was not saved and still holds PI" in st("XX-1"), st("XX-1"))
check("nonconv: PR_PI restored", abs(r["XX-1"]["PR_PI"] - r_before) < 1e-9, (r["XX-1"]["PR_PI"], r_before))
check("nonconv: file not re-saved", saved("XX-1") == s_before)
check("nonconv: earlier calibration stays CURRENT", c["XX-1"]["PI_STATE"] == "CURRENT", c["XX-1"]["PI_STATE"])
setc("Control", "C14", 0.002); setc("Control", "C15", 15)

# ============================================================ BUG-08 outdated calibration
wset("XX-1", "PRES", 1950); doc.calculateAll(); c = cal()
check("BUG-08 input changed -> PI_STATE OUTDATED, PI_PUSH falls back to native II", c["XX-1"]["PI_STATE"] == "OUTDATED" and abs(c["XX-1"]["PI_PUSH"] - c["XX-1"]["II_CAL"]) < 1e-9, (c["XX-1"]["PI_STATE"], c["XX-1"]["PI_PUSH"], c["XX-1"]["II_CAL"]))
wset("XX-1", "PRES", 1900); doc.calculateAll(); c = cal()
check("BUG-08 input restored -> CURRENT again", c["XX-1"]["PI_STATE"] == "CURRENT", c["XX-1"]["PI_STATE"])

# ============================================================ failure paths on 3 wells (faster)
set_all("RUN", "Y", only=("XX-1", "XX-2", "XX-3"))
# ---- BUG-01 / BUG-02: a required input fails
mr = map_row("PUSH", "TBG_ID"); tag0 = cell("Prosper_Map", f"G{mr}")
setc("Prosper_Map", f"G{mr}", "PROSPER.BADTAG.TID")
s_before = {w: saved(w) for w in ("XX-1", "XX-2")}; nb = len(backups())
run("PushInputs")
check("BUG-01 push failure: status INCOMPLETE + NOT SAVED", st("XX-1").startswith("Push INCOMPLETE") and "NOT SAVED" in st("XX-1"), st("XX-1"))
check("BUG-01 push failure: file not saved, no backup", all(saved(w) == s_before[w] for w in s_before) and len(backups()) == nb)
run("RunAtTestIWHP")
check("BUG-02 run stops when required input fails", st("XX-1").startswith("Stopped: required inputs could not be pushed") and res()["XX-1"]["PR_RATE"] == "", st("XX-1"))
run("CalibratePI")
check("BUG-02 calibration not started when required input fails", st("XX-1").startswith("Stopped: required inputs could not be pushed") and res()["XX-1"]["ITER"] == "", st("XX-1"))
run("PushCalibrateAll")
check("BUG-02 push+calibrate stops when required input fails", st("XX-1").startswith("Stopped: required inputs could not be pushed"), st("XX-1"))
check("BUG-01/02 still nothing saved", all(saved(w) == s_before[w] for w in s_before) and len(backups()) == nb)
setc("Prosper_Map", f"J{mr}", "N")
n_log = len(logrows())
run("PushInputs")
check("Required = N: failed row is a warning, push completes", st("XX-1").startswith("Inputs pushed") and any("BADTAG" in str(x[3]) and str(x[5]).startswith("WARN") for x in logrows()[n_log:]), st("XX-1"))
setc("Prosper_Map", f"G{mr}", tag0); setc("Prosper_Map", f"J{mr}", "Y")

# ---- BUG-06: current PI cannot be read -> calibration not started
mp = map_row("PUSH", "PI", "WATER"); ptag0 = cell("Prosper_Map", f"G{mp}")
setc("Prosper_Map", f"G{mp}", "PROSPER.NOPI.Pindex"); wset("XX-1", "APPROVED", "N")
run("CalibratePI")
check("BUG-06 PI unreadable: calibration not started, nothing claimed restored", "Current PI could not be read" in st("XX-1") and "not started" in st("XX-1") and "restored" not in st("XX-1"), st("XX-1"))
setc("Prosper_Map", f"G{mp}", ptag0); wset("XX-1", "APPROVED", "Y")

# ---- BUG-07: converged but BHP result unreadable
mb = map_row("RESULT", "BHP"); btag0 = cell("Prosper_Map", f"G{mb}")
setc("Prosper_Map", f"G{mb}", "PROSPER.OUT.NOBHP")
s_before = saved("XX-1"); rec0 = {k: res()["XX-1"][k] for k in ("CAL_TIME", "CAL_PI", "CAL_SIG", "CAL_MODEL")}
run("CalibratePI")
check("BUG-07 / V2-01 converged with missing BHP: NOT accepted", st("XX-1").startswith("PI converged at") and "NOT accepted" in st("XX-1"), st("XX-1"))
check("V2-01 calibration record unchanged (CAL_TIME / PI / signature / model)", all(res()["XX-1"][k] == rec0[k] for k in rec0), (rec0, {k: res()["XX-1"][k] for k in rec0}))
check("BUG-07 file not saved", saved("XX-1") == s_before)
run("RunAtTestIWHP")
check("BUG-07 run with missing BHP: reported, no RESULT_TIME", st("XX-1").startswith("Calculation done but required results could not be read") and res()["XX-1"]["RESULT_TIME"] == "", st("XX-1"))
check("V2-05 Prosper_Map tag changed -> CAL_CHECK INVALID, PI_STATE OUTDATED", str(res()["XX-1"]["CAL_CHECK"]).startswith("INVALID: Prosper_Map") and cal()["XX-1"]["PI_STATE"] == "OUTDATED", (res()["XX-1"]["CAL_CHECK"], cal()["XX-1"]["PI_STATE"]))
# ---- V2-03: a result that is text ("No Solution") is not a result
setc("Prosper_Map", f"G{mb}", "PROSPER.OUT.SYS.Results[0].Sol.Text")
run("RunAtTestIWHP")
check("V2-03 text result: calculation not reported OK, BHP blank", st("XX-1").startswith("Calculation done but required results could not be read") and res()["XX-1"]["PR_BHP"] == ""
      and any("not a number" in str(x[5]) for x in logrows()[-40:]), (st("XX-1"), res()["XX-1"]["PR_BHP"]))
run("CalibratePI")
check("V2-03 text result: calibration NOT accepted", "NOT accepted" in st("XX-1") and res()["XX-1"]["CAL_TIME"] == rec0["CAL_TIME"], st("XX-1"))
setc("Prosper_Map", f"G{mb}", btag0)
run("PullInputs")
check("V2-05 tag restored -> CAL_CHECK OK, PI_STATE CURRENT again", res()["XX-1"]["CAL_CHECK"] == "OK" and cal()["XX-1"]["PI_STATE"] == "CURRENT", (res()["XX-1"]["CAL_CHECK"], cal()["XX-1"]["PI_STATE"]))

# ---- BUG-09: temperature cannot be set -> sensitivity stopped
mw = map_row("RUN", "WHT"); wtag0 = cell("Prosper_Map", f"G{mw}")
setc("Prosper_Map", f"G{mw}", "PROSPER.BADTAG.Temp")
n_log = len(logrows())
run("WHPSensitivity")
sens = rows("Sensitivity", "G41:H45")
check("BUG-09 / V2-08 sensitivity stops when temperature is not set: FAILED (0/5)", all(x[0] == "" and x[1] == "" for x in sens) and str(cell("Sensitivity", "I39")).startswith("FAILED (0/5)")
      and any("sensitivity stopped" in str(x[5]) for x in logrows()[n_log:]), (sens, cell("Sensitivity", "I39")))
setc("Prosper_Map", f"G{mw}", wtag0)

# ---- V2-02: calibration on .Out inputs (APPROVED = N) is tied to SRC=FILE
wset("XX-1", "APPROVED", "N")
run("CalibratePI")
r, c = res(), cal()
check("V2-02 unapproved calibration recorded with SRC=FILE, CURRENT while unapproved", str(r["XX-1"]["CAL_SIG"]).endswith("|SRC=FILE") and c["XX-1"]["PI_STATE"] == "CURRENT", (r["XX-1"]["CAL_SIG"][-12:], c["XX-1"]["PI_STATE"], st("XX-1")))
wset("XX-1", "APPROVED", "Y"); doc.calculateAll()
check("V2-02 approving the well -> that PI is OUTDATED (not pushed)", cal()["XX-1"]["PI_STATE"] == "OUTDATED" and abs(cal()["XX-1"]["PI_PUSH"] - cal()["XX-1"]["II_CAL"]) < 1e-9, cal()["XX-1"]["PI_STATE"])
setc("Control", "C21", "N"); doc.calculateAll()
check("V2-02 Control!C21 = N also counts as .Out inputs (SRC=FILE)", cal()["XX-1"]["CAL_SIG_NOW"].endswith("|SRC=FILE"), cal()["XX-1"]["CAL_SIG_NOW"][-10:])
setc("Control", "C21", "Y")
run("CalibratePI")
check("V2-02 recalibrated with Excel inputs: SRC=EXCEL, CURRENT", str(res()["XX-1"]["CAL_SIG"]).endswith("|SRC=EXCEL") and cal()["XX-1"]["PI_STATE"] == "CURRENT", (res()["XX-1"]["CAL_SIG"][-12:], cal()["XX-1"]["PI_STATE"]))
# ---- V2-05: model identity
wset("XX-1", "PROSPER_FILE", "XX-1_Revised.Out"); doc.calculateAll()
check("V2-05 other .Out file named on Wells -> OUTDATED", cal()["XX-1"]["PI_STATE"] == "OUTDATED", cal()["XX-1"]["PI_STATE"])
wset("XX-1", "PROSPER_FILE", "XX-1.Out"); doc.calculateAll()
check("V2-05 file name restored -> CURRENT", cal()["XX-1"]["PI_STATE"] == "CURRENT", cal()["XX-1"]["PI_STATE"])
fx = os.path.join(FILES, "XX-1.Out"); stt = os.stat(fx); os.utime(fx, (stt.st_atime + 120, stt.st_mtime + 120))
run("PullInputs")
check("V2-05 .Out changed outside the macros -> INVALID, OUTDATED", str(res()["XX-1"]["CAL_CHECK"]).startswith("INVALID: .Out file changed outside") and cal()["XX-1"]["PI_STATE"] == "OUTDATED", (res()["XX-1"]["CAL_CHECK"], cal()["XX-1"]["PI_STATE"]))
run("CalibratePI")
check("V2-05 recalibration on the changed file -> CURRENT, CAL_CHECK OK", cal()["XX-1"]["PI_STATE"] == "CURRENT" and res()["XX-1"]["CAL_CHECK"] == "OK", (res()["XX-1"]["CAL_CHECK"], cal()["XX-1"]["PI_STATE"]))
run("PushInputs")
check("V2-05 own save keeps the calibration valid (time stamp refreshed)", "saved (backup" in st("XX-1") and res()["XX-1"]["CAL_CHECK"] == "OK" and cal()["XX-1"]["PI_STATE"] == "CURRENT", (st("XX-1"), res()["XX-1"]["CAL_CHECK"]))
run("PullInputs")
check("V2-05 still CURRENT at the next macro start", res()["XX-1"]["CAL_CHECK"] == "OK" and cal()["XX-1"]["PI_STATE"] == "CURRENT", res()["XX-1"]["CAL_CHECK"])

# ---- BUG-03: water / gas templates
set_all("RUN", "Y", only=("XX-1", "XX-2", "XX-3", "XX-8B"))
for f in ("XX-3.Out", "XX-8B.Out", "TEMPLATE_GAS.Out"):
    if os.path.exists(os.path.join(FILES, f)): os.remove(os.path.join(FILES, f))
open(os.path.join(FILES, "TEMPLATE.Out"), "w").write("watertpl")
run("CreateFilesFromTemplate")
check("BUG-03 water well gets the water template", open(os.path.join(FILES, "XX-8B.Out")).read() == "watertpl")
check("BUG-03 gas well NOT given the water template (gas template missing)", not os.path.exists(os.path.join(FILES, "XX-3.Out")))
open(os.path.join(FILES, "TEMPLATE_GAS.Out"), "w").write("gastpl")
run("CreateFilesFromTemplate")
check("BUG-03 gas well gets the gas template", open(os.path.join(FILES, "XX-3.Out")).read() == "gastpl")
os.remove(os.path.join(FILES, "XX-3.Out")); setc("Control", "C25", FILES + "/TEMPLATE.Out")
run("CreateFilesFromTemplate")
check("BUG-03 same file as water and gas template: gas well skipped", not os.path.exists(os.path.join(FILES, "XX-3.Out")))
open(os.path.join(FILES, "XX-3.Out"), "w").write("mock"); setc("Control", "C25", FILES + "/TEMPLATE_GAS.Out")
set_all("RUN", "Y")

# ============================================================ BUG-10 / 11 / 12 import
import openpyxl
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "WWI"
ws.append(["v2 import test"]); ws.append(["Well", "Date", "Rate", "IWHP", "Choke"])
D = dt.datetime
data = [(D(2026, 5, 7), None, None), (D(2026, 5, 7), 5892, 476.6),          # BUG-10 blank then value
        (D(2026, 5, 8), "5900", " 477.5 "),                                  # BUG-11 numbers stored as text
        (D(2026, 5, 9), 6000, 480), (D(2026, 5, 9), 6100, 481),              # conflict: later kept + warned
        (D(2026, 5, 10), 6000, 480), (D(2026, 5, 10), None, None),           # value beats a later blank
        (D(2026, 5, 11), "n/a", 470),                                        # unreadable text -> blank
        (D(2023, 1, 1), 1, 1),                                               # before first date
        (D(2027, 6, 1), 1, 1)]                                               # future
day = D(2026, 10, 15)
while day <= D(2026, 12, 20):                                                # BUG-12 newer than Daily_Monitor
    data.append((day, 7000, 500)); day += dt.timedelta(1)
for d_, q_, p_ in data:
    ws.append(["XX-1", d_, q_, p_, 55 if (q_ == 7000 or (d_ == D(2026, 5, 7) and q_)) else None])
ws2 = wb.create_sheet("TST")                                                 # V2-06: same well and date on another sheet
ws2.append(["second sheet"]); ws2.append(["Well", "Date", "Rate", "IWHP", "Choke"])
ws2.append(["XX-1", D(2026, 5, 7), None, None, None])                       # blank: must not erase the value from sheet 1
ws2.append(["XX-1", D(2026, 5, 8), 5950, 478.0, 40])                        # different value: later (this sheet) wins + warned
fimp = os.path.join(WORK, "import_v2.xlsx"); wb.save(fimp)
call("TestSupport", "TS_Set", False, "", fimp)
n_log = len(logrows())
run("ImportStatusData")
lg = [str(x[5]) for x in logrows()[n_log:]]
v = lambda d, a: rows("Daily_Monitor", f"B{dmrow(d)}:C{dmrow(d)}")[0][a]
check("BUG-10 blank row then value: value kept", (v(dt.date(2026, 5, 7), 0), v(dt.date(2026, 5, 7), 1)) == (5892, 476.6), rows("Daily_Monitor", f"B{dmrow(dt.date(2026, 5, 7))}:C{dmrow(dt.date(2026, 5, 7))}"))
check("V2-06 blank on another sheet does not erase the value", (v(dt.date(2026, 5, 7), 0), v(dt.date(2026, 5, 7), 1)) == (5892, 476.6))
check("V2-06 conflict across sheets: later sheet kept (numbers-as-text row overridden)", (v(dt.date(2026, 5, 8), 0), v(dt.date(2026, 5, 8), 1)) == (5950, 478.0)
      and sum("later row kept" in x for x in lg) >= 3, [x for x in lg if "later row kept" in x][:4])
check("V2-09 choke imported", rows("Daily_Monitor", f"D{dmrow(dt.date(2026, 5, 7))}:D{dmrow(dt.date(2026, 5, 8))}") == ((55,), (40,)), rows("Daily_Monitor", f"D{dmrow(dt.date(2026, 5, 7))}:D{dmrow(dt.date(2026, 5, 8))}"))
check("BUG-10 conflicting duplicate: later row kept + warned", (v(dt.date(2026, 5, 9), 0), v(dt.date(2026, 5, 9), 1)) == (6100, 481) and any("later row kept" in x for x in lg))
check("BUG-10 value beats a later blank", (v(dt.date(2026, 5, 10), 0), v(dt.date(2026, 5, 10), 1)) == (6000, 480))
check("BUG-11 unreadable text -> blank + warned", v(dt.date(2026, 5, 11), 0) == "" and v(dt.date(2026, 5, 11), 1) == 470 and any("unreadable text" in x for x in lg))
check("import: before-first-date and future rows warned", any("before the first" in x for x in lg) and any("after today" in x for x in lg), lg)
last = 5 + (dt.date(2026, 12, 20) - D0).days
A = rows("Daily_Monitor", f"A{last - 1}:L{last + 1}")         # B rate, D choke, G QC, I model, K cum
check("BUG-12 Daily_Monitor extended to 20-Dec-2026", A[1][0] == (dt.date(2026, 12, 20) - dt.date(1899, 12, 30)).days and A[2][0] == "", A[1][:2])
check("BUG-12 new rows hold data + day rule + QC + model formulas", A[1][1] == 7000 and A[1][3] == 55 and A[1][4] == "ACTIVE" and A[1][6] == "OK" and isinstance(A[1][8], float), A[1])
check("BUG-12 cumulative continues across the old end", abs(A[1][10] - (A[0][10] + 7000)) < 1e-6, (A[0][10], A[1][10]))
old_last = rows("Daily_Monitor", "A1100:N1100")[0]
check("BUG-12 old last day kept its data", old_last[:3] == tuple(dm0[-1][:3]) and old_last[12:14] == tuple(dm0[-1][12:14]), (old_last[:3], dm0[-1][:3]))
check("BUG-12 Calibration ranges grew", f"$B${last}" in formula("Calibration", "C6"), formula("Calibration", "C6"))
P = rows("Plot", f"A{last}:H{last}")[0]
check("BUG-12 Plot extended (date, actual rate)", P[0] == A[1][0] and P[1] == 7000, P)
check("BUG-12 no formula errors in extended Daily_Monitor", errors_in("Daily_Monitor", f"A5:FZ{last}") == "", errors_in("Daily_Monitor", f"A5:FZ{last}")[:200])
try:
    cd = S("Plot").getCharts().getByIndex(0).getEmbeddedObject()
    seq = cd.getFirstDiagram().getCoordinateSystems()[0].getChartTypes()[0].getDataSeries()[0].getDataSequences()[0].getValues()
    check("BUG-12 Plot chart range grew", str(last) in seq.getSourceRangeRepresentation(), seq.getSourceRangeRepresentation())
except Exception as e:
    print("   (chart range not checked:", e, ")")
run("ExtendDateRange")
today = dt.date.today()
check("extend to today: last Daily_Monitor date = today", rows("Daily_Monitor", f"A{dmrow(today)}:A{dmrow(today)}")[0][0] == (today - dt.date(1899, 12, 30)).days and rows("Daily_Monitor", f"A{dmrow(today) + 1}:A{dmrow(today) + 1}")[0][0] == "")

# ---- V1 import checks (partial + full file)
call("TestSupport", "TS_Set", False, "", os.path.join(HERE_T, "partial_status.xlsx"))
n_log = len(logrows())
run("ImportStatusData")
oct5, oct14 = dmrow(dt.date(2026, 10, 5)), dmrow(dt.date(2026, 10, 14))
dm = rows("Daily_Monitor", "A5:N1100")
check("import partial: history before 05-Oct-2026 unchanged (except the May test rows)",
      all(dm[i][1] == dm0[i][1] and dm[i][2] == dm0[i][2] and dm[i][12] == dm0[i][12] and dm[i][13] == dm0[i][13]
          for i in range(oct5 - 5) if not (dmrow(dt.date(2026, 5, 7)) - 5 <= i <= dmrow(dt.date(2026, 5, 11)) - 5)))
check("import partial: XX-1 05..14-Oct = 1234 / 555.5", all(dm[i - 5][1] == 1234 and dm[i - 5][2] == 555.5 for i in range(oct5, oct14 + 1)), dm[-1][:4])
check("import partial: XX-2 numeric dates + blank-name row imported", all(dm[i - 5][12] == 4321 for i in range(oct5, oct14 + 1)))
check("import partial: blank IWHP clears cell", dm[oct5 + 5 - 5][13] == "", dm[oct5][12:14])
check("import partial: blank choke in the file -> day re-classified CHECK CHOKE (IWHP 555.5 > 250)", dm[oct14 - 5][3] == "" and dm[oct14 - 5][6] == "CHECK CHOKE", dm[oct14 - 5][:7])
check("import partial: QC cell still a formula", formula("Daily_Monitor", "G1100").startswith("="))
lg = logrows()[n_log:]
check("import partial: unknown well + future date warned", any("ZZ-9" in str(x[5]) for x in lg) and any("after today" in str(x[5]) for x in lg))
call("TestSupport", "TS_Set", False, "", os.path.join(HERE_T, "..", "data", "RLIC_status_3y.xlsx"))
run("ImportStatusData")
dm = rows("Daily_Monitor", "A5:N1100")
check("import full: XX-1/XX-2 rate+IWHP+choke identical to original", all(dm[i][j] == dm0[i][j] for i in range(len(dm0)) for j in (1, 2, 3, 12, 13)))
c = cal()
check("import full: calibration test points unchanged", all(abs(c[w]["TEST_RATE"] - c0[w]["TEST_RATE"]) < 1e-9 for w in WATER))

# ============================================================ formula edge cases (BUG-14/15/16/18)
wset("XX-2", "FRIC_MULT", 0); doc.calculateAll()
blk2 = rows("Daily_Monitor", "M5:W1100")
check("BUG-15 friction multiplier 0: no errors, model rate numeric", errors_in("Daily_Monitor", "M5:W1100") == "" and any(isinstance(x[7], float) and x[7] > 0 for x in blk2), errors_in("Daily_Monitor", "M5:W1100")[:100])
wset("XX-2", "FRIC_MULT", 1.0)
s0, e0 = wget("XX-11", "CAL_START"), wget("XX-11", "CAL_END")
wset("XX-11", "CAL_START", 40000.0); wset("XX-11", "CAL_END", 40010.0); doc.calculateAll()
check("BUG-16 no data in calibration window: no #VALUE! in Pwf / Hall", errors_in("Daily_Monitor", "X5:AH1100") == "", errors_in("Daily_Monitor", "X5:AH1100")[:100])
wset("XX-11", "CAL_START", s0); wset("XX-11", "CAL_END", e0)
z0 = S("Daily_Monitor").getCellRangeByName("AI5:AI1100").getDataArray()
S("Daily_Monitor").getCellRangeByName("AI5:AI1100").setDataArray(tuple((5000.0,) if i < 6 else (0.0,) for i in range(len(z0))))
doc.calculateAll()
check("BUG-14 median rate 0: QC of positive days has no #DIV/0!", errors_in("Daily_Monitor", "AI5:AS1100") == "" and rows("Calibration", "C9:C9")[0][0] == 0 and rows("Daily_Monitor", "AN5:AN5")[0][0] in ("OK", "WHP OUTLIER"), (errors_in("Daily_Monitor", "AI5:AS1100")[:100], rows("Daily_Monitor", "AN5:AN5")))
S("Daily_Monitor").getCellRangeByName("AI5:AI1100").setDataArray(z0)
doc.calculateAll()
j2 = cell("Sensitivity", "I36") - cell("Sensitivity", "B7") + cell("Sensitivity", "H36")
setc("Sensitivity", "J2", j2); doc.calculateAll()
check("BUG-18 crossing exactly at the last grid rate (16,000) is not '> grid'", abs(cell("Sensitivity", "E41") - 16000) < 1e-6, cell("Sensitivity", "E41"))
setc("Sensitivity", "J2", 300); doc.calculateAll()
# ---- V2-09 / BUG-13 RLIC day rules (rows 5..13 of XX-1, restored afterwards)
rule_cases = [  # rate, IWHP, choke -> Day status, Pressure, QC
    ((8800.0, 498.0, 55.0), ("ACTIVE", "VALID", "OK")),
    ((8800.0, 0.0, 55.0), ("ACTIVE", "REJECTED", "PRESSURE REJECTED")),
    ((8800.0, "", 55.0), ("ACTIVE", "MISSING", "PRESSURE MISSING")),
    ((8800.0, 100.0, 0.0), ("INACTIVE (CHOKE)", "", "INACTIVE (CHOKE)")),
    ((8800.0, 100.0, 3.0), ("INACTIVE (CHOKE)", "", "INACTIVE (CHOKE)")),
    ((8800.0, 100.0, ""), ("INACTIVE (CHOKE)", "", "INACTIVE (CHOKE)")),
    ((8800.0, 480.0, 0.0), ("CHECK CHOKE", "", "CHECK CHOKE")),
    ((0.0, 480.0, 55.0), ("SHUT-IN", "", "SHUT-IN")),
    (("", "", ""), ("NO DATA", "", "NO DATA")),
]
rng = S("Daily_Monitor").getCellRangeByName("B5:D13"); b0 = rng.getDataArray()
for i, (vals, _) in enumerate(rule_cases):
    for j, val in enumerate(vals):
        c_ = S("Daily_Monitor").getCellByPosition(1 + j, 4 + i)
        if val == "": c_.setString("")
        else: c_.setValue(val)
doc.calculateAll()
got = rows("Daily_Monitor", "E5:G13")
check("V2-09 RLIC day rules: status / pressure / QC for every rule row", [tuple(g) for g in got] == [e for _, e in rule_cases], [(tuple(g), e) for g, (_, e) in zip(got, rule_cases) if tuple(g) != e])
rng.setDataArray(b0); doc.calculateAll()
check("no formula errors anywhere (except Plot NA gaps)", all(errors_in(sh, "A1:FZ1300") == "" for sh in ("Control", "Wells", "Daily_Monitor", "Calibration", "Sensitivity", "Prosper_Results")),
      {sh: errors_in(sh, "A1:FZ1300")[:80] for sh in ("Wells", "Daily_Monitor", "Calibration", "Sensitivity")})

print(f"\nRESULT: {len(PASS)} passed, {len(FAIL)} failed: {FAIL}")

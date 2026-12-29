"""Part 1: protected defaults and the normal approved workflow on all 15 wells."""
import os
exec(open(os.path.join(HERE_T, "tests_common.py")).read())

# ============================================================ BUG-05 README column
txt = " ".join(str(v) for r in rows("README", "A1:C120") for v in r)
check("BUG-05 README: OpenServer strings go in column G", "paste it in column G" in txt and "column F" in txt and "Do not type in column F" in txt)

# ============================================================ BUG-04 protected defaults
check("BUG-04 default: Control!C10 = N (no save)", cell("Control", "C10") == "N", cell("Control", "C10"))
check("BUG-04 default: every well APPROVED = N", all(wel()[w]["APPROVED"] == "N" for w in wells))
check("input check: NOT READ before the first pull", all(x["Result"] == "NOT READ" for x in input_check().values()), input_check()["XX-1"])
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
run("PullInputs")                                  # .Out files still hold their own values (mock defaults: Pres 2000, TVD 4100, ID same)
ic = input_check()
check("input check: file values that differ from Excel are flagged before approval",
      ic["XX-1"]["Reservoir pressure"] == "DIFFERENT" and ic["XX-1"]["Survey TVD"] == "DIFFERENT" and ic["XX-1"]["Tubing ID"] == "same"
      and ic["XX-1"]["Roughness"] == "same" and ic["XX-1"]["Tubing depth"] == "FAILED" and str(ic["XX-1"]["Result"]).endswith("DIFFERENT"), ic["XX-1"])
approve_all()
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
check("pull: readback rows written (13 inputs x 15 wells)", len(rb) == 13 * 15, len(rb))
ic = input_check()
check("input check: ALL SAME after an approved push", all(x["Result"] == "ALL SAME" for x in ic.values()), [(w, x) for w, x in ic.items() if x["Result"] != "ALL SAME"][:1])
check("input check: gas-only and water-only inputs marked not applicable", ic["XX-1"]["H2S"] == "\u2013" and ic["XX-3"]["Salinity"] == "\u2013" and ic["XX-3"]["H2S"] == "same", ic["XX-3"])
sm = rows("Well_Summary", "A5:V19")
check("Well_Summary: PROSPER columns follow the macros", sm[0][18] == "CURRENT" and abs(sm[0][19] - r["XX-1"]["CAL_PI"]) < 1e-9 and abs(sm[0][20] - r["XX-1"]["PR_RATE"]) < 1e-9 if (r := res()) else False, sm[0])
check("pull: PI diff ~0", all(abs(x[5]) < 1e-6 for x in rb if x[1] == "PI"))
check("pull: PRES diff 0", all(abs(x[5]) < 1e-9 for x in rb if x[1] == "PRES"))
check("BUG-19 pull keeps results and their own RESULT_TIME", r["XX-1"]["RESULT_TIME"] == t_res and isinstance(r["XX-1"]["PR_RATE"], float), (r["XX-1"]["RESULT_TIME"], t_res))

finish_part()

"""Put field-like histories into a COPY (long shut-ins, a rate cut, a new well, on/off injection, real glitches, text) and check the daily QC against plain Python.
Usage: python3 tests/check_field_data.py <workbook.xlsx> <filled copy to write.xlsx>
The status file delivered with the tool is synthetic and almost never shut in, so it cannot show whether the QC survives real operation.
"""
import sys, os, subprocess, statistics as st, datetime as dt
import openpyxl

SRC, OUT = sys.argv[1:3]
wb = openpyxl.load_workbook(SRC)
dm = wb["Daily_Monitor"]
h3 = {c.value: c.column for c in openpyxl.load_workbook(SRC, data_only=True)["Daily_Monitor"][3] if c.value}
last = max(r for r in range(5, dm.max_row + 1) if isinstance(dm.cell(r, 1).value, dt.datetime))


def edit(w, rows, f):
    for r in rows:
        c = [dm.cell(r, h3[w] + k) for k in range(3)]
        if isinstance(c[0].value, (int, float)) and isinstance(c[1].value, (int, float)):
            for x, v in zip(c, f(c[0].value, c[1].value, c[2].value, r)): x.value = v


shut = lambda q, p, ch, r: (0, 120.0, 0)
edit("XX-2", range(5, last - 299), shut)                                                    # shut in for 73 % of the history
edit("XX-11", range(last - 119, last + 1), lambda q, p, ch, r: (round(q * .6), round(p - 95, 1), ch))    # choked back 120 days ago
for r in range(5, last - 119):                                                              # new well: nothing before
    for k in range(3): dm.cell(r, h3["XX-12"] + k).value = None
edit("XX-15A", [r for r in range(5, last + 1) if r % 11 < 6], shut)                          # five days on, six days off
edit("XX-9", range(5, last + 1), shut)                                                      # never injected
GLITCH = [("XX-7", last - 40, 0, 1.6), ("XX-7", last - 33, 0, .5), ("XX-7", last - 20, 1, 1.3), ("XX-7", last - 700, 0, .4)]
for w, r, k, f in GLITCH:
    dm.cell(r, h3[w]).value, dm.cell(r, h3[w] + 1).value, dm.cell(r, h3[w] + 2).value = 7200, 500.0, 55
    dm.cell(r, h3[w] + k).value *= f
dm.cell(last - 10, h3["XX-8B"]).value = "n/a"                                               # text typed over a number
dm.cell(last - 12, h3["XX-8B"] + 1).value = "bad gauge"
wb.save(OUT)
tmp = OUT + ".d"; os.makedirs(tmp, exist_ok=True)
subprocess.run(["soffice", "--headless", "--norestore", f"-env:UserInstallation=file://{tmp}/prof", "--convert-to", "xlsx", "--outdir", tmp, OUT], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=400)
v = openpyxl.load_workbook(os.path.join(tmp, os.path.basename(OUT)), data_only=True)
ct = v["Control"]; TR, TP, H = ct["C16"].value, ct["C17"].value, int(max(7, ct["C29"].value))
rows = list(v["Daily_Monitor"].iter_rows(min_row=5, max_row=last, values_only=True))
ck = [c.value for c in v["Calibration"][5]]; CAL = {q[0]: dict(zip(ck, q)) for q in v["Calibration"].iter_rows(min_row=6, max_row=20, values_only=True)}
bad, n = [], 0


def near(what, got, exp):
    global n; n += 1
    ok = got in (None, "") if exp is None else abs(got - exp) <= 1e-6 * max(1, abs(exp)) if isinstance(exp, (int, float)) and isinstance(got, (int, float)) else got == exp
    if not ok: bad.append((what, got, exp))


num = lambda x: isinstance(x, (int, float))
for w, c in h3.items():
    if w not in CAL: continue
    D = [(q[0], q[c - 1], q[c], q[c + 1], q[c + 2], q[c + 3], q[c + 4]) for q in rows]      # date, rate, IWHP, choke, day status, pressure, QC
    valid = [num(q) and q > 0 and num(ch) and ch > 5 and num(p) and p > 0 for _, q, p, ch, *_ in D]
    exp = []
    for i, (_, q, p, ch, ds, ps, qc) in enumerate(D):
        if not valid[i]: exp.append(None); continue
        near_ = [D[j] for j in range(max(0, i - H), min(len(D), i + H + 1)) if valid[j]]
        mq, mp = st.median(z[1] for z in near_), st.median(z[2] for z in near_)
        exp.append("RATE OUTLIER" if abs(q / mq - 1) > TR else "WHP OUTLIER" if abs(p - mp) > TP else "OK")
    for i, e in enumerate(exp):
        if e: near(f"{w} {D[i][0]:%d-%b-%Y} QC", D[i][6], e)
        else: near(f"{w} {D[i][0]:%d-%b-%Y} not a valid day", D[i][5] == "VALID" or D[i][6] in ("OK", "RATE OUTLIER", "WHP OUTLIER"), False)
    ok = [z for z, e in zip(D, exp) if e == "OK"]; win = [z for z in ok if (D[-1][0] - z[0]).days <= 89]
    near(f"{w} OK days in the calibration window", CAL[w]["N_OK"], len(win)); near(f"{w} test rate", CAL[w]["TEST_RATE"], st.mean(z[1] for z in win) if win else None)
    near(f"{w} median rate", CAL[w]["MED_RATE"], st.median(z[1] for z, y in zip(D, valid) if y) if any(valid) else None)
    got = [z[6] for z in D]
    if w in ("XX-2", "XX-11", "XX-12", "XX-15A", "XX-7", "XX-8B", "XX-9"):
        print(f"  {w}: {sum(valid)} valid days, sheet calls {got.count('OK')} OK, {got.count('RATE OUTLIER')} rate and {got.count('WHP OUTLIER')} IWHP outliers; {CAL[w]['N_OK']} OK days in the calibration window, II {CAL[w]['II_CAL'] if not num(CAL[w]['II_CAL']) else round(CAL[w]['II_CAL'], 1)}")
for w, r, k, f in GLITCH: near(f"glitch {w} row {r}", rows[r - 5][h3[w] + 4], "WHP OUTLIER" if k else "RATE OUTLIER")
for w in ("XX-2", "XX-11", "XX-12", "XX-15A"): near(f"{w} can be calibrated", CAL[w]["N_OK"] >= 35 and num(CAL[w]["II_CAL"]), True)
keep = {"Plot", "SRIT_Trend", "Early_Warning", "Friction_Match", "SRIT_Analysis", "AG_SRIT", "Operating_Limits", "Acid_Gas_EOS"}      # charts there use #N/A on purpose
err = [(s.title, c.coordinate, c.value) for s in v.worksheets for q in s.iter_rows() for c in q if isinstance(c.value, str) and (c.value[:4] in ("#DIV", "#VAL", "#REF", "#NAM", "#NUM", "Err:") or c.value == "#N/A" and s.title not in keep)]
near("formula errors", err[:3], [])
for b in bad[:12]: print("  DIFF", b)
print(f"check_field_data: {n} values compared, {len(bad)} different")
sys.exit(1 if bad else 0)

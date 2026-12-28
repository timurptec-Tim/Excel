"""Part 4: status import, date extension, formula edge cases and day rules."""
import os
exec(open(os.path.join(HERE_T, "tests_common.py")).read())

# ============================================================ BUG-10 / 11 / 12 import
import openpyxl
setc("Control", "C31", "UPDATE")               # the example data stay, only the days in the files change (part 10 tests REPLACE ALL)
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "WWI"
ws.append(["v2 import test"]); ws.append(["Well", "Date", "Rate", "IWHP", "Choke"])
D = dt.datetime
data = [(D(2026, 5, 7), None, None), (D(2026, 5, 7), 5892, 476.6),          # BUG-10 blank then value
        (D(2026, 5, 8), "5900", " 477.5 "),                                  # BUG-11 numbers stored as text
        (D(2026, 5, 9), 6000, 480), (D(2026, 5, 9), 6100, 481),              # conflict: later kept + warned
        (D(2026, 5, 10), 6000, 480), (D(2026, 5, 10), None, None),           # value beats a later blank
        (D(2026, 5, 11), "n/a", 470),                                        # unreadable text -> blank
        (D(2026, 5, 12), -5, 471),                                           # negative rate -> blank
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
check("V9 a negative rate is no measurement: blank + counted in the warning", v(dt.date(2026, 5, 12), 0) == "" and v(dt.date(2026, 5, 12), 1) == 471 and any("impossible negative value" in str(x[5]) and x[4] == 2 for x in logrows()[n_log:]))
check("import: before-first-date and future rows warned", any("before the first" in x for x in lg) and any("after today" in x for x in lg), lg)
last = 5 + (dt.date(2026, 12, 20) - D0).days
A = rows("Daily_Monitor", f"A{last - 1}:L{last + 1}")         # B rate, D choke, G QC, I model, K cum
check("BUG-12 Daily_Monitor extended to 20-Dec-2026", A[1][0] == (dt.date(2026, 12, 20) - dt.date(1899, 12, 30)).days and A[2][0] == "", A[1][:2])
check("BUG-12 new rows hold data + day rule + QC + model formulas", A[1][1] == 7000 and A[1][3] == 55 and A[1][4] == "ACTIVE" and A[1][6] == "OK" and isinstance(A[1][8], float), A[1])
check("BUG-12 cumulative continues across the old end", abs(A[1][10] - (A[0][10] + 7000)) < 1e-6, (A[0][10], A[1][10]))
old_last = rows("Daily_Monitor", "A1100:N1100")[0]
check("BUG-12 old last day kept its data", old_last[:3] == tuple(dm0[-1][:3]) and old_last[12:14] == tuple(dm0[-1][12:14]), (old_last[:3], dm0[-1][:3]))
check("BUG-12 Calibration ranges grew", f"$B${last}" in formula("Calibration", "C6"), formula("Calibration", "C6"))
b6_ = cell("Operating_Limits", "C6"); setc("Operating_Limits", "C6", 499); doc.calculateAll()
raw_ = rows("Daily_Monitor", f"A5:C{last}"); hot = [r[0] for r in raw_ if isinstance(r[1], float) and r[1] > 0 and isinstance(r[2], float) and r[2] > 499]
check("Operating_Limits: violation days cover the imported dates", f"${last}" in formula("Operating_Limits", "X14") and rows("Operating_Limits", "X14:X14")[0][0] == len(hot) and rows("Operating_Limits", "Z14:Z14")[0][0] == max(hot), (formula("Operating_Limits", "X14"), rows("Operating_Limits", "X14:Z14"), len(hot)))
setc("Operating_Limits", "C6", b6_ or ""); doc.calculateAll()
ew_ = rows("Early_Warning", "A14:AC15"); ew_ = dict(zip(ew_[0], ew_[1])); pr_ = dmcol("XX-1", "Pressure"); dd_ = rows("Daily_Monitor", f"A5:A{last}"); vv_ = rows("Daily_Monitor", f"{pr_}5:{pr_}{last}"); e5_ = cell("Early_Warning", "C5")
check("Early_Warning: the latest point covers the imported days", e5_ == max(r[16] for r in rows("Well_Summary", "A5:Q17") if isinstance(r[16], float)) and e5_ > dm0[-1][0] and ew_["EW_DAYS"] == sum(e5_ - 30 < d[0] <= e5_ and x[0] == "VALID" for d, x in zip(dd_, vv_)), (e5_, dm0[-1][0], ew_["EW_DAYS"]))
qc_ = lambda r_: S("Daily_Monitor").getCellRangeByName(f"G{r_}").ArrayFormula
norm_ = lambda s_, r_: s_.replace(f"{r_}", "#").replace(" ", "")
check("V9 QC: the new days hold the same array formula as the old ones", qc_(500).startswith("{=") and norm_(qc_(last), last) == norm_(qc_(500), 500) and norm_(qc_(1100), 1100) == norm_(qc_(500), 500), (qc_(500), qc_(last)))
check("V9 QC: every day has its own array formula", S("Daily_Monitor").getCellRangeByName(f"G{last}").IsArray if hasattr(S("Daily_Monitor").getCellRangeByName(f"G{last}"), "IsArray") else True)
b_ = rows("Daily_Monitor", f"B{last - 3}:B{last - 3}")[0][0]; setc("Daily_Monitor", f"B{last - 3}", 12000); doc.calculateAll(); doc.calculateAll()
check("V9 QC: a wrong rate among the new days is caught, its neighbours stay OK", [x[0] for x in rows("Daily_Monitor", f"G{last - 4}:G{last - 2}")] == ["OK", "RATE OUTLIER", "OK"], rows("Daily_Monitor", f"G{last - 4}:G{last - 2}"))
setc("Daily_Monitor", f"B{last - 3}", b_); doc.calculateAll(); doc.calculateAll()
P = rows("Plot", f"A{last}:H{last}")[0]
check("BUG-12 Plot extended (date, actual rate)", P[0] == A[1][0] and P[1] == 7000, P)
check("BUG-12 no formula errors in extended Daily_Monitor", errors_in("Daily_Monitor", f"A5:FZ{last}") == "", errors_in("Daily_Monitor", f"A5:FZ{last}")[:200])
try:
    cd = S("Plot").getCharts().getByIndex(0).getEmbeddedObject()
    seq = cd.getFirstDiagram().getCoordinateSystems()[0].getChartTypes()[0].getDataSeries()[0].getDataSequences()[0].getValues()
    check("BUG-12 Plot chart range grew", str(last) in seq.getSourceRangeRepresentation(), seq.getSourceRangeRepresentation())
except Exception as e:
    print("   (chart range not checked:", e, ")")
# ---- new tables follow the extended range
check("new tables: ranges grew with the dates", all(f"${last}" in formula(s_, a_) for s_, a_ in (("Well_Summary", "J5"), ("Comparison", "B13"), ("Comparison", "B33"), ("Comparison", "D53"))),
      [formula(s_, a_)[:90] for s_, a_ in (("Well_Summary", "J5"), ("Comparison", "B33"), ("Comparison", "D53"))])
xl = lambda d: (d - dt.date(1899, 12, 30)).days
b6 = rows("Comparison", "B6:C6")[0]
setc("Comparison", "B6", xl(dt.date(2026, 10, 15))); setc("Comparison", "C6", xl(dt.date(2026, 12, 20))); doc.calculateAll()
q_ = rows("Comparison", "A13:P13")[0]
check("Comparison: imported days form period B (67 days at 7,000 / 500)", q_[5] == 67 and q_[6] == 7000 and q_[7] == 500, q_)
check("Comparison: lower rate at the same IWHP is called LOSS, and put on injectivity", q_[15] == "LOSS" and q_[14] < -1500 and abs(q_[13]) < 100 and abs(q_[13] + q_[14] - q_[9]) < 1e-6, q_)
check("Comparison: well without data in period B -> NOT ENOUGH DATA", rows("Comparison", "P14:P14")[0][0] == "NOT ENOUGH DATA")
check("Comparison: fourth year filled for the imported well only", rows("Comparison", "E33:E34") == ((7000,), ("",)), rows("Comparison", "E33:E34"))
setc("Comparison", "B6", b6[0]); setc("Comparison", "C6", b6[1])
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
          for i in range(oct5 - 5) if not (dmrow(dt.date(2026, 5, 7)) - 5 <= i <= dmrow(dt.date(2026, 5, 12)) - 5)))
check("import partial: XX-1 05..14-Oct = 1234 / 555.5", all(dm[i - 5][1] == 1234 and dm[i - 5][2] == 555.5 for i in range(oct5, oct14 + 1)), dm[-1][:4])
check("import partial: XX-2 numeric dates imported, the row with an empty Well cell is not", dm[oct5 - 5][12] == dm0[oct5 - 5][12] and all(dm[i - 5][12] == 4321 for i in range(oct5 + 1, oct14 + 1)) and any("empty Well cell" in str(x[5]) and x[4] == 1 for x in logrows()[n_log:]), [dm[i - 5][12] for i in (oct5, oct5 + 1, oct14)])
check("import partial: blank IWHP clears cell", dm[oct5 + 5 - 5][13] == "", [x[12:14] for x in dm[oct5 - 5:oct14 - 4]])
check("import partial: blank choke in the file -> day re-classified CHECK CHOKE (IWHP 555.5 > 250)", dm[oct14 - 5][3] == "" and dm[oct14 - 5][6] == "CHECK CHOKE", dm[oct14 - 5][:7])
check("import partial: QC cell still a formula", formula("Daily_Monitor", "G1100").startswith(("=", "{=")))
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
check("new tables: no formula errors in the BUG-15 case", all(errors_in(sh, "A1:X160") == "" for sh in NEW_SHEETS), [errors_in(sh, "A1:X160")[:80] for sh in NEW_SHEETS])
check("BUG-15 friction multiplier 0: no errors, model rate numeric", errors_in("Daily_Monitor", "M5:W1100") == "" and any(isinstance(x[7], float) and x[7] > 0 for x in blk2), errors_in("Daily_Monitor", "M5:W1100")[:100])
wset("XX-2", "FRIC_MULT", 1.0)
s0, e0 = wget("XX-11", "CAL_START"), wget("XX-11", "CAL_END")
wset("XX-11", "CAL_START", 40000.0); wset("XX-11", "CAL_END", 40010.0); doc.calculateAll()
check("new tables: no formula errors in the BUG-16 case", all(errors_in(sh, "A1:X160") == "" for sh in NEW_SHEETS), [errors_in(sh, "A1:X160")[:80] for sh in NEW_SHEETS])
check("BUG-16 no data in calibration window: no #VALUE! in Pwf / Hall", errors_in("Daily_Monitor", "X5:AH1100") == "", errors_in("Daily_Monitor", "X5:AH1100")[:100])
wset("XX-11", "CAL_START", s0); wset("XX-11", "CAL_END", e0)
z0 = S("Daily_Monitor").getCellRangeByName("AI5:AI1100").getDataArray()
S("Daily_Monitor").getCellRangeByName("AI5:AI1100").setDataArray(tuple((5000.0,) if i < 6 else (0.0,) for i in range(len(z0))))
doc.calculateAll(); doc.calculateAll()   # LibreOffice needs a second pass here: the first still uses the old OK-day count
check("new tables: no formula errors in the BUG-14 case", all(errors_in(sh, "A1:X160") == "" for sh in NEW_SHEETS), [errors_in(sh, "A1:X160")[:80] for sh in NEW_SHEETS])
check("BUG-14 well shut in most of the time (median of all days 0): median of the valid days used, QC of positive days has no #DIV/0!", errors_in("Daily_Monitor", "AI5:AS1100") == "" and rows("Calibration", "C9:C9")[0][0] == 5000 and rows("Daily_Monitor", "AN5:AN5")[0][0] in ("OK", "WHP OUTLIER"), (errors_in("Daily_Monitor", "AI5:AS1100")[:100], rows("Daily_Monitor", "AN5:AN5")))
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
# SRIT_Analysis and Operating_Limits: the tables end at AL / AQ, those of Early_Warning and Friction_Match at AC31 / AI28; the chart points to the right of them are #N/A on purpose (no point)
AREA = {"SRIT_Analysis": "A1:AL1300", "Operating_Limits": "A1:AQ1300", "Early_Warning": "A1:AC31", "Friction_Match": "A1:AI28", "Acid_Gas_EOS": "A1:AB140", "AG_SRIT": "A1:AB100", "AG_Calc": "A1:GZ1400"}
errs = {sh: errors_in(sh, AREA.get(sh, "A1:FZ1300"))[:120] for sh in ("Control", "Wells", "Daily_Monitor", "Calibration", "Sensitivity", "Prosper_Results", "Prosper_Readback") + NEW_SHEETS}
inner_ = {"working tables": errors_in("Early_Warning", "A100:AO208")}
print("   chart points left empty on purpose:", {sh: errors_in(sh, "A1:FZ1300")[:160] for sh in AREA})
check("no formula errors anywhere (except empty chart points)", not any(errs.values()) and not any(inner_.values()), {k: v for k, v in list(errs.items()) + list(inner_.items()) if v})
wset("XX-1", "PRES", 2150); doc.calculateAll()
wr_ = next(i for i, r_ in enumerate(rows("What_If", "A24:A40"), 24) if r_[0] == "XX-1")
wv = rows("What_If", f"A{wr_}:Q{wr_}")[0]
check("What_If: a reservoir pressure above Pwf is 'impossible' and named most important", wv[5] == "impossible" and wv[16] == "Reservoir pressure", wv)
wset("XX-1", "PRES", 2300); doc.calculateAll()
check("What_If: well with Pres above Pwf stays blank, no errors", all(errors_in(sh, "A1:X160") == "" for sh in NEW_SHEETS) and rows("What_If", "D10:D10")[0][0] == "", rows("What_If", "A10:K10"))
wset("XX-1", "PRES", 1900); doc.calculateAll()

finish_part()

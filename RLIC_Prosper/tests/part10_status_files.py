"""Part 10: status files as they come from the field. Every imported cell is compared with an independent reading of the file (status_reader.py).
Uses the RLIC dummy dataset when RLIC_DATASET is set (folder with 01_Core_daily and 04_Edge_daily_imports); without it, a small file with the same faults is made here.
RLIC_PART = normal | edge1 | edge2 (default: all).
"""
import os, sys, random, openpyxl
sys.path.insert(0, HERE_T)
exec(open(os.path.join(HERE_T, "tests_common.py")).read())
import status_reader as sr
DS, PART = os.environ.get("RLIC_DATASET"), os.environ.get("RLIC_PART", "all")
WORKD = os.path.dirname(FILES)
E0 = dt.date(1899, 12, 30)
hd = rows("Daily_Monitor", "A3:FZ4"); BLK = {sr.key(n): i for i, n in enumerate(hd[0]) if i and n}


def monitor():
    d = rows("Daily_Monitor", "A5:FZ1400"); out = {}
    for r in d:
        if not isinstance(r[0], float): break
        day_ = E0 + dt.timedelta(r[0])
        for k, c in BLK.items(): out[k, day_] = [None if x == "" else x for x in r[c:c + 3]]
    return out


def imp(path):
    call("TestSupport", "TS_Set", False, "", path); n = len(logrows()); run("ImportStatusData")
    return logrows()[n:]


def same(a, b): return all((x is None and y is None) or (x is not None and y is not None and abs(x - y) < 2e-3) for x, y in zip(a, b))
def diffs(M, X): return [(k, M.get(k), X.get(k)) for k in sorted(set(M) | set(X), key=str) if not same(M.get(k, [9e9] * 3), X.get(k, [8e9] * 3))]
def expected(files, unit="psig", base=None):
    """days of Daily_Monitor after importing the files one after the other (first one = REPLACE ALL unless base is given)"""
    X = dict(base) if base else {}
    for f in files:
        D, n = sr.read(f, unit, set(BLK)); last = max(d for w in D for d in D[w]); first = dt.date(2023, 10, 15)
        end = max([last] + [d for _, d in X]) if X else max(last, dt.date(2026, 10, 14))
        for w in BLK:
            for i in range((end - first).days + 1): X.setdefault((w, first + dt.timedelta(i)), [None] * 3)
            for d, v in D.get(w, {}).items():
                if d >= first: X[w, d] = v
    return X, n
def warned(lg, words, count=None): return any(words in str(x[5]) and (count is None or x[4] == count) for x in lg)


check("delivered workbook: next import replaces the example data, unit psig", (cell("Control", "C31"), cell("Control", "C30")) == ("REPLACE ALL", "psig"))
if DS:
    MAIN = os.path.join(DS, "01_Core_daily", "RLIC3Y_Status.xlsx"); EDGE = os.environ.get("RLIC_EDGE") or os.path.join(DS, "04_Edge_daily_imports")
else:                                                                          # same kinds of fault, made up here
    random.seed(4); wb = openpyxl.Workbook(); wb.remove(wb.active); D = dt.datetime
    for sh, ws_ in (("WWI", ("RLIC-1", "RLIC-2")), ("AGI", ("RLIC-3",)), ("TST_S5", ("RLIC-18",))):
        ws = wb.create_sheet(sh); ws.append(["made up"])
        for j, w in enumerate(ws_):
            c0 = 1 + 7 * j
            for k, h in enumerate(("Well", "Date", "Rate", "IWHP", "Choke", "Remark")): ws.cell(2, c0 + k, h)
            for i in range(400):
                if i == 200: continue                                          # a day without any record: the example value must not stay
                gas = w == "RLIC-3"
                for k, v in enumerate((w, D(2025, 9, 25) + dt.timedelta(i), round(random.uniform(36, 41) if gas else random.uniform(4200, 4800), 1), round(random.uniform(1310, 1320) if gas else random.uniform(450, 456), 1), 50)): ws.cell(3 + i, c0 + k, v)
    CLEAN = os.path.join(WORKD, "clean.xlsx"); wb.save(CLEAN)                   # the short edge files must hold only their own fault
    a, b = wb["WWI"], wb["TST_S5"]
    a["A50"] = "rlic 1"; a["A60"] = " RLIC - 01 "; a["C70"] = "6,123.4"; a["D71"] = "512 psi"; a["D72"] = "600.5 psia"; a["D73"] = "512 psig"; a["C74"] = "n/a"; a["C75"] = "1.2E3"; a["C76"] = "   "; a["C77"] = -5; a["E78"] = 105; a["C79"] = D(2025, 1, 1)
    a.append([None, D(2026, 1, 5), 1, 1, 50])
    for v in (("RLIC-18", "31/02/2026", 1, 1, 45), ("RLIC-18", D(2036, 11, 15), 1, 1, 45), ("RLIC-18", "not a date", 1, 1, 45), ("RLIC-18", "13/13/2025", 1, 1, 45), ("RLIC-18", "05/03/2026", 4321, 432.1, 45), ("RLIC-99", D(2026, 1, 1), 1, 1, 45)): b.append(v)
    MAIN = os.path.join(WORKD, "main.xlsx"); wb.save(MAIN); EDGE = os.path.join(WORKD, "edge"); os.makedirs(EDGE, exist_ok=True)
    last = max(sr.read(MAIN)[0]["1"])

    def edge(name, fn, tail=None):
        w_ = openpyxl.load_workbook(MAIN if tail is None else CLEAN)
        if tail is not None:
            for s_ in w_.worksheets: s_.delete_rows(3, max(0, s_.max_row - 2 - tail))
        fn(w_); w_.save(os.path.join(EDGE, name + ".xlsx"))
    def shift(w_):
        for s_ in w_.worksheets:
            for r in s_.iter_rows(min_row=3):
                for c in r:
                    if s_.cell(2, c.column).value == "Date" and isinstance(c.value, dt.datetime): c.value += dt.timedelta(4000)
    def nowell(w_):
        for s_ in w_.worksheets:
            for r in s_.iter_rows(min_row=3):
                for c in r:
                    if s_.cell(2, c.column).value == "Well": c.value = None
    def alias(w_):
        for r in range(3, w_["WWI"].max_row + 1): w_["WWI"].cell(r, 1).value = " rlic - 01 "; w_["WWI"].cell(r, 8).value = "RLIC2"
    edge("E01_last10", lambda w_: None, tail=10); edge("E02_correction", lambda w_: w_["WWI"].cell(395, 3).__setattr__("value", 1234.5)); edge("E03_alias", alias, tail=10)
    edge("E04_headers", lambda w_: None, tail=0); edge("E05_future", shift, tail=10); edge("E16_blank_well", nowell, tail=10)
    open(os.path.join(EDGE, "E09_corrupt.xlsx"), "wb").write(b"PK\x03\x04 not a workbook"); w_ = openpyxl.Workbook(); w_.save(os.path.join(EDGE, "E10_empty.xlsx")); w_.active["A1"] = "Something else"; w_.active["B7"] = 3; w_.save(os.path.join(EDGE, "E11_other.xlsx"))
ef = lambda n: next(os.path.join(EDGE, f) for f in sorted(os.listdir(EDGE)) if f.startswith(n))

# ---------------------------------------------------------------- the normal file
lg = imp(MAIN); X, n = expected([MAIN]); M = monitor(); bad = diffs(M, X)
check(f"normal file: all {len(X) * 3} Rate / IWHP / Choke cells equal the independent reading; days without a record are empty, not the example value", not bad and len(X) > 15000, bad[:4])
check("normal file: refused rows are counted (no well name, impossible date, future, unreadable, conflict)", (not n["no_well"] or warned(lg, "empty Well", n["no_well"])) and warned(lg, "impossible or missing date", n["bad_date"]) and warned(lg, "after today", n["future"]) and warned(lg, "unreadable", n["unread"]) and (not n["conflict"] or warned(lg, "conflicting", n["conflict"])), (n, [x[4:] for x in lg if x[5] != "OK"]))
check("normal file: next import is an UPDATE in psig, no error", (cell("Control", "C31"), cell("Control", "C32")) == ("UPDATE", "psig") and not nok(lg), nok(lg)[:3])
lastd = max(d for _, d in X)
check("normal file: Daily_Monitor and Plot end at the last day of the file", rows("Daily_Monitor", f"A{dmrow(lastd)}:A{dmrow(lastd) + 1}")[1][0] == "" and rows("Plot", f"A{dmrow(lastd)}:A{dmrow(lastd)}")[0][0] == (lastd - E0).days)
AREA = {"SRIT_Analysis": "A1:AL1300", "Operating_Limits": "A1:AQ1300", "Early_Warning": "A1:AC31", "Friction_Match": "A1:AI28", "Acid_Gas_EOS": "A1:AB140", "AG_SRIT": "A1:AB100", "AG_Calc": "A1:GZ1400"}
errs = {sh: errors_in(sh, AREA.get(sh, "A1:FZ1300"))[:120] for sh in ("Control", "Wells", "Daily_Monitor", "Calibration", "Sensitivity", "Prosper_Results") + NEW_SHEETS}
check("normal file: no formula errors on any sheet", not any(errs.values()), {k: v for k, v in errs.items() if v})
if PART in ("all", "normal"):
    from com.sun.star.beans import PropertyValue
    p_ = PropertyValue(); p_.Name = "FilterName"; p_.Value = "Calc MS Excel 2007 XML"
    doc.calculateAll(); doc.storeToURL("file://" + os.path.join(WORKD, "after_import.xlsx"), (p_,))       # for the check scripts
if PART in ("all", "edge1"):
    keep = dict(M)
    lg = imp(ef("E01")); check("only the last 10 days: they are updated, all earlier days stay", not diffs(monitor(), expected([ef("E01")], base=keep)[0]) and not nok(lg), diffs(monitor(), expected([ef("E01")], base=keep)[0])[:3])
    lg = imp(ef("E02")); X2 = expected([ef("E02")], base=keep)[0]; M2 = monitor()
    chg = [k for k, v in M2.items() if not same(v, keep.get(k, [None] * 3))]       # days added without a value are not a change
    check("corrected full file: only the corrected records change (one value, and at most one date that was mistyped)", not diffs(M2, X2) and 1 <= len(chg) <= 2, (diffs(M2, X2)[:3], chg[:4])); print("   changed:", chg[:4])
    lg = imp(ef("E03")); check("other spellings of the well names: same wells, no unknown well", not diffs(monitor(), expected([ef("E03")], base=M2)[0]) and not any("not in this workbook" in str(x[5]) for x in lg), [x[5] for x in lg if x[5] != "OK"])
    keep = monitor()
    for nm, words in (("E04", "no data rows"), ("E05", "no usable row"), ("E16", "no usable row"), ("E10", "no status table"), ("E11", "no status table"), ("E09", "")):
        lg = imp(ef(nm)); check(f"{nm} ({os.path.basename(ef(nm))}): reported as an error and nothing changed", not diffs(monitor(), keep) and len(nok(lg)) >= 1 and any(words in str(x[5]) for x in nok(lg)), ([x[5] for x in lg][:3], diffs(monitor(), keep)[:2]))
        check(f"{nm}: the macro status says there was an error", "0 error(s)" not in cell("Control", "C23") and "no errors" not in cell("Control", "C23"), cell("Control", "C23"))
if PART in ("all", "edge2"):
    setc("Control", "C30", "psia"); keep = monitor(); lg = imp(MAIN)
    check("unit changed after the last import: an UPDATE is refused, nothing changed", not diffs(monitor(), keep) and any("unit was changed" in str(x[5]) for x in nok(lg)), [x[5] for x in lg])
    setc("Control", "C31", "REPLACE ALL"); lg = imp(MAIN); Xa = expected([MAIN], "psia")[0]
    check("psia file: IWHP converted to psig (minus 14.7), a cell typed in psig stays", not diffs(monitor(), Xa) and cell("Control", "C32") == "psia", diffs(monitor(), Xa)[:3])
    # wells renamed on Wells: everything follows
    names = [r[0] for r in rows("Wells", "B6:B20")]
    for i, w in enumerate(names): setc("Wells", f"B{6 + i}", w.replace("XX-", "RLIC-"))
    doc.calculateAll(); nn = [w.replace("XX-", "RLIC-") for w in names]
    check("wells renamed on Wells: Daily_Monitor, Calibration, Prosper_Results and Well_Summary follow", [x for x in rows("Daily_Monitor", "A3:FZ3")[0][1:] if x] == nn and [r[0] for r in rows("Prosper_Results", "A5:A19")] == nn and [r[0] for r in rows("Calibration", "A6:A20")] == nn and rows("Well_Summary", "A5:A5")[0][0] == "RLIC-1" and cell("Control", "C18") == "RLIC-1")
    lg = imp(ef("E01")); check("wells renamed: the import still finds every well", not nok(lg) and not any("not in this workbook" in str(x[5]) for x in lg) and sum(x[2] == "IMPORT" and x[1] != "" for x in lg) >= 4, [x[5] for x in lg if x[5] != "OK"])
    errs = {sh: errors_in(sh, AREA.get(sh, "A1:FZ1300"))[:120] for sh in ("Control", "Wells", "Calibration", "Sensitivity", "Prosper_Results", "Plot") + NEW_SHEETS if sh != "Plot"}
    check("wells renamed: no formula errors", not any(errs.values()), {k: v for k, v in errs.items() if v})
finish_part()

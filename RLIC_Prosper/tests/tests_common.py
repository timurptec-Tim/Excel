import os, json, math, glob, datetime as dt


def msgs(): return call("TestSupport", "TS_GetMsgs")[0]


def keyed(sheet, keyrow, first, last, ncols=40):
    """{well: {key: value}} for a sheet whose row `keyrow` holds field keys (Wells, Calibration, Prosper_Results)."""
    data = rows(sheet, f"A{keyrow}:{col_letter(ncols)}{last}")
    keys = [str(k) for k in data[0]]
    out = {}
    for r in data[first - keyrow:]:
        rec = {k: v for k, v in zip(keys, r) if k}
        w = rec.get("WELL")
        if w:
            out[w] = rec
    return out


def col_letter(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def res(): return keyed("Prosper_Results", 4, 5, 19, 17)
def cal(): return keyed("Calibration", 5, 6, 20, 31)
def wel(): return keyed("Wells", 5, 6, 20, 31)


def dmcol(well, header):
    """Column letter of a Daily_Monitor field (row 4 header) in a well block."""
    h3 = rows("Daily_Monitor", "A3:FZ3")[0]
    h4 = rows("Daily_Monitor", "A4:FZ4")[0]
    start = h3.index(well)
    for c in range(start, len(h4)):
        if h4[c] == header:
            return col_letter(c + 1)
    raise KeyError((well, header))


def wcell(well, key):
    """A1 address of a Wells field."""
    keys = [str(k) for k in rows("Wells", "A5:AE5")[0]]
    names = [r[0] for r in rows("Wells", "B6:B20")]
    return f"{col_letter(keys.index(key) + 1)}{6 + names.index(well)}"


def wset(well, key, v): setc("Wells", wcell(well, key), v)
def wget(well, key): return cell("Wells", wcell(well, key))


def set_all(key, v, only=None):
    for w in wells:
        wset(w, key, v if (only is None or w in only) else ("N" if key in ("RUN", "APPROVED") else v))


def map_row(direction, key, applies=None):
    data = rows("Prosper_Map", "A6:J60")
    for i, r in enumerate(data):
        if r[1] == direction and r[3] == key and (applies is None or r[2] == applies):
            return 6 + i
    raise KeyError((direction, key, applies))


def logrows(): return [r for r in rows("Log", "A4:F60000") if r[0] != ""]
def nok(lg): return [x for x in lg if x[5] != "OK" and not str(x[5]).startswith("WARN")]


def run(name):
    try:
        _, t = call("RLIC_Prosper_Link", name)
        doc.calculateAll()   # emulate Excel: returning to automatic calculation recalculates dirty cells
        print(f"== {name}: {t:.1f}s  msg: {msgs()[:300]}")
    except Exception as e:
        print(f"== {name}: EXCEPTION {type(e).__name__}: {str(e)[:500]}")


def saved(well): return call("TestSupport", "TS_Load", FILES + "/" + well + ".Out")[0]


def mock_rate(pi, pres, whp, tvd, k=9e-7):
    ph = 63.9227 / 144 * tvd
    a = whp + ph - pres
    return 0 if a <= 0 else (math.sqrt(1 + 4 * pi * pi * k * a) - 1) / (2 * pi * k)


def errors_in(sheet, a1):
    """Addresses of formula cells whose result is an error (FormulaResult.ERROR = 4); '' when none."""
    return S(sheet).getCellRangeByName(a1).queryFormulaCells(4).getRangeAddressesAsString()


def formula(sheet, a1): return S(sheet).getCellRangeByName(a1).getFormula()


# ---------------------------------------------------------------- shared by every part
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
c0 = cal()                                        # calibration table before any test changes it


def approve_all():
    """Approved wells, saving on, backup folder and gas template set."""
    set_all("APPROVED", "Y")
    setc("Control", "C10", "Y")
    setc("Control", "C26", BACKUP)
    setc("Control", "C25", FILES + "/TEMPLATE_GAS.Out")


NEW_SHEETS = ("Well_Summary", "Comparison", "What_If", "Date_Check", "Calibration_History", "SRIT_Analysis", "Operating_Limits", "Stimulation", "Early_Warning", "Friction_Match", "Acid_Gas_EOS", "AG_SRIT", "AG_SRIT_Data", "AG_Calc")


def input_check():
    """{well: {column title: cell text}} of the input check on Prosper_Readback (from column I)."""
    d = rows("Prosper_Readback", "I3:Z18")
    return {r[0]: dict(zip(d[0], r)) for r in d[1:]}


def finish_part():
    print(f"\nRESULT: {len(PASS)} passed, {len(FAIL)} failed: {FAIL}")

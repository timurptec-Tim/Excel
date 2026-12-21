import json, math
def msgs(): return call("TestSupport", "TS_GetMsgs")[0]
def res(): return {r[0]: r for r in rows("Prosper_Results", "A5:I19")}
def logrows(): return [r for r in rows("Log", "A4:F60000") if r[0] != ""]
def cal(): return {r[0]: r for r in rows("Calibration", "A6:AA20")}
def run(name):
    try:
        _, t = call("RLIC_Prosper_Link", name)
        doc.calculateAll()   # emulate Excel: returning to automatic calculation recalculates dirty cells
        print(f"== {name}: {t:.1f}s  msg: {msgs()[:300]}")
    except Exception as e:
        print(f"== {name}: EXCEPTION {type(e).__name__}: {str(e)[:500]}")
def nok(lg): return [x for x in lg if x[5] != "OK"]
def mock_rate(pi, pres, whp, tvd, k=9e-7):
    ph = 63.9227/144*tvd; a = whp+ph-pres
    return 0 if a <= 0 else (math.sqrt(1+4*pi*pi*k*a)-1)/(2*pi*k)

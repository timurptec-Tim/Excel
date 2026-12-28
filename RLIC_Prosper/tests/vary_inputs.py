"""Give every well its own inputs in a COPY of the workbook, so that a formula that reads another well's row shows up in the check scripts.
Usage: python3 tests/vary_inputs.py <workbook.xlsx> <copy.xlsx> [seed] [wide]      (calculates and stores the values too)
The delivered workbook has the same placeholder inputs for all wells: with those, a wrong row reference gives the right number.
"""
import os, random, subprocess, sys, datetime as dt
import openpyxl

SRC, OUT = sys.argv[1:3]; WIDE = "wide" in sys.argv[4:]      # wide: tubing from 2.992 to 6.184 in and very smooth to rough pipe
rnd = random.Random(int(sys.argv[3]) if len(sys.argv) > 3 else 1)
wb = openpyxl.load_workbook(SRC)
ws = wb["Wells"]
keys = [c.value for c in ws[5]]
for i, r in enumerate(range(6, 21)):
    put = lambda k, v: ws.cell(r, keys.index(k) + 1).__setattr__("value", v)
    gas = "GAS" in ws.cell(r, keys.index("TYPE") + 1).value
    tvd = 6300 + 90 * (i - 12) if gas else rnd.randrange(3700, 4300, 10)
    md = tvd + rnd.randrange(60, 900, 10)
    put("TVD_PERF", tvd); put("MD_PERF", md); put("TBG_MD", md - rnd.randrange(60, 200, 10))
    put("PRES", 1850 + 20 * (i - 12) if gas else rnd.randrange(1650, 1960, 5))
    put("TRES", rnd.randrange(140, 200)); put("WHT", 98 + (i - 12) if gas else rnd.randrange(65, 125))
    put("TBG_ROUGH", round(rnd.uniform(.0004, .003), 5)); put("FRIC_MULT", round(rnd.uniform(.85, 1.3), 2))
    end = dt.datetime(2026, 10, 14) - dt.timedelta(rnd.randrange(0, 60)); put("CAL_END", end); put("CAL_START", end - dt.timedelta(rnd.randrange(35, 120)))
    if gas: continue
    put("TBG_ID", rnd.choice((3.958, 4.000, 3.826, 4.276, 4.408))); put("SAL_PPM", rnd.randrange(5000, 120000, 1000))
    if WIDE: put("TBG_ID", rnd.choice((2.992, 3.476, 3.958, 4.892, 6.184))); put("TBG_ROUGH", rnd.choice((.00006, .0002, .0006, .002, .005)))
    put("MU_W", round(rnd.uniform(.4, 1.1), 2)); put("BW", round(rnd.uniform(1.0, 1.04), 3)); put("PERM", rnd.randrange(120, 600, 5))
    put("HEIGHT", rnd.randrange(40, 160, 5)); put("RE", rnd.randrange(800, 3000, 50)); put("RW", rnd.choice((.354, .292, .25)))
ct = wb["Control"]
ct["C18"] = "XX-17"; ct["C16"] = .2; ct["C17"] = 45; ct["C29"] = 45
wb.save(OUT)
subprocess.run([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "add_cached_values.py"), OUT], check=True)

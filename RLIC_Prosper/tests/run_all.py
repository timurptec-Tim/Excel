"""Run every test part at the same time, each in its own LibreOffice (own port, profile and work folder).
Usage: python3 tests/run_all.py <workbook.xlsx> <module.bas> <workdir> [part-name ...]
Exit code 0 only when every part finished and no check failed.
"""
import os, re, subprocess, sys, time

HERE = os.path.dirname(os.path.abspath(__file__))
WB, BAS, WORK = map(os.path.abspath, sys.argv[1:4])
want = sys.argv[4:]
parts = sorted(f[:-3] for f in os.listdir(HERE) if re.match(r"part\d+_.*\.py$", f) and (not want or f[:-3] in want))
os.makedirs(WORK, exist_ok=True)
t0, jobs = time.time(), []
for p in parts:                                  # port = part number, so groups of parts can run side by side
    log = open(os.path.join(WORK, p + ".log"), "w")
    env = dict(os.environ, RLIC_TEST_PORT=str(2100 + int(re.match(r"part(\d+)", p).group(1))), PYTHONUNBUFFERED="1")
    jobs.append((p, log, subprocess.Popen([sys.executable, os.path.join(HERE, "run_harness.py"), WB, BAS, os.path.join(WORK, p),
                                           os.path.join(HERE, p + ".py")], stdout=log, stderr=subprocess.STDOUT, env=env)))
passed, bad = 0, []
for p, log, proc in jobs:
    code = proc.wait(); log.close()
    text = open(log.name).read()
    m = re.search(r"RESULT: (\d+) passed, (\d+) failed", text)
    passed += int(m.group(1)) if m else 0
    if code or not m or int(m.group(2)):
        bad.append(p)
        print(f"--- {p}: exit {code}")
        print("\n".join(l for l in text.splitlines() if "FAIL" in l or "EXCEPTION" in l or "Error" in l or "Traceback" in l)[:3000])
    print(f"{p}: {m.group(0) if m else 'NO RESULT LINE'}")
print(f"TOTAL {passed} passed in {time.time() - t0:.0f} s; " + ("ALL PARTS OK" if not bad else f"PROBLEMS IN {bad}"))
sys.exit(1 if bad else 0)

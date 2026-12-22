"""Run the real RLIC_Prosper_Link VBA in LibreOffice (VBA compatibility mode) against a mock OpenServer.
Usage: python3 run_harness.py <workbook.xlsx> <module.bas> <workdir> [test_file.py]

Test-only changes applied to a copy of the module (the .bas file is not modified):
  CreateObject("PX32.OpenServer.1") -> MakeMock()   (mock_class.bas)
  MsgBox -> TestMsg, GetOpenFilename -> gImportFile  (no dialogs in headless mode)
Paths: the module takes its separator from the folder on Control, so Linux paths work as they are.
"""
import sys, os, re, time, shutil, subprocess, json, uno
from com.sun.star.beans import PropertyValue

WB, BAS, WORK = sys.argv[1:4]
HERE = os.path.dirname(os.path.abspath(__file__))
os.makedirs(WORK, exist_ok=True)
FILES = os.path.join(WORK, "files")
shutil.rmtree(FILES, ignore_errors=True)
os.makedirs(FILES)

def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p

port = int(os.environ.get("RLIC_TEST_PORT", "2093"))     # run_all.py gives each part its own port
prof = "file://" + os.path.join(WORK, "lo_profile")
proc = subprocess.Popen(["soffice", "--headless", "--norestore", "--nologo", "--nodefault",
                         f"-env:UserInstallation={prof}",
                         f"--accept=socket,host=localhost,port={port};urp;"],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
local = uno.getComponentContext()
resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for _ in range(60):
    try:
        ctx = resolver.resolve(f"uno:socket,host=localhost,port={port};urp;StarOffice.ComponentContext")
        break
    except Exception:
        time.sleep(0.5)
smgr = ctx.ServiceManager
desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)

cp = smgr.createInstanceWithContext("com.sun.star.configuration.ConfigurationProvider", ctx)
upd = cp.createInstanceWithArguments("com.sun.star.configuration.ConfigurationUpdateAccess",
                                     (pv("nodepath", "/org.openoffice.Office.Common/Security/Scripting"),))
upd.setPropertyValue("MacroSecurityLevel", 0)
upd.commitChanges()
src = os.path.join(WORK, "test_copy.xlsx")
shutil.copy(WB, src)
doc = desktop.loadComponentFromURL("file://" + src, "_blank", 0,
                                   (pv("Hidden", False), pv("MacroExecutionMode", 4)))

# ---- test-only transformation of the module (documented, minimal)
code = open(BAS, encoding="utf-8").read().replace("\r\n", "\n")
code = re.sub(r'^Attribute VB_Name.*\n', '', code, flags=re.M)
transforms = [
    ('CreateObject("PX32.OpenServer.1")', 'MakeMock()'),
]
for a, b in transforms:
    assert a in code, a
    code = code.replace(a, b)
code = re.sub(r'\bMsgBox\b', 'TestMsg', code)
code = re.sub(r'fn = Application\.GetOpenFilename\([^\n]*\)', 'fn = gImportFile', code)
code = "Option VBASupport 1\n" + code

libs = doc.BasicLibraries
libs.VBACompatibilityMode = True
lib = libs.getByName("Standard") if libs.hasByName("Standard") else libs.createLibrary("Standard")
def add(name, text, cls=False):
    info = uno.createUnoStruct("com.sun.star.script.ModuleInfo")
    info.ModuleType = uno.getConstantByName("com.sun.star.script.ModuleType.CLASS" if cls else "com.sun.star.script.ModuleType.NORMAL")
    if lib.hasByName(name):
        lib.removeByName(name)
    if lib.hasModuleInfo(name):
        lib.removeModuleInfo(name)
    lib.insertModuleInfo(name, info)
    lib.insertByName(name, text)
add("Probe", "Function P1() As String\n P1 = \"hi\"\nEnd Function\n")
add("Probe2", "Option VBASupport 1\nFunction P2() As String\n P2 = \"hi2 \" & ThisComponent.Sheets.getByIndex(1).Name\nEnd Function\n")
add("MockOpenServer", open(os.path.join(HERE, "mock_class.bas")).read(), cls=True)
add("TestSupport", open(os.path.join(HERE, "test_support.bas")).read())
add("RLIC_Prosper_Link", code)

ods = os.path.join(WORK, "test_copy.ods")
doc.storeToURL("file://" + ods, (pv("FilterName", "calc8"),))
doc.close(True)
doc = desktop.loadComponentFromURL("file://" + ods, "_blank", 0,
                                   (pv("Hidden", False), pv("MacroExecutionMode", 4)))
doc.BasicLibraries.loadLibrary("Standard")
sp = doc.getScriptProvider()
def call(mod, name, *args):
    s = sp.getScript(f"vnd.sun.star.script:Standard.{mod}.{name}?language=Basic&location=document")
    t0 = time.time()
    r = s.invoke(tuple(args), (), ())
    return r[0], time.time() - t0

sheets = doc.Sheets
def S(name): return sheets.getByName(name)
def cell(sh, a1):
    c = S(sh).getCellRangeByName(a1)
    return c.getString() if c.getType().value == "TEXT" or c.getValue() == 0 and c.getString() else c.getValue()
def setc(sh, a1, v):
    c = S(sh).getCellRangeByName(a1)
    if isinstance(v, str): c.setString(v)
    else: c.setValue(v)
def rows(sh, a1):
    return S(sh).getCellRangeByName(a1).getDataArray()

wells = [r[0] for r in rows("Prosper_Results", "A5:A19")]
for w in wells:
    open(os.path.join(FILES, f"{w}.Out"), "w").write("mock")
setc("Control", "C5", FILES)
setc("Control", "C6", os.path.join(FILES, "TEMPLATE.Out"))

results = {"S": S, "HERE_T": HERE, "doc": doc, "call": call, "rows": rows, "setc": setc, "cell": cell, "wells": wells, "FILES": FILES}
TEST = sys.argv[4] if len(sys.argv) > 4 else os.path.join(HERE, "part1_workflow.py")
try:
    exec(open(TEST).read(), results)
finally:                      # always stop LibreOffice, also when a test crashes
    try:
        doc.close(True)
    except Exception:
        pass
    proc.terminate()

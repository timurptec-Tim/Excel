"""Store calculated values in the formula cells of a workbook written by build_workbook.py.

Usage: python tools/add_cached_values.py RLIC_Prosper_Well_Model.xlsx

openpyxl writes formulas without results, so Protected View and file previewers would show
blank cells. This script lets LibreOffice (headless) calculate a copy, then writes each
result into the <v> element of the same formula cell in the original file. Nothing else in
the file changes, and Excel still recalculates on open (fullCalcOnLoad stays on).
"""
import os, re, sys, shutil, subprocess, tempfile, zipfile, datetime as dt
from xml.sax.saxutils import escape
import openpyxl
from openpyxl.utils.datetime import to_excel

SRC = os.path.abspath(sys.argv[1])
tmp = tempfile.mkdtemp(prefix="rlic_cache_")
try:
    subprocess.run(["soffice", "--headless", "--norestore", f"-env:UserInstallation=file://{tmp}/profile",
                    "--convert-to", "xlsx", "--outdir", os.path.join(tmp, "out"), SRC],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=900)
    calc = openpyxl.load_workbook(os.path.join(tmp, "out", os.path.basename(SRC)), data_only=True)

    zin = zipfile.ZipFile(SRC)
    wbx = zin.read("xl/workbook.xml").decode()
    rels = zin.read("xl/_rels/workbook.xml.rels").decode()
    target = dict(re.findall(r'<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"', rels))
    target.update({k: v for v, k in re.findall(r'<Relationship[^>]*Target="([^"]+)"[^>]*Id="([^"]+)"', rels)})
    sheet_xml = {}
    for name, rid in re.findall(r'<sheet[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx):
        t = target[rid].lstrip("/")
        sheet_xml["xl/" + t if not t.startswith("xl/") else t] = name

    # formula text is XML-escaped, so it never contains "<"; the empty <v> is written as <v></v> or <v/>
    cell_re = re.compile(r'<c r="([A-Z]+[0-9]+)"([^>]*)><f([^>]*)>([^<]*)</f><v(?:\s*/>|></v>)')

    def fill(ws):
        def sub(m):
            ref, attrs, fattrs, ftxt = m.group(1), m.group(2), m.group(3), m.group(4)
            attrs = re.sub(r'\s+t="[^"]*"', "", attrs)
            c = ws[ref]
            v = c.value
            if v is None:
                t, val = "str", ""
            elif c.data_type == "e" or (isinstance(v, str) and v.startswith("#") and v.endswith(("!", "?", "/A"))):
                t, val = "e", escape(str(v))
            elif isinstance(v, bool):
                t, val = "b", "1" if v else "0"
            elif isinstance(v, (dt.datetime, dt.date)):
                t, val = None, repr(float(to_excel(v)))
            elif isinstance(v, dt.time):             # a date cell holding 0 (or less than a day) is read as a time
                t, val = None, repr((v.hour * 3600 + v.minute * 60 + v.second) / 86400)
            elif isinstance(v, dt.timedelta):
                t, val = None, repr(v.total_seconds() / 86400)
            elif isinstance(v, (int, float)):
                t, val = None, repr(float(v)) if isinstance(v, float) else str(v)
            else:
                t, val = "str", escape(str(v))
            ta = f' t="{t}"' if t else ""
            return f'<c r="{ref}"{attrs}{ta}><f{fattrs}>{ftxt}</f><v>{val}</v>'
        return sub

    out = SRC + ".tmp"
    n = 0
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in sheet_xml:
                x = data.decode()
                x, k = cell_re.subn(fill(calc[sheet_xml[item.filename]]), x)
                n += k
                data = x.encode()
            zout.writestr(item, data, compresslevel=9)
    zin.close()
    shutil.move(out, SRC)
    print(f"cached values written for {n} formula cells in {os.path.basename(SRC)}")
finally:
    shutil.rmtree(tmp, ignore_errors=True)

"""Build RLIC_Prosper_Well_Model.xlsx.

Usage: python build_workbook.py <RLIC_status_3y.xlsx> <output.xlsx>

Creates an Excel well-model workbook for the RLIC injectors:
  * Wells          - per-well model inputs (blue = input, yellow = ASSUMED, replace)
  * Daily_Monitor  - status data (Rate, IWHP) with QC and native model per day
  * Calibration    - test point per well, native injector model, calibrated II
  * Sensitivity    - VLP/IPR curves for a selected water injector
  * Plot           - trends and Hall plot for a selected water injector
  * Prosper_Map    - Excel field <-> PROSPER OpenServer tag map (push / pull)
  * Prosper_Results, Prosper_Readback, Log - written by the VBA macros
All calculated cells are Excel formulas.
"""
import sys
import datetime as dt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import ScatterChart, Reference, Series
from openpyxl.comments import Comment

SRC, OUT = sys.argv[1], sys.argv[2]

FONT = "Arial"
F_IN = Font(name=FONT, color="0000FF")
F_LINK = Font(name=FONT, color="008000")
F_CALC = Font(name=FONT, color="000000")
F_B = Font(name=FONT, bold=True)
F_H = Font(name=FONT, bold=True, color="FFFFFF")
F_T = Font(name=FONT, bold=True, size=14)
F_N = Font(name=FONT, italic=True, color="595959", size=9)
FILL_H = PatternFill("solid", fgColor="1F3864")
FILL_ASSUME = PatternFill("solid", fgColor="FFFF00")
FILL_IN = PatternFill("solid", fgColor="DDEBF7")
FILL_KEY = PatternFill("solid", fgColor="E7E6E6")
FILL_OUT = PatternFill("solid", fgColor="E2EFDA")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# ---------------------------------------------------------------- source data
src = openpyxl.load_workbook(SRC, data_only=True)
series = {}   # well -> {date: (rate, iwhp, choke)}
system_of = {}
for ws in src.worksheets:
    hdr = [c.value for c in ws[2]]
    starts = [i for i, v in enumerate(hdr) if v == "Well"]
    for s in starts:
        d = {}
        name = None
        for row in ws.iter_rows(min_row=3, values_only=True):
            if row[s] is None:
                continue
            name = row[s]
            day = row[s + 1].date() if hasattr(row[s + 1], "date") else row[s + 1]
            d[day] = (row[s + 2], row[s + 3], row[s + 4])
        series[name] = d
        system_of[name] = ws.title

GAS_SYSTEMS = {"AGI"}
water_wells = [w for w in series if system_of[w] not in GAS_SYSTEMS]
gas_wells = [w for w in series if system_of[w] in GAS_SYSTEMS]
wells = water_wells + gas_wells
all_days = sorted({d for s in series.values() for d in s})
D0, D1 = all_days[0], all_days[-1]
days = [D0 + dt.timedelta(n) for n in range((D1 - D0).days + 1)]
NDAY = len(days)

wb = openpyxl.Workbook()


def hdr(ws, r, c, text, width=None):
    cell = ws.cell(r, c, text)
    cell.font = F_H
    cell.fill = FILL_H
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BOX
    if width:
        ws.column_dimensions[CL(c)].width = width
    return cell


def put(ws, r, c, v, font=F_CALC, fmt=None, fill=None, comment=None):
    cell = ws.cell(r, c, v)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if comment:
        cell.comment = Comment(comment, "Model")
    cell.border = BOX
    return cell


# ================================================================ README
rd = wb.active
rd.title = "README"
readme = [
    ("RLIC Injector Well Model  -  Excel <-> PROSPER (OpenServer)   [V3 baseline]", F_T),
    ("V2/V3 = audit corrections: protected saves, approval flag, backups, required tags, accepted-calibration identity, numeric result checks,", F_N),
    ("        sensitivity run status, file-wide duplicate handling, RLIC choke-based day rules, auto date range.", F_N),
    ("", None),
    ("PURPOSE", F_B),
    ("Excel holds the well model inputs and the injection status data. A VBA module (RLIC_Prosper_Link.bas) pushes the inputs to", None),
    ("PROSPER via Petex OpenServer, runs the System calculation, calibrates PI to measured injection, and pulls results back.", None),
    ("A native Excel injector model (hydrostatic + Darcy-Weisbach friction + linear injectivity) runs in parallel as an independent cross-check.", None),
    ("", None),
    ("COLOUR CODE", F_B),
    ("Blue text = hard-coded input or imported data.  Black = formula.  Green = link from another sheet.", None),
    ("Yellow fill = ASSUMED placeholder value. No completion / reservoir data was supplied: replace every yellow cell with real well data.", None),
    ("Grey key row (row 5 on Wells and Calibration, row 4 on Prosper_Results) = field keys used by Prosper_Map and the macros. Do not rename keys.", None),
    ("", None),
    ("SHEETS", F_B),
    ("Control          Run settings: PROSPER file folder, templates, backup folder, calc command, calibration tags, tolerance, selected well.", None),
    ("Wells            One row per well: PROSPER file, run flag, APPROVED flag, reservoir, completion, fluid, calibration window.", None),
    ("Daily_Monitor    Daily Rate, IWHP and choke per well (from RLIC_status_3y) with day status, pressure evidence, QC flag, native Pwf,", None),
    ("                 model rate, actual/model ratio and Hall plot.", None),
    ("Calibration      Test point per well (average of QC = OK days in the calibration window), native VLP, calibrated injectivity index,", None),
    ("                 theoretical II and implied skin, and comparison with PROSPER results. PI_STATE says whether the last", None),
    ("                 PROSPER calibration still matches the current inputs (CURRENT) or not (OUTDATED / NOT CALIBRATED).", None),
    ("Sensitivity      Native VLP (several IWHP) vs IPR curves for the selected water injector, plus PROSPER operating points.", None),
    ("Plot             Actual vs model rate, injectivity ratio and Hall plot for the selected water injector.", None),
    ("Prosper_Map      Excel field <-> OpenServer tag. PUSH = Excel->PROSPER, PULL = PROSPER->Excel (Prosper_Readback), RESULT = after calc.", None),
    ("                 Column J Required = Y: if that row fails, the well stops (no calc, no save). N = failure is only a warning.", None),
    ("Prosper_Results  Written by macros: PROSPER rate / BHP at test IWHP, matched PI, iterations, status, PI found in the file,", None),
    ("                 result time, calibration time / PI / input signature and the last backup made before a save.", None),
    ("Prosper_Readback Written by 'Pull inputs': PROSPER value vs Excel value for every PULL tag.", None),
    ("Log              Every OpenServer call made by the macros, with errors.", None),
    ("", None),
    ("SET-UP (Windows, Excel desktop, PROSPER + OpenServer licence)", F_B),
    ("1. Save this file as .xlsm.  Alt+F11 > File > Import File > vba\\RLIC_Prosper_Link.bas.  Close the editor.", None),
    ("2. Alt+F8 > InstallButtons > Run. Buttons appear on the Control sheet.", None),
    ("3. Control!C5: folder holding one PROSPER .Out file per well (file names on Wells sheet).", None),
    ("   Optional templates: Control!C6 = water injector .Out, Control!C25 = gas injector .Out. 'Create files from template' copies the", None),
    ("   template that matches each well's type; a well with no matching template is skipped.", None),
    ("4. Prosper_Map: confirm every tag. In PROSPER, Ctrl + right-click a field to display its exact OpenServer string; paste it in column G", None),
    ("   (OpenServer tag). Do not type in column F: it holds the Excel field keys the macros read.", None),
    ("   Your IWHP, temperature, injection-rate and PI tags go in the rows with key IWHP / WHT / RATE / PI (PI appears in a PUSH and a PULL row).", None),
    ("   The template / well files must use IPR model 'PI Entry' so that the PI tag drives the injectivity.", None),
    ("5. Replace the yellow placeholders on Wells with real data, then set Wells!APPROVED = Y for that well. Only APPROVED wells are", None),
    ("   pushed to PROSPER or saved. Wells with APPROVED = N run on the inputs already in their .Out file (status says so).", None),
    ("6. Start PROSPER, then run: Push inputs > Run at test IWHP > Calibrate PI (or 'Push + calibrate' in one pass).", None),
    ("   Control!C10 = Y (default N) saves the .Out after Push / Calibrate, only when every required input was pushed, the well is", None),
    ("   APPROVED and a timestamped backup copy was made first (Control!C26 backup folder). Control!C21 = Y re-pushes the Excel", None),
    ("   inputs of APPROVED wells every time a file is opened; a required input that fails stops that well.", None),
    ("   The PI pushed is Calibration!PI_PUSH: the last converged PROSPER PI while PI_STATE = CURRENT, otherwise the native calibrated II.", None),
    ("7. 'Import status data' merges a status workbook and extends Daily_Monitor / Plot automatically when it holds newer dates", None),
    ("   (never past today; future-dated rows are reported and ignored).", None),
    ("   'Extend date range to today' adds empty days up to today. Dates before the first Daily_Monitor date are ignored and reported.", None),
    ("", None),
    ("NATIVE MODEL EQUATIONS (oilfield units)", F_B),
    ("rho_w [lb/ft3] = 62.368 + 0.438603 S + 0.00160074 S^2 (S = wt% solids, McCain).  Ph = rho_w/144 * TVD.", None),
    ("v = q*5.615/86400 / (pi/4 * (ID/12)^2);  Re = 1488 rho v (ID/12) / mu;  f = 0.25 / log10(e/3.7ID + 5.74/Re^0.9)^2 (Swamee-Jain).", None),
    ("dPf = FM * f * (L/D) * rho v^2 / (2*32.174) / 144.   Injector: Pwf = IWHP + Ph - dPf.", None),
    ("Injectivity: q = II * (Pwf - Pres).  Calibrated II = q_test / (Pwf_test - Pres).", None),
    ("Daily model rate at measured IWHP: with k = dPf/q^2 at the test rate, q = (sqrt(1 + 4 II^2 k A) - 1) / (2 II k), A = IWHP + Ph - Pres.", None),
    ("Theoretical II = k h / (141.2 Bw mu (ln(re/rw) - 0.75 + S)).  Implied skin solves the same equation for S using calibrated II.", None),
    ("Hall plot: cumulative sum of (Pwf - Pres) * 1 day versus cumulative injected volume; slope increase = loss of injectivity.", None),
    ("Gas (AGI) wells: QC and PROSPER link only; the native model covers water injectors.", None),
    ("", None),
    ("QC RULES (Daily_Monitor)", F_B),
    ("Day status (RLIC rules, thresholds on Control!C27:C28): NO DATA = no rate, IWHP or choke; MISSING RATE; SHUT-IN = rate <= 0;", None),
    ("  ACTIVE = rate > 0 and choke > 5 %; INACTIVE (CHOKE) = rate > 0, choke <= 5 % or missing, IWHP <= 250 psig;", None),
    ("  CHECK CHOKE = rate > 0, choke <= 5 % or missing, IWHP > 250 psig (excluded until the choke is checked).", None),
    ("Pressure (active days only): VALID = IWHP > 0; REJECTED = IWHP <= 0; MISSING = no IWHP. The rate of an active day stays valid evidence.", None),
    ("QC (final): the day status when not ACTIVE; PRESSURE REJECTED / PRESSURE MISSING; RATE OUTLIER = |rate/median - 1| > Control", None),
    ("  tolerance (skipped when the median is 0); WHP OUTLIER = |IWHP - median| > tolerance; otherwise OK.", None),
    ("Calibration eligibility = QC OK. PROSPER simulation eligibility = Day status ACTIVE and Pressure VALID.", None),
    ("Import: a number stored as text is read as a number; for a well and date repeated anywhere in the file a value beats a blank,", None),
    ("and between two different values the later row wins and the conflict is logged as a warning. Choke is imported when the file has it.", None),
    ("Only QC = OK days are used for calibration, model ratio, cumulative injection and Hall plot.  Gas wells use the same day rules.", None),
    ("", None),
    (f"Status data: RLIC_status_3y (DUMMY synthetic), {D0:%d-%b-%Y} to {D1:%d-%b-%Y}, {len(wells)} wells "
     f"({len(water_wells)} water injectors, {len(gas_wells)} acid-gas injectors).", None),
]
for i, (t, f) in enumerate(readme, 1):
    c = rd.cell(i, 1, t)
    c.font = f or Font(name=FONT)
rd.column_dimensions["A"].width = 150

# ================================================================ Control
ct = wb.create_sheet("Control")
ct.column_dimensions["A"].width = 2
ct.column_dimensions["B"].width = 42
ct.column_dimensions["C"].width = 62
ct.column_dimensions["D"].width = 70
ct["B2"] = "CONTROL  -  run settings for the PROSPER link"
ct["B2"].font = F_T
for c, t in ((2, "Setting"), (3, "Value"), (4, "Note")):
    hdr(ct, 4, c, t)
controls = [
    # row, name, value, note, assumed
    (5, "PROSPER file folder", r"C:\PROSPER\RLIC", "Folder with one .Out per well (Wells!PROSPER file).", True),
    (6, "Template .Out for WATER injectors (optional)", r"C:\PROSPER\RLIC\TEMPLATE_WATER_INJ.Out", "Copied by 'Create files from template' for missing water injector files only.", True),
    (7, "Open file command", 'PROSPER.OPENFILE("{file}")', "{file} is replaced by the full path.", False),
    (8, "Save file command", 'PROSPER.SAVEFILE("{file}")', "", False),
    (9, "System calculation command", "PROSPER.ANL.SYS.CALC", "", False),
    (10, "Save PROSPER file after Push / Calibrate (Y/N)", "N", "N (default) = changes stay in PROSPER memory only. Y = save the .Out, only if every required input was pushed, the well is APPROVED and a backup copy was made first.", False),
    (11, "Calibration target field (Calibration key)", "TEST_RATE", "Measured rate the PI is tuned to.", False),
    (12, "Calibration knob field (Prosper_Map key)", "PI", "PI tag is varied (secant method).", False),
    (13, "Calibration result field (Prosper_Map key)", "RATE", "Calculated injection rate tag read after each run.", False),
    (14, "Calibration tolerance (fraction of rate)", 0.002, "Stop when |q_PROSPER / q_test - 1| < tolerance.", False),
    (15, "Calibration max iterations", 15, "", False),
    (16, "QC rate tolerance (fraction of median)", 0.25, "Daily rate outside median*(1 +/- tol) = RATE OUTLIER.", False),
    (17, "QC IWHP tolerance (psi from median)", 60, "Daily IWHP further than this from the median = WHP OUTLIER.", False),
    (18, "Selected water injector (Plot / Sensitivity)", water_wells[0], "Drop-down.", False),
    (19, "PROSPER command timeout (s)", 300, "Max wait for OPENFILE / CALC when run asynchronously. Sensitivity IWHP cases: Sensitivity!J2:N2.", False),
    (20, "Overwrite Wells inputs on Pull (Y/N)", "N", "N = Pull writes to Prosper_Readback only (recommended).", False),
    (21, "Push inputs whenever a file is opened (Y/N)", "Y", "Y = Run / Calibrate / Sensitivity re-push the Excel inputs of APPROVED wells after opening each .Out. A failed required input stops that well.", False),
    (25, "Template .Out for GAS injectors (optional)", r"C:\PROSPER\RLIC\TEMPLATE_GAS_INJ.Out", "Copied for missing gas injector files only. Blank = gas wells are skipped.", True),
    (26, "Backup folder (copy of the .Out before each save)", r"C:\PROSPER\RLIC\Backup", "Blank = <PROSPER file folder>\\Backup. A save is cancelled if the backup copy fails.", True),
    (27, "Choke above which a day with rate > 0 is ACTIVE (%)", 5, "RLIC rule: rate > 0 and choke > this value = active injection day.", False),
    (28, "IWHP limit for a closed / missing choke (psig)", 250, "Rate > 0, choke <= C27 or missing: IWHP <= this = INACTIVE (CHOKE); above it = CHECK CHOKE. Both are excluded.", False),
]
for r, n, v, note, assumed in controls:
    put(ct, r, 2, n, F_B)
    put(ct, r, 3, v, F_IN, fill=FILL_ASSUME if assumed else FILL_IN)
    put(ct, r, 4, note, F_N)
ct["C14"].number_format = "0.0%"
ct["C16"].number_format = "0%"
dv = DataValidation(type="list", formula1=f"=Wells!$B$6:$B${5 + len(water_wells)}", allow_blank=False)
ct.add_data_validation(dv)
dv.add("C18")
ct["B24"] = "MORE SETTINGS (V2)"
ct["B24"].font = F_B
for c in ("C10", "C20", "C21"):
    dvy = DataValidation(type="list", formula1='"Y,N"')
    ct.add_data_validation(dvy)
    dvy.add(c)
ct["B22"] = "MACRO BUTTONS (created by InstallButtons) appear from cell F4 to the right."
ct["B22"].font = F_N
ct["B23"] = "Last macro status:"
ct["B23"].font = F_B
ct["C23"] = "(not run)"
ct["C23"].font = F_LINK

# ================================================================ Wells
we = wb.create_sheet("Wells")
we["A1"] = "WELLS  -  model inputs (one row per well)"
we["A1"].font = F_T
we["A2"] = ("Yellow = ASSUMED placeholder (no completion / reservoir data supplied) - replace with real data, then set APPROVED = Y. "
            "Only APPROVED wells are pushed to / saved in PROSPER. Row 5 = field keys used by Prosper_Map and macros.")
we["A2"].font = F_N
# key, header, width, fmt
wcols = [
    ("NO", "#", 4, "0"),
    ("WELL", "Well", 9, None),
    ("SYSTEM", "System / status sheet", 12, None),
    ("TYPE", "Well type", 13, None),
    ("RUN", "Run in macros (Y/N)", 8, None),
    ("APPROVED", "Inputs approved to write to PROSPER (Y/N)", 10, None),
    ("PROSPER_FILE", "PROSPER file (.Out)", 18, None),
    ("PRES", "Reservoir pressure Pres (psig)", 11, "#,##0"),
    ("TRES", "Reservoir temp (degF)", 9, "0"),
    ("WHT", "Injection temp at wellhead (degF)", 10, "0"),
    ("WC", "Water cut (%)", 8, "0"),
    ("MD_PERF", "Mid-perf MD (ft)", 9, "#,##0"),
    ("TVD_PERF", "Mid-perf TVD (ft)", 9, "#,##0"),
    ("TBG_MD", "Tubing shoe MD (ft)", 9, "#,##0"),
    ("TBG_ID", "Tubing ID (in)", 8, "0.000"),
    ("TBG_ROUGH", "Tubing roughness (in)", 9, "0.0000"),
    ("FRIC_MULT", "Friction multiplier (native)", 9, "0.00"),
    ("SAL_PPM", "Water salinity (ppm)", 9, "#,##0"),
    ("MU_W", "Water viscosity (cP)", 8, "0.00"),
    ("BW", "Bw (rb/stb)", 7, "0.000"),
    ("PERM", "Permeability k (mD)", 9, "#,##0"),
    ("HEIGHT", "Net height h (ft)", 8, "#,##0"),
    ("RE", "Drainage radius re (ft)", 9, "#,##0"),
    ("RW", "Wellbore radius rw (ft)", 8, "0.000"),
    ("GAS_SG", "Gas gravity (AGI)", 8, "0.000"),
    ("H2S", "H2S (mol%)", 7, "0.0"),
    ("CO2", "CO2 (mol%)", 7, "0.0"),
    ("CAL_START", "Calibration window start", 11, "dd-mmm-yyyy"),
    ("CAL_END", "Calibration window end", 11, "dd-mmm-yyyy"),
    ("NOTES", "Notes", 40, None),
]
WK = {k: i + 1 for i, (k, *_r) in enumerate(wcols)}
for i, (k, h, w, f) in enumerate(wcols, 1):
    hdr(we, 4, i, h, w)
    c = we.cell(5, i, k)
    c.font = Font(name=FONT, size=8, color="595959")
    c.fill = FILL_KEY
    c.alignment = Alignment(horizontal="center")
we.row_dimensions[4].height = 58
WROW = {}
cal_end = D1
cal_start = D1 - dt.timedelta(89)
for n, w in enumerate(wells):
    r = 6 + n
    WROW[w] = r
    gas = w in gas_wells
    vals = {
        "NO": n + 1, "WELL": w, "SYSTEM": system_of[w],
        "TYPE": "GAS INJECTOR" if gas else "WATER INJECTOR",
        "RUN": "Y", "APPROVED": "N", "PROSPER_FILE": f"{w}.Out",
        "PRES": 3200 if gas else 1900, "TRES": 180 if gas else 150, "WHT": 100 if gas else 95,
        "WC": 0 if gas else 100,
        "MD_PERF": (7200 if gas else 4000) + (600 if w.endswith(("A", "B")) else 0),
        "TVD_PERF": 6500 if gas else 4000,
        "TBG_MD": ((7200 if gas else 4000) + (600 if w.endswith(("A", "B")) else 0)) - 100,
        "TBG_ID": 2.992 if gas else 3.958, "TBG_ROUGH": 0.0006, "FRIC_MULT": 1.0,
        "SAL_PPM": 35000, "MU_W": 0.55, "BW": 1.01,
        "PERM": 250, "HEIGHT": 80, "RE": 1500, "RW": 0.354,
        "GAS_SG": 1.35 if gas else None, "H2S": 30.0 if gas else None, "CO2": 60.0 if gas else None,
        "CAL_START": cal_start, "CAL_END": cal_end,
        "NOTES": "ALL numeric inputs are ASSUMED placeholders - replace." if not gas
        else "ASSUMED placeholders. Rate unit assumed MMscf/d. Native model not applied (PROSPER only).",
    }
    for k, col in WK.items():
        v = vals.get(k)
        f = wcols[col - 1][3]
        assumed = k in {"PRES", "TRES", "WHT", "MD_PERF", "TVD_PERF", "TBG_MD", "TBG_ID", "TBG_ROUGH",
                        "SAL_PPM", "MU_W", "BW", "PERM", "HEIGHT", "RE", "RW", "GAS_SG", "H2S", "CO2"}
        if gas and k in {"SAL_PPM", "MU_W", "BW", "WC"}:
            assumed = False
        cell = put(we, r, col, v, F_IN, f, FILL_ASSUME if (assumed and v is not None) else None)
for k in ("RUN", "APPROVED"):
    dvr = DataValidation(type="list", formula1='"Y,N"')
    we.add_data_validation(dvr)
    dvr.add(f"{CL(WK[k])}6:{CL(WK[k])}{5 + len(wells)}")
we.freeze_panes = "C6"
we.cell(7 + len(wells), 1, "Placeholder basis: water injectors 4-1/2in tubing (ID 3.958in) to ~4,000 ft TVD, Pres 1,900 psig, "
        "35,000 ppm water; deviated sidetracks (A/B) +600 ft MD. AGI: 3-1/2in tubing, 6,500 ft TVD. "
        "Chosen only so the synthetic status data gives physically plausible injectivity; they are not RLIC data.").font = F_N
LASTW = 5 + len(wells)


def wref(key, row):
    return f"Wells!${CL(WK[key])}${row}"


# ================================================================ Daily_Monitor (raw blocks)
dm = wb.create_sheet("Daily_Monitor")
dm["A1"] = "DAILY MONITOR  -  status data (blue, imported) + QC + native model per day"
dm["A1"].font = F_T
dm["A2"] = ("Rate: water bbl/d, gas MMscf/d (assumed). IWHP psig. Choke %. Day status = RLIC rule (active injection), Pressure = "
            "pressure evidence on active days, QC = final flag: only QC = OK rows feed calibration, model ratio, cumulative and Hall plot.")
dm["A2"].font = F_N
WB_COLS = ["Rate", "IWHP", "Choke", "Day status", "Pressure", "QC", "Pwf native (psig)", "Model rate @IWHP",
           "Actual / model", "Cum inj OK (bbl)", "Hall sum (psi.d)"]
GB_COLS = ["Rate", "IWHP", "Choke", "Day status", "Pressure", "QC"]
OFF = {k: i for i, k in enumerate(WB_COLS)}          # column offset inside a well block
R0 = 5                     # first data row
RN = R0 + NDAY - 1
hdr(dm, 4, 1, "Date", 12)
hdr(dm, 3, 1, "Well >")
for i, d in enumerate(days):
    c = dm.cell(R0 + i, 1, d)
    c.number_format = "dd-mmm-yyyy"
    c.font = F_IN
BLOCK = {}
col = 2
for w in wells:
    cols = GB_COLS if w in gas_wells else WB_COLS
    BLOCK[w] = col
    dm.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col + len(cols) - 1)
    hdr(dm, 3, col, w)
    for j, h in enumerate(cols):
        hdr(dm, 4, col + j, h, {"Choke": 7, "Day status": 15, "Pressure": 10, "QC": 15}.get(h, 10))
    col += len(cols)
dm.row_dimensions[4].height = 44
dm.freeze_panes = "B5"

# ================================================================ Calibration
ca = wb.create_sheet("Calibration")
ca["A1"] = "CALIBRATION  -  test point, native injector model and calibrated injectivity index"
ca["A1"].font = F_T
ca["A2"] = ("Test point = average of QC = OK days inside the well's calibration window (Wells sheet). "
            "Green = link from Wells / Prosper_Results. Native columns apply to water injectors only.")
ca["A2"].font = F_N
ccols = [
    ("WELL", "Well", 9, None),
    ("TYPE", "Type", 14, None),
    ("MED_RATE", "Median rate (all days)", 10, "#,##0.0"),
    ("MED_WHP", "Median IWHP (psig)", 9, "0.0"),
    ("N_OK", "OK days in window", 8, "0"),
    ("TEST_RATE", "Test rate q_test", 10, "#,##0.0"),
    ("TEST_WHP", "Test IWHP (psig)", 9, "0.0"),
    ("TEST_WHT", "Test inj. temp (degF)", 9, "0"),
    ("PRES", "Pres (psig)", 9, "#,##0"),
    ("RHO", "Water density (lb/ft3)", 9, "0.00"),
    ("PH", "Hydrostatic head (psi)", 9, "#,##0.0"),
    ("VEL", "Velocity (ft/s)", 8, "0.00"),
    ("RE_NO", "Reynolds no.", 10, "#,##0"),
    ("FDARCY", "Darcy f", 8, "0.00000"),
    ("DPF", "Friction dP (psi)", 9, "0.0"),
    ("PWF_TEST", "Pwf at test (psig)", 9, "#,##0.0"),
    ("DP_RES", "Pwf - Pres (psi)", 9, "#,##0.0"),
    ("II_CAL", "Calibrated II native (bbl/d/psi)", 11, "0.000"),
    ("KFRIC", "k friction (psi/(bbl/d)^2)", 12, "0.000E+00"),
    ("II_THEORY", "Theoretical II (S=0)", 10, "0.000"),
    ("SKIN_IMPL", "Implied skin", 8, "0.0"),
    ("PR_PI", "PROSPER PI (last run / matched)", 10, "0.000"),
    ("PI_PUSH", "PI to push to PROSPER", 10, "0.000"),
    ("PR_RATE", "PROSPER rate at test IWHP", 10, "#,##0.0"),
    ("PR_BHP", "PROSPER BHP (psig)", 10, "#,##0.0"),
    ("D_RATE", "PROSPER vs test rate", 9, "0.0%"),
    ("D_BHP", "PROSPER BHP - native Pwf (psi)", 10, "0.0"),
    ("D_PI", "PROSPER PI / native II", 9, "0.000"),
    ("CAL_PI", "Last converged PROSPER PI (calibration)", 11, "0.000"),
    ("PI_STATE", "PROSPER PI status", 13, None),
    ("CAL_SIG_NOW", "Input signature now (compared with the one stored at calibration)", 40, None),
]
CK = {k: i + 1 for i, (k, *_r) in enumerate(ccols)}
for i, (k, h, w, f) in enumerate(ccols, 1):
    hdr(ca, 4, i, h, w)
    c = ca.cell(5, i, k)
    c.font = Font(name=FONT, size=8, color="595959")
    c.fill = FILL_KEY
    c.alignment = Alignment(horizontal="center")
ca.row_dimensions[4].height = 58
ca.freeze_panes = "B6"
CROW = {}
# Inputs that define the PROSPER model a calibrated PI belongs to (plus the test point).
SIG_KEYS = ["PRES", "TRES", "WHT", "WC", "MD_PERF", "TVD_PERF", "TBG_MD", "TBG_ID", "TBG_ROUGH", "SAL_PPM",
            "GAS_SG", "H2S", "CO2", "CAL_START", "CAL_END"]


def cref(key, row, absolute=True):
    return f"Calibration!${CL(CK[key])}${row}" if absolute else f"{CL(CK[key])}{row}"


for n, w in enumerate(wells):
    r = 6 + n
    CROW[w] = r
    wr = WROW[w]
    b = BLOCK[w]
    rc, pc, qc = CL(b), CL(b + 1), CL(b + OFF["QC"])
    dr = f"Daily_Monitor!$A${R0}:$A${RN}"
    rr = f"Daily_Monitor!${rc}${R0}:${rc}${RN}"
    pr = f"Daily_Monitor!${pc}${R0}:${pc}${RN}"
    qr = f"Daily_Monitor!${qc}${R0}:${qc}${RN}"
    win = f'{dr},">="&{wref("CAL_START", wr)},{dr},"<="&{wref("CAL_END", wr)},{qr},"OK"'
    gas = w in gas_wells
    C = lambda k: f"{CL(CK[k])}{r}"
    f = {
        "WELL": f"={wref('WELL', wr)}",
        "TYPE": f"={wref('TYPE', wr)}",
        "MED_RATE": f"=MEDIAN({rr})",
        "MED_WHP": f"=MEDIAN({pr})",
        "N_OK": f"=COUNTIFS({win})",
        "TEST_RATE": f'=IF({C("N_OK")}>0,AVERAGEIFS({rr},{win}),"")',
        "TEST_WHP": f'=IF({C("N_OK")}>0,AVERAGEIFS({pr},{win}),"")',
        "TEST_WHT": f"={wref('WHT', wr)}",
        "PRES": f"={wref('PRES', wr)}",
        "PR_PI": f'=IFERROR(IF(INDEX(Prosper_Results!$D:$D,MATCH({C("WELL")},Prosper_Results!$A:$A,0))="","",INDEX(Prosper_Results!$D:$D,MATCH({C("WELL")},Prosper_Results!$A:$A,0))),"")',
        "PR_RATE": f'=IFERROR(IF(INDEX(Prosper_Results!$E:$E,MATCH({C("WELL")},Prosper_Results!$A:$A,0))="","",INDEX(Prosper_Results!$E:$E,MATCH({C("WELL")},Prosper_Results!$A:$A,0))),"")',
        "PR_BHP": f'=IFERROR(IF(INDEX(Prosper_Results!$F:$F,MATCH({C("WELL")},Prosper_Results!$A:$A,0))="","",INDEX(Prosper_Results!$F:$F,MATCH({C("WELL")},Prosper_Results!$A:$A,0))),"")',
        "D_RATE": f'=IF(AND(ISNUMBER({C("PR_RATE")}),ISNUMBER({C("TEST_RATE")})),{C("PR_RATE")}/{C("TEST_RATE")}-1,"")',
        "CAL_PI": f'=IFERROR(IF(INDEX(Prosper_Results!$M:$M,MATCH({C("WELL")},Prosper_Results!$A:$A,0))="","",INDEX(Prosper_Results!$M:$M,MATCH({C("WELL")},Prosper_Results!$A:$A,0))),"")',
        "PI_STATE": (f'=IF(IFERROR(INDEX(Prosper_Results!$N:$N,MATCH({C("WELL")},Prosper_Results!$A:$A,0))&"","")="","NOT CALIBRATED",'
                     f'IF(AND(INDEX(Prosper_Results!$N:$N,MATCH({C("WELL")},Prosper_Results!$A:$A,0))&""={C("CAL_SIG_NOW")},'
                     f'LEFT(INDEX(Prosper_Results!$Q:$Q,MATCH({C("WELL")},Prosper_Results!$A:$A,0))&"",7)<>"INVALID"),"CURRENT","OUTDATED"))'),
        "CAL_SIG_NOW": "=" + '&"|"&'.join(
            [wref(k, wr) for k in SIG_KEYS]
            + [f'IF(ISNUMBER({C("TEST_RATE")}),ROUND({C("TEST_RATE")},2),"")',
               f'IF(ISNUMBER({C("TEST_WHP")}),ROUND({C("TEST_WHP")},3),"")',
               f'"FILE="&Control!$C$5&"/"&{wref("PROSPER_FILE", wr)}',
               f'"SRC="&IF(AND({wref("APPROVED", wr)}="Y",Control!$C$21="Y"),"EXCEL","FILE")']),
        "PI_PUSH": (f'=IF(AND({C("PI_STATE")}="CURRENT",ISNUMBER({C("CAL_PI")})),{C("CAL_PI")},IF(ISNUMBER({C("II_CAL")}),{C("II_CAL")},""))' if not gas
                    else f'=IF(AND({C("PI_STATE")}="CURRENT",ISNUMBER({C("CAL_PI")})),{C("CAL_PI")},"")'),
    }
    if not gas:
        S = f"({wref('SAL_PPM', wr)}/10000)"
        ID = wref("TBG_ID", wr)
        f.update({
            "RHO": f"=62.368+0.438603*{S}+0.00160074*{S}^2",
            "PH": f"={C('RHO')}/144*{wref('TVD_PERF', wr)}",
            "VEL": f'=IF(ISNUMBER({C("TEST_RATE")}),{C("TEST_RATE")}*5.615/86400/(PI()/4*({ID}/12)^2),"")',
            "RE_NO": f'=IF(ISNUMBER({C("VEL")}),1488*{C("RHO")}*{C("VEL")}*({ID}/12)/{wref("MU_W", wr)},"")',
            "FDARCY": f'=IF(ISNUMBER({C("RE_NO")}),0.25/LOG10({wref("TBG_ROUGH", wr)}/(3.7*{ID})+5.74/{C("RE_NO")}^0.9)^2,"")',
            "DPF": f'=IF(ISNUMBER({C("FDARCY")}),{wref("FRIC_MULT", wr)}*{C("FDARCY")}*({wref("MD_PERF", wr)}/({ID}/12))*{C("RHO")}*{C("VEL")}^2/(2*32.174)/144,"")',
            "PWF_TEST": f'=IF(ISNUMBER({C("DPF")}),{C("TEST_WHP")}+{C("PH")}-{C("DPF")},"")',
            "DP_RES": f'=IF(ISNUMBER({C("PWF_TEST")}),{C("PWF_TEST")}-{C("PRES")},"")',
            "II_CAL": f'=IF(AND(ISNUMBER({C("DP_RES")}),N({C("DP_RES")})>0),{C("TEST_RATE")}/{C("DP_RES")},"")',
            "KFRIC": f'=IF(ISNUMBER({C("DPF")}),{C("DPF")}/{C("TEST_RATE")}^2,"")',
            "II_THEORY": f"={wref('PERM', wr)}*{wref('HEIGHT', wr)}/(141.2*{wref('BW', wr)}*{wref('MU_W', wr)}*(LN({wref('RE', wr)}/{wref('RW', wr)})-0.75))",
            "SKIN_IMPL": f'=IF(ISNUMBER({C("II_CAL")}),{wref("PERM", wr)}*{wref("HEIGHT", wr)}/(141.2*{wref("BW", wr)}*{wref("MU_W", wr)}*{C("II_CAL")})-(LN({wref("RE", wr)}/{wref("RW", wr)})-0.75),"")',
            "D_BHP": f'=IF(AND(ISNUMBER({C("PR_BHP")}),ISNUMBER({C("PWF_TEST")})),{C("PR_BHP")}-{C("PWF_TEST")},"")',
            "D_PI": f'=IF(AND(ISNUMBER({C("PR_PI")}),ISNUMBER({C("II_CAL")})),{C("PR_PI")}/{C("II_CAL")},"")',
        })
    else:
        for k in ("RHO", "PH", "VEL", "RE_NO", "FDARCY", "DPF", "PWF_TEST", "DP_RES", "II_CAL", "KFRIC",
                  "II_THEORY", "SKIN_IMPL", "D_BHP", "D_PI"):
            f[k] = "n/a"
        f["D_PI"] = "n/a"
    for k, colno in CK.items():
        v = f.get(k, "")
        font = F_LINK if k in ("WELL", "TYPE", "TEST_WHT", "PRES", "PR_PI", "PR_RATE", "PR_BHP", "CAL_PI") else F_CALC
        cell = put(ca, r, colno, v, font, ccols[colno - 1][3])
        if v == "n/a":
            cell.font = F_N
            cell.alignment = Alignment(horizontal="center")
LASTC = 5 + len(wells)
ca.cell(LASTC + 2, 1, "Native model assumes fresh-water-like density from salinity at standard conditions (no P/T correction), "
        "constant viscosity, tubing to mid-perf MD, no choke loss below the IWHP gauge.").font = F_N
ca.cell(LASTC + 3, 1, "Implied skin uses the Wells reservoir inputs (k, h, re, rw), which are ASSUMED placeholders: interpret only after replacing them.").font = F_N
ca.cell(LASTC + 4, 1, "PI_STATE: CURRENT = the last accepted PROSPER calibration matches today's inputs, test point, .Out file name and input source "
        "(EXCEL = APPROVED Excel inputs pushed, FILE = inputs in the .Out); OUTDATED = one of them changed, or the macros found that the .Out file "
        "or the Prosper_Map tags changed since (Prosper_Results!CAL_SIG starts with INVALID). PI_PUSH then falls back to the native II.").font = F_N

# ---------------------------------------------------------------- Daily_Monitor data + formulas
TOLR = "Control!$C$16"
TOLP = "Control!$C$17"
CHOKE_ON = "Control!$C$27"
P_LOW = "Control!$C$28"
for w in wells:
    b = BLOCK[w]
    s = series[w]
    cr = CROW[w]
    gas = w in gas_wells
    rc, pc, chc = CL(b), CL(b + 1), CL(b + OFF["Choke"])
    dsc, psc, qcl = CL(b + OFF["Day status"]), CL(b + OFF["Pressure"]), CL(b + OFF["QC"])
    for i, d in enumerate(days):
        r = R0 + i
        rate, whp, chk = s.get(d, (None, None, None))
        for off, v, fmt in ((0, rate, "#,##0.0" if gas else "#,##0"), (1, whp, "0.0"), (OFF["Choke"], chk, "0")):
            c_ = dm.cell(r, b + off, v if isinstance(v, (int, float)) else None)
            c_.font = F_IN
            c_.number_format = fmt
        R, P, CH = f"{rc}{r}", f"{pc}{r}", f"{chc}{r}"
        DS, PS = f"{dsc}{r}", f"{psc}{r}"
        # RLIC day rules: active injection needs rate > 0 and choke above the threshold
        dm.cell(r, b + OFF["Day status"], (
            f'=IF(AND({R}="",{P}="",{CH}=""),"NO DATA",IF(NOT(ISNUMBER({R})),"MISSING RATE",IF({R}<=0,"SHUT-IN",'
            f'IF(AND(ISNUMBER({CH}),N({CH})>{CHOKE_ON}),"ACTIVE",'
            f'IF(AND(ISNUMBER({P}),N({P})>{P_LOW}),"CHECK CHOKE","INACTIVE (CHOKE)")))))')).font = F_CALC
        dm.cell(r, b + OFF["Pressure"], (
            f'=IF({DS}<>"ACTIVE","",IF(NOT(ISNUMBER({P})),"MISSING",IF({P}<=0,"REJECTED","VALID")))')).font = F_CALC
        dm.cell(r, b + OFF["QC"], (
            f'=IF({DS}<>"ACTIVE",{DS},IF({PS}<>"VALID","PRESSURE "&{PS},'
            f'IF(IF(N({cref("MED_RATE", cr)})>0,ABS({R}/{cref("MED_RATE", cr)}-1)>{TOLR},FALSE),"RATE OUTLIER",'
            f'IF(ABS({P}-{cref("MED_WHP", cr)})>{TOLP},"WHP OUTLIER","OK"))))')).font = F_CALC
        if gas:
            continue
        Q = f"{qcl}{r}"
        PH, PRES, II, K = cref("PH", cr), cref("PRES", cr), cref("II_CAL", cr), cref("KFRIC", cr)
        o_pwf, o_mdl, o_rat, o_cum, o_hall = (OFF[k] for k in ("Pwf native (psig)", "Model rate @IWHP", "Actual / model",
                                                                 "Cum inj OK (bbl)", "Hall sum (psi.d)"))
        pwf = f"{CL(b + o_pwf)}{r}"
        mdl = f"{CL(b + o_mdl)}{r}"
        dm.cell(r, b + o_pwf, f'=IF(AND({Q}="OK",ISNUMBER({K})),{P}+{PH}-{K}*{R}^2,"")').number_format = "#,##0.0"
        dm.cell(r, b + o_mdl, f'=IF(AND({Q}="OK",ISNUMBER({II}),ISNUMBER({K})),'
                              f'IF({P}+{PH}-{PRES}<=0,0,IF({K}<=0,{II}*({P}+{PH}-{PRES}),'
                              f'(SQRT(1+4*{II}^2*{K}*({P}+{PH}-{PRES}))-1)/(2*{II}*{K}))),"")'
                ).number_format = "#,##0"
        dm.cell(r, b + o_rat, f'=IF(AND(ISNUMBER({mdl}),N({mdl})>0),{R}/{mdl},"")').number_format = "0.000"
        prev_c = f"{CL(b + o_cum)}{r - 1}" if i else "0"
        prev_h = f"{CL(b + o_hall)}{r - 1}" if i else "0"
        dm.cell(r, b + o_cum, f'={prev_c}+IF({Q}="OK",{R},0)').number_format = "#,##0"
        dm.cell(r, b + o_hall, f'={prev_h}+IF(AND({Q}="OK",ISNUMBER({pwf})),{pwf}-{PRES},0)').number_format = "#,##0"
        for j in range(o_pwf, o_hall + 1):
            dm.cell(r, b + j).font = F_CALC

def style_series(s_, kind, color, size=None):
    """kind 'marker' = points only, 'line' = line only. Explicit colours so every renderer shows them."""
    if kind == "marker":
        s_.marker.symbol = "circle"
        s_.marker.size = size or 3
        s_.marker.graphicalProperties.solidFill = color
        s_.marker.graphicalProperties.line.solidFill = color
        s_.graphicalProperties.line.noFill = True
    else:
        s_.marker.symbol = "none"
        s_.graphicalProperties.line.solidFill = color
        s_.graphicalProperties.line.width = int((size or 1.5) * 12700)
    s_.smooth = False


# ================================================================ Sensitivity (native)
se = wb.create_sheet("Sensitivity")
se["A1"] = "SENSITIVITY  -  native VLP (several IWHP) vs IPR for the selected water injector"
se["A1"].font = F_T
se["A2"] = "Well selected on Control!C18. IWHP cases in blue are editable. PROSPER operating points filled by macro 'PROSPER WHP sensitivity'."
se["A2"].font = F_N
lab = [("Well", "=Control!$C$18", None),
       ("Calibration row", f'=MATCH(B4,Calibration!$A$6:$A${LASTC},0)+5', "0"),
       ("Pres (psig)", '=INDEX(Calibration!$I:$I,$B$5)', "#,##0"),
       ("Hydrostatic head (psi)", '=INDEX(Calibration!$K:$K,$B$5)', "#,##0.0"),
       ("Calibrated II (bbl/d/psi)", '=INDEX(Calibration!$R:$R,$B$5)', "0.000"),
       ("Water density (lb/ft3)", '=INDEX(Calibration!$J:$J,$B$5)', "0.00"),
       ("Wells row", f'=MATCH(B4,Wells!$B$6:$B${LASTW},0)+5', "0"),
       ("Tubing ID (in)", f"=INDEX(Wells!${CL(WK['TBG_ID'])}:${CL(WK['TBG_ID'])},$B$10)", "0.000"),
       ("Roughness (in)", f"=INDEX(Wells!${CL(WK['TBG_ROUGH'])}:${CL(WK['TBG_ROUGH'])},$B$10)", "0.0000"),
       ("Mid-perf MD (ft)", f"=INDEX(Wells!${CL(WK['MD_PERF'])}:${CL(WK['MD_PERF'])},$B$10)", "#,##0"),
       ("Viscosity (cP)", f"=INDEX(Wells!${CL(WK['MU_W'])}:${CL(WK['MU_W'])},$B$10)", "0.00"),
       ("Friction multiplier", f"=INDEX(Wells!${CL(WK['FRIC_MULT'])}:${CL(WK['FRIC_MULT'])},$B$10)", "0.00"),
       ("Test rate (bbl/d)", '=INDEX(Calibration!$F:$F,$B$5)', "#,##0"),
       ("Test IWHP (psig)", '=INDEX(Calibration!$G:$G,$B$5)', "0.0")]
se.column_dimensions["A"].width = 26
se.column_dimensions["B"].width = 14
for i, (l, fml, fmt) in enumerate(lab):
    put(se, 4 + i, 1, l, F_B)
    put(se, 4 + i, 2, fml, F_LINK, fmt)
WHPS = [300, 400, 500, 600, 700]
hdr(se, 3, 4, "Rate (bbl/d)", 11)
hdr(se, 3, 5, "Velocity (ft/s)", 9)
hdr(se, 3, 6, "Reynolds", 10)
hdr(se, 3, 7, "Darcy f", 9)
hdr(se, 3, 8, "Friction dP (psi)", 9)
hdr(se, 3, 9, "IPR Pwf (psig)", 10)
for j, p in enumerate(WHPS):
    hdr(se, 3, 10 + j, f'="VLP Pwf @ "&{CL(10 + j)}2&" psig"', 11)
    put(se, 2, 10 + j, p, F_IN, "0")
se.cell(1, 10, "IWHP cases (psig):").font = F_B
NQ = 33
for i in range(NQ):
    r = 4 + i
    q = i * 500
    put(se, r, 4, q, F_IN, "#,##0")
    put(se, r, 5, f"=D{r}*5.615/86400/(PI()/4*($B$11/12)^2)", fmt="0.00")
    put(se, r, 6, f'=IF(D{r}>0,1488*$B$9*E{r}*($B$11/12)/$B$14,"")', fmt="#,##0")
    put(se, r, 7, f'=IF(D{r}>0,0.25/LOG10($B$12/(3.7*$B$11)+5.74/F{r}^0.9)^2,"")', fmt="0.00000")
    put(se, r, 8, f'=IF(D{r}>0,$B$15*G{r}*($B$13/($B$11/12))*$B$9*E{r}^2/(2*32.174)/144,0)', fmt="0.0")
    put(se, r, 9, f"=$B$6+D{r}/$B$8", fmt="#,##0")
    for j in range(len(WHPS)):
        put(se, r, 10 + j, f"={CL(10 + j)}$2+$B$7-H{r}", fmt="#,##0")
# operating points
OR0 = 4 + NQ + 2
put(se, OR0, 4, "Operating point (native: VLP/IPR crossing on rate grid)", F_B)
hdr(se, OR0 + 1, 4, "IWHP (psig)")
hdr(se, OR0 + 1, 5, "Native rate (bbl/d)")
hdr(se, OR0 + 1, 6, "Native Pwf (psig)")
hdr(se, OR0 + 1, 7, "PROSPER rate")
hdr(se, OR0 + 1, 8, "PROSPER BHP")
hdr(se, OR0 + 1, 9, "Rate diff")
hdr(se, OR0 + 1, 10, "IWHP used by PROSPER run")
put(se, OR0, 7, "PROSPER run for:", F_B)
put(se, OR0, 8, None, F_LINK)
put(se, OR0, 9, (f'=IF(H{OR0}="","NOT RUN",IF(OR(H{OR0}<>$B$4,K{OR0}<>L{OR0},SUMPRODUCT(--(J{OR0 + 2}:J{OR0 + 6}<>D{OR0 + 2}:D{OR0 + 6}))>0),'
                 f'"STALE: well, IWHP cases, inputs, .Out file or PI changed since the PROSPER run - rerun WHP sensitivity",J{OR0}))'), F_CALC)
put(se, OR0, 10, None, F_LINK)        # run result written by the macro: COMPLETE / PARTIAL / FAILED (n/5)
put(se, OR0, 11, None, F_N)           # model signature at the run, written by the macro
put(se, OR0, 12, (f'=INDEX(Calibration!${CL(CK["CAL_SIG_NOW"])}:${CL(CK["CAL_SIG_NOW"])},$B$5)&"|PI="&'
                  f'INDEX(Calibration!${CL(CK["PI_PUSH"])}:${CL(CK["PI_PUSH"])},$B$5)&"|"&'
                  f'INDEX(Calibration!${CL(CK["PI_STATE"])}:${CL(CK["PI_STATE"])},$B$5)'), F_N)
se.cell(OR0 - 1, 11, "Model signature at the PROSPER run / now (K and L must match):").font = F_N
se.cell(OR0 + 8, 4, "Native: solved by interpolating the VLP and IPR curves on the rate grid (first crossing). "
        "PROSPER columns G:H and J are written by the macro; Rate diff is blank when the run is STALE (other well, IWHP cases, inputs, "
        ".Out file or PI). Run result: COMPLETE = every case calculated, PARTIAL = some failed, FAILED = none.").font = F_N
for j in range(len(WHPS)):
    r = OR0 + 2 + j
    vc = CL(10 + j)
    put(se, r, 4, f"={vc}$2", F_LINK, "0")
    # diff = VLP - IPR, decreasing with q.  find last index where diff>=0, interpolate.
    diff = f"(${vc}$4:${vc}${3 + NQ}-$I$4:$I${3 + NQ})"
    k = f"SUMPRODUCT(--({diff}>=0))"
    q1 = f"INDEX($D$4:$D${3 + NQ},{k})"
    q2 = f"INDEX($D$4:$D${3 + NQ},{k}+1)"
    d1 = f"(INDEX(${vc}$4:${vc}${3 + NQ},{k})-INDEX($I$4:$I${3 + NQ},{k}))"
    d2 = f"(INDEX(${vc}$4:${vc}${3 + NQ},{k}+1)-INDEX($I$4:$I${3 + NQ},{k}+1))"
    dlast = f"(INDEX(${vc}$4:${vc}${3 + NQ},{NQ})-INDEX($I$4:$I${3 + NQ},{NQ}))"
    put(se, r, 5, f'=IFERROR(IF({k}=0,0,IF({k}>={NQ},IF({dlast}=0,INDEX($D$4:$D${3 + NQ},{NQ}),"> grid"),'
                  f'{q1}+({q2}-{q1})*{d1}/({d1}-{d2}))),"")', fmt="#,##0")
    put(se, r, 6, f'=IF(ISNUMBER(E{r}),$B$6+E{r}/$B$8,"")', fmt="#,##0")
    put(se, r, 7, None, F_LINK, "#,##0")
    put(se, r, 8, None, F_LINK, "#,##0")
    put(se, r, 9, f'=IF(AND(ISNUMBER(G{r}),ISNUMBER(E{r}),N(E{r})>0,LEFT($I${OR0},5)<>"STALE",$H${OR0}=$B$4,J{r}=D{r}),G{r}/E{r}-1,"")', fmt="0.0%")
    put(se, r, 10, None, F_LINK, "0")

ch = ScatterChart()
ch.title = "Native VLP (by IWHP) vs IPR - selected well"
ch.style = 13
ch.x_axis.title = "Injection rate (bbl/d)"
ch.y_axis.title = "Bottom-hole pressure (psig)"
xref = Reference(se, min_col=4, min_row=4, max_row=3 + NQ)
for j in range(len(WHPS) + 1):
    colno = 9 if j == 0 else 9 + j
    yref = Reference(se, min_col=colno, min_row=3, max_row=3 + NQ)
    s_ = Series(yref, xref, title_from_data=True)
    style_series(s_, "line", ["000000", "4472C4", "70AD47", "FFC000", "ED7D31", "7030A0"][j], 2.25 if j == 0 else 1.5)
    ch.series.append(s_)
ch.height, ch.width = 11, 20
ch.roundedCorners = False
ch.legend.overlay = False
ch.title.overlay = False
ch.x_axis.title.overlay = False
ch.y_axis.title.overlay = False
ch.x_axis.delete = False
ch.y_axis.delete = False
se.add_chart(ch, "P4")

# ================================================================ Plot
pl = wb.create_sheet("Plot")
pl["A1"] = "PLOT  -  actual vs model rate, injectivity ratio and Hall plot (selected water injector)"
pl["A1"].font = F_T
pl["A2"] = "Well:"
pl["A2"].font = F_B
pl["B2"] = "=Control!$C$18"
pl["B2"].font = F_LINK
pl["C2"] = "Block offset:"
pl["C2"].font = F_B
water_names_range = f"Wells!$B$6:$B${5 + len(water_wells)}"
pl["D2"] = f"=(MATCH(B2,{water_names_range},0)-1)*{len(WB_COLS)}"
pl["D2"].font = F_CALC
pl["E2"] = "Columns pulled from Daily_Monitor; non-OK days return NA() on purpose so the charts leave gaps."
pl["E2"].font = F_N
ph = ["Date", "Actual rate (OK)", "Model rate", "Actual/model", "30-day avg ratio", "Cum inj (bbl)", "Hall sum (psi.d)", "IWHP (OK)"]
for j, h in enumerate(ph, 1):
    hdr(pl, 4, j, h, 12)
area = f"Daily_Monitor!$B${R0}:${CL(1 + len(WB_COLS) * len(water_wells))}${RN}"
for i in range(NDAY):
    r = 5 + i
    dr_ = R0 + i
    idx = i + 1

    def g(key):
        return f"INDEX({area},ROW()-4,$D$2+{OFF[key] + 1})"
    put(pl, r, 1, f"=Daily_Monitor!$A{dr_}", F_LINK, "dd-mmm-yyyy")
    ro = OFF["Actual / model"] + 1
    put(pl, r, 2, f'=IF({g("QC")}="OK",{g("Rate")},NA())', fmt="#,##0")
    put(pl, r, 3, f'=IF(ISNUMBER({g("Model rate @IWHP")}),{g("Model rate @IWHP")},NA())', fmt="#,##0")
    put(pl, r, 4, f'=IF(ISNUMBER({g("Actual / model")}),{g("Actual / model")},NA())', fmt="0.000")
    put(pl, r, 5, f'=IFERROR(AVERAGEIF(INDEX({area},MAX(1,ROW()-33),$D$2+{ro}):INDEX({area},ROW()-4,$D$2+{ro}),">0"),NA())', fmt="0.000")
    put(pl, r, 6, f'={g("Cum inj OK (bbl)")}', fmt="#,##0")
    put(pl, r, 7, f'={g("Hall sum (psi.d)")}', fmt="#,##0")
    put(pl, r, 8, f'=IF({g("QC")}="OK",{g("IWHP")},NA())', fmt="0.0")
PR1 = 4 + NDAY


def mkchart(title, xt, yt, xcol, ycols, anchor, date_x=True, ymin=None, ymax=None):
    c = ScatterChart()
    c.title = title
    c.style = 13
    c.x_axis.title = xt
    c.y_axis.title = yt
    xr = Reference(pl, min_col=xcol, min_row=5, max_row=PR1)
    for yc, kind, color, size in ycols:
        yr = Reference(pl, min_col=yc, min_row=4, max_row=PR1)
        s_ = Series(yr, xr, title_from_data=True)
        style_series(s_, kind, color, size)
        c.series.append(s_)
    if ymin is not None:
        c.y_axis.scaling.min = ymin
    if ymax is not None:
        c.y_axis.scaling.max = ymax
    if date_x:
        c.x_axis.number_format = "mmm-yy"
    c.height, c.width = 9, 22
    c.roundedCorners = False
    c.legend.overlay = False
    c.title.overlay = False
    c.x_axis.title.overlay = False
    c.y_axis.title.overlay = False
    c.x_axis.delete = False
    c.y_axis.delete = False
    pl.add_chart(c, anchor)


mkchart("Injection rate: actual vs native model at measured IWHP", "Date", "Rate (bbl/d)", 1,
        [(3, "line", "F28E2B", 0.75), (2, "marker", "1F4E79", 3)], "J4")
mkchart("Injectivity ratio (actual / model)", "Date", "Ratio", 1,
        [(4, "marker", "8FAADC", 3), (5, "line", "C00000", 2.25)], "J23", ymin=0.6, ymax=1.4)
mkchart("Hall plot", "Cumulative injection (bbl)", "Sum (Pwf - Pres) dt  (psi.d)", 6,
        [(7, "line", "1F4E79", 2.0)], "J42", date_x=False)
pl.freeze_panes = "B5"

# ================================================================ Prosper_Map
pm = wb.create_sheet("Prosper_Map")
pm["A1"] = "PROSPER_MAP  -  Excel field <-> PROSPER OpenServer tag"
pm["A1"].font = F_T
pm["A2"] = ("Tags in yellow are PLACEHOLDERS written from common OpenServer conventions - confirm each in PROSPER (Ctrl + right-click a field "
            "shows its OpenServer string) and paste your own. Set Active = N to skip a row.")
pm["A2"].font = F_N
pm["A3"] = ("Direction: PUSH = Excel -> PROSPER before calc;  PULL = PROSPER -> Prosper_Readback;  RESULT = read after each calc;  "
            "RUN = set before each calc (value from Calibration / sensitivity loop).  Applies to: WATER, GAS or ALL.")
pm["A3"].font = F_N
pm["A4"] = ("Paste OpenServer strings in column G only. Required = Y: a failed / blank row stops that well (no calculation, no save). "
            "Required = N: failure is logged as a warning.")
pm["A4"].font = F_N
mh = [("Active", 7), ("Direction", 9), ("Applies to", 9), ("Key", 12), ("Excel sheet", 12), ("Excel field key", 14),
      ("OpenServer tag", 52), ("Units (PROSPER)", 12), ("Description", 44), ("Required (Y/N)", 9)]
for j, (h, w) in enumerate(mh, 1):
    hdr(pm, 5, j, h, w)
maprows = [
    # active, dir, applies, key, sheet, field, tag, units, desc
    ("Y", "RUN", "ALL", "IWHP", "Calibration", "TEST_WHP", "PROSPER.ANL.SYS.Pres", "psig", "Top node (injection wellhead) pressure for the System calc - YOUR IWHP TAG"),
    ("Y", "RUN", "ALL", "WHT", "Calibration", "TEST_WHT", "PROSPER.ANL.SYS.Temp", "degF", "Injection temperature at top node - YOUR TEMP TAG"),
    ("Y", "RESULT", "WATER", "RATE", "Prosper_Results", "PR_RATE", "PROSPER.OUT.SYS.Results[0].Sol.LiqRate", "STB/d", "Calculated injection rate - YOUR INJ RATE TAG"),
    ("Y", "RESULT", "GAS", "RATE", "Prosper_Results", "PR_RATE", "PROSPER.OUT.SYS.Results[0].Sol.GasRate", "MMscf/d", "Calculated gas injection rate (AGI)"),
    ("Y", "RESULT", "ALL", "BHP", "Prosper_Results", "PR_BHP", "PROSPER.OUT.SYS.Results[0].Sol.BHP", "psig", "Calculated bottom-hole pressure"),
    ("Y", "PUSH", "WATER", "PI", "Calibration", "PI_PUSH", "PROSPER.SIN.IPR.Single.Pindex", "STB/d/psi", "Injectivity / productivity index - YOUR PI TAG. Pushes Calibration!PI_PUSH; tuned by 'Calibrate PI'"),
    ("Y", "PUSH", "ALL", "PRES", "Wells", "PRES", "PROSPER.SIN.IPR.Single.Pres", "psig", "Reservoir pressure"),
    ("Y", "PUSH", "ALL", "TRES", "Wells", "TRES", "PROSPER.SIN.IPR.Single.Tres", "degF", "Reservoir temperature"),
    ("Y", "PUSH", "WATER", "WC", "Wells", "WC", "PROSPER.SIN.IPR.Single.Wc", "%", "Water cut (100 for water injector)"),
    ("Y", "PUSH", "WATER", "SAL", "Wells", "SAL_PPM", "PROSPER.PVT.Input.WatSal", "ppm", "Water salinity"),
    ("Y", "PUSH", "GAS", "GAS_SG", "Wells", "GAS_SG", "PROSPER.PVT.Input.GasGrav", "sp.gr.", "Gas gravity"),
    ("Y", "PUSH", "GAS", "H2S", "Wells", "H2S", "PROSPER.PVT.Input.H2S", "mol%", "H2S"),
    ("Y", "PUSH", "GAS", "CO2", "Wells", "CO2", "PROSPER.PVT.Input.CO2", "mol%", "CO2"),
    ("Y", "PUSH", "ALL", "DEV_MD", "Wells", "MD_PERF", "PROSPER.SIN.EQP.Devn.Data[1].Md", "ft", "Deviation survey point 2: MD (point 1 = 0/0 in template)"),
    ("Y", "PUSH", "ALL", "DEV_TVD", "Wells", "TVD_PERF", "PROSPER.SIN.EQP.Devn.Data[1].Tvd", "ft", "Deviation survey point 2: TVD"),
    ("Y", "PUSH", "ALL", "TBG_MD", "Wells", "TBG_MD", "PROSPER.SIN.EQP.Down.Data[1].Depth", "ft", "Tubing bottom MD (downhole equipment row 2; row 1 = Xmas tree)"),
    ("Y", "PUSH", "ALL", "TBG_ID", "Wells", "TBG_ID", "PROSPER.SIN.EQP.Down.Data[1].TID", "in", "Tubing inside diameter"),
    ("Y", "PUSH", "ALL", "TBG_ROUGH", "Wells", "TBG_ROUGH", "PROSPER.SIN.EQP.Down.Data[1].TIR", "in", "Tubing inside roughness"),
    ("Y", "PUSH", "ALL", "GEO_T0", "Wells", "WHT", "PROSPER.SIN.EQP.Geo.Data[0].Tmp", "degF", "Geothermal gradient: temperature at surface point"),
    ("Y", "PUSH", "ALL", "GEO_MD1", "Wells", "MD_PERF", "PROSPER.SIN.EQP.Geo.Data[1].Md", "ft", "Geothermal gradient: MD of bottom point"),
    ("Y", "PUSH", "ALL", "GEO_T1", "Wells", "TRES", "PROSPER.SIN.EQP.Geo.Data[1].Tmp", "degF", "Geothermal gradient: temperature at bottom point"),
    ("Y", "PULL", "ALL", "PRES", "Wells", "PRES", "PROSPER.SIN.IPR.Single.Pres", "psig", "Read back reservoir pressure"),
    ("Y", "PULL", "ALL", "TRES", "Wells", "TRES", "PROSPER.SIN.IPR.Single.Tres", "degF", "Read back reservoir temperature"),
    ("Y", "PULL", "WATER", "PI", "Calibration", "PI_PUSH", "PROSPER.SIN.IPR.Single.Pindex", "STB/d/psi", "Read back PI - same tag as the PUSH PI row"),
    ("Y", "PULL", "ALL", "DEV_TVD", "Wells", "TVD_PERF", "PROSPER.SIN.EQP.Devn.Data[1].Tvd", "ft", "Read back TVD"),
    ("Y", "PULL", "ALL", "TBG_ID", "Wells", "TBG_ID", "PROSPER.SIN.EQP.Down.Data[1].TID", "in", "Read back tubing ID"),
    ("N", "PUSH", "GAS", "PI", "Calibration", "PI_PUSH", "(paste gas IPR C / PI tag)", "", "Gas injector IPR coefficient - set the tag and Active = Y to calibrate AGI wells"),
]
MAPROW = {}


def required(row):
    """PUSH / RUN / RESULT rows must succeed (N for PI: PROSPER keeps its own PI when no II is available). PULL is diagnostic."""
    if row[1] == "PULL" or row[3] == "PI":
        return "N"
    return "Y"


for i, row in enumerate(maprows):
    r = 6 + i
    for j, v in enumerate(list(row) + [required(row)], 1):
        cell = put(pm, r, j, v, F_IN)
        if j == 7:
            cell.fill = FILL_ASSUME
    MAPROW.setdefault((row[1], row[2], row[3]), r)
for colno, lst in ((1, "Y,N"), (2, "PUSH,PULL,RESULT,RUN"), (3, "ALL,WATER,GAS"), (10, "Y,N")):
    d = DataValidation(type="list", formula1=f'"{lst}"')
    pm.add_data_validation(d)
    d.add(f"{CL(colno)}6:{CL(colno)}200")
pm.freeze_panes = "A6"
pm.cell(6 + len(maprows) + 1, 1, "Add rows freely (up to row 200). Indexed tags such as Data[1] address table rows (0-based) in PROSPER.").font = F_N

# ================================================================ Prosper_Results
pr = wb.create_sheet("Prosper_Results")
pr["A1"] = "PROSPER RESULTS  -  written by macros (one row per well; last run)"
pr["A1"].font = F_T
pr["A2"] = "Columns A-F, M, N and Q are read by Calibration via INDEX/MATCH. Do not move them."
pr["A2"].font = F_N
rh = [("WELL", "Well", 9), ("RUN_TIME", "Run time", 17), ("ACTION", "Last action", 16), ("PR_PI", "PROSPER PI (last run / matched)", 11),
      ("PR_RATE", "PROSPER rate at test IWHP", 12), ("PR_BHP", "PROSPER BHP (psig)", 11), ("ITER", "Iterations", 9),
      ("ERR", "Final rate error", 10), ("STATUS", "Status / message", 50),
      ("PI_FILE", "PI found in .Out when opened", 11), ("RESULT_TIME", "Time of rate / BHP results", 17),
      ("CAL_TIME", "Last converged calibration", 17), ("CAL_PI", "Calibrated PI", 11),
      ("CAL_SIG", "Input signature at calibration", 40), ("LAST_BACKUP", "Last backup before save", 50),
      ("CAL_MODEL", "Model identity at calibration (.Out file | file time | Prosper_Map fingerprint)", 50),
      ("CAL_CHECK", "Model check at the last macro start (OK / INVALID: why)", 45)]
for j, (k, h, w) in enumerate(rh, 1):
    hdr(pr, 3, j, h, w)
    c = pr.cell(4, j, k)
    c.font = Font(name=FONT, size=8, color="595959")
    c.fill = FILL_KEY
for i, w in enumerate(wells):
    r = 5 + i
    put(pr, r, 1, w, F_IN)
    for j in range(2, len(rh) + 1):
        put(pr, r, j, None, F_LINK)
    pr.cell(r, 2).number_format = "dd-mmm-yyyy hh:mm"
    pr.cell(r, 4).number_format = "0.000"
    pr.cell(r, 5).number_format = "#,##0.0"
    pr.cell(r, 6).number_format = "#,##0.0"
    pr.cell(r, 8).number_format = "0.00%"
    pr.cell(r, 10).number_format = "0.000"
    pr.cell(r, 11).number_format = "dd-mmm-yyyy hh:mm"
    pr.cell(r, 12).number_format = "dd-mmm-yyyy hh:mm"
    pr.cell(r, 13).number_format = "0.000"
pr.freeze_panes = "B5"

# ================================================================ Prosper_Readback
rb = wb.create_sheet("Prosper_Readback")
rb["A1"] = "PROSPER READBACK  -  PULL tags: value in PROSPER vs value in Excel"
rb["A1"].font = F_T
for j, (h, w) in enumerate([("Well", 9), ("Key", 12), ("OpenServer tag", 50), ("PROSPER value", 14), ("Excel value", 14),
                            ("Difference", 12), ("Read time", 17)], 1):
    hdr(rb, 3, j, h, w)

# ================================================================ Log
lg = wb.create_sheet("Log")
lg["A1"] = "LOG  -  OpenServer calls made by the macros"
lg["A1"].font = F_T
for j, (h, w) in enumerate([("Time", 18), ("Well", 9), ("Action", 14), ("Tag / command", 60), ("Value", 16), ("Status", 50)], 1):
    hdr(lg, 3, j, h, w)

wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved", OUT, "wells", len(wells), "days", NDAY, "blocks", BLOCK)

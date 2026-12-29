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
import re
import sys
from copy import copy
import datetime as dt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import cm_to_EMU
from openpyxl.chart import BarChart, ScatterChart, Reference, Series
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.axis import ChartLines
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties
from openpyxl.chart.error_bar import ErrorBars
from openpyxl.chart.legend import LegendEntry
from openpyxl.chart.data_source import NumDataSource, NumRef, StrRef
from openpyxl.chart.series import SeriesLabel

SRC, OUT = sys.argv[1], sys.argv[2]

# ---------------------------------------------------------------- design system
# Colour meaning is unchanged (blue = input, dark = formula, green = link, yellow = ASSUMED);
# the look is modern: navy title bands, light tables with hairline rows, input cells drawn as
# fields, status chips by conditional formatting, no gridlines, coloured tabs.
FONT = "Arial"
INK, MUTED, NAVY, NAVY2, LINE = "1F2937", "6B7280", "17375E", "2E5A8C", "E3E8EF"
BLUE_IN, GREEN_LINK = "1D4ED8", "0F7B3F"


def fill(hex_):
    return PatternFill("solid", fgColor=hex_)


F_IN = Font(name=FONT, size=10, color=BLUE_IN)
F_LINK = Font(name=FONT, size=10, color=GREEN_LINK)
F_CALC = Font(name=FONT, size=10, color=INK)
F_B = Font(name=FONT, size=10, bold=True, color=INK)
F_H = Font(name=FONT, size=9, bold=True, color=NAVY)               # table header (light)
F_HD = Font(name=FONT, size=10, bold=True, color="FFFFFF")          # dark header (well names)
F_T = Font(name=FONT, size=16, bold=True, color="FFFFFF")           # title on the navy band
F_BAND = Font(name=FONT, size=9, bold=True, color="C9D7EA")         # small text on the band
F_N = Font(name=FONT, size=9, color=MUTED)                          # notes
F_SEC = Font(name=FONT, size=11, bold=True, color=NAVY)             # section heading
F_KEY = Font(name="Consolas", size=8, color="8A94A6")               # field-key rows
F_LBL = Font(name=FONT, size=8, bold=True, color="94A3B8")          # group labels
FILL_BAND = fill(NAVY)
FILL_H = fill("E8EEF6")
FILL_HD = fill(NAVY2)
FILL_ASSUME = fill("FFF2B8")
FILL_IN = fill("F2F6FD")
FILL_KEY = fill("F5F7FA")
FILL_OUT = fill("EEF8F1")
FILL_CARD = fill("F5F8FC")
HAIR = Side(style="thin", color=LINE)
ROWLINE = Border(bottom=HAIR)
_F = Side(style="thin", color="C3D0EA")
FIELD = Border(left=_F, right=_F, top=_F, bottom=_F)                 # input cell drawn as a field
_A = Side(style="thin", color="E2BD4F")
ASSUME_BOX = Border(left=_A, right=_A, top=_A, bottom=_A)
HDR_LINE = Border(bottom=Side(style="medium", color=NAVY))
BOX = ROWLINE                                                         # (old name, kept for callers)
NOB = Border()
# status chips (fill, text) - used by conditional formatting, always with a text label
GOOD, WARN, SERIOUS, BAD, NEUTRAL = ("E3F4E8", "146C2E"), ("FEF3D6", "8A5A00"), ("FDE6D8", "9A3B12"), ("FCE3E3", "B42318"), (None, "94A3B8")
TAB = {"README": NAVY, "Control": "2563EB", "Wells": "2563EB", "Prosper_Map": "2563EB", "Daily_Monitor": "0F766E",
       "Calibration": "0F766E", "Sensitivity": "7C3AED", "Plot": "7C3AED",
       "Well_Summary": "7C3AED", "Comparison": "7C3AED", "What_If": "7C3AED", "Date_Check": "7C3AED", "SRIT_Analysis": "7C3AED", "SRIT_Trend": "7C3AED", "Operating_Limits": "7C3AED", "Stimulation": "7C3AED", "Early_Warning": "7C3AED", "Friction_Match": "7C3AED", "Acid_Gas_EOS": "7C3AED", "AG_SRIT": "7C3AED", "AG_SRIT_Data": "2563EB", "AG_Calc": "64748B", "SRIT_Data": "2563EB", "Calibration_History": "64748B", "Prosper_Results": "64748B",
       "Prosper_Readback": "64748B", "Log": "64748B"}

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


def hdr(ws, r, c, text, width=None, dark=False):
    """Table header: light fill, navy text, navy rule underneath (dark=True: navy fill, white text)."""
    cell = ws.cell(r, c, text)
    cell.font = F_HD if dark else F_H
    cell.fill = FILL_HD if dark else FILL_H
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = NOB if dark else HDR_LINE
    if width:
        ws.column_dimensions[CL(c)].width = width
    return cell


def put(ws, r, c, v, font=F_CALC, fmt=None, fill=None, comment=None, border=None):
    """Cell with a hairline row rule; input / assumed fills get a field outline."""
    cell = ws.cell(r, c, v)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if comment:
        cell.comment = Comment(comment, "Model")
    if border is not None:
        cell.border = border
    elif fill is FILL_IN:
        cell.border = FIELD
    elif fill is FILL_ASSUME:
        cell.border = ASSUME_BOX
    else:
        cell.border = ROWLINE
    return cell


def array(ws, r, c, f):
    """Formula that must run over whole ranges (Ctrl+Shift+Enter in older Excel)."""
    a1 = f"{CL(c)}{r}"
    ws[a1].value = ArrayFormula(a1, f)
    return ws[a1]


def band(ws, title, ncols, row=1, right=None):
    """Navy title band across the top of a sheet (right = small text at the right end)."""
    for c in range(1, ncols + 1):
        ws.cell(row, c).fill = FILL_BAND
    t = ws.cell(row, 1, title)
    t.font = F_T
    t.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[row].height = 34
    if right:
        x = ws.cell(row, ncols, right)
        x.font = F_BAND
        x.alignment = Alignment(horizontal="right", vertical="center")


def note(ws, ref, text):
    ws[ref] = text
    ws[ref].font = F_N
    ws[ref].alignment = Alignment(vertical="center", indent=1) if ref[0] == "A" else Alignment(horizontal="left", vertical="center", indent=1)


def chip(ws, rng, value, style, op="equal"):
    """Status colour for cells equal to value (conditional formatting, the text stays the label)."""
    f, t = style
    ws.conditional_formatting.add(rng, CellIsRule(operator=op, formula=[f'"{value}"'], fill=fill(f) if f else None,
                                                   font=Font(name=FONT, color=t, bold=f is not None)))


def chip_if(ws, rng, formula, style):
    f, t = style
    ws.conditional_formatting.add(rng, FormulaRule(formula=[formula], fill=fill(f) if f else None,
                                                   font=Font(name=FONT, color=t, bold=f is not None)))


def zebra(ws, rng):
    ws.conditional_formatting.add(rng, FormulaRule(formula=["MOD(ROW(),2)=0"], fill=fill("F7F9FC")))


def finish(ws, zoom=None):
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = TAB.get(ws.title, NAVY)
    if zoom:
        ws.sheet_view.zoomScale = zoom


def chart_style(c):
    """Quiet frame and gridlines: light border, horizontal gridlines only, legend underneath."""
    c.graphical_properties = GraphicalProperties(ln=LineProperties(solidFill="D9DEE7"))
    c.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill="EDF0F5")))
    c.x_axis.majorGridlines = None
    for ax in (c.x_axis, c.y_axis):
        ax.spPr = GraphicalProperties(ln=LineProperties(solidFill="B8C1CE"))
    c.legend.position = "b"


# ================================================================ README
rd = wb.active
rd.title = "README"
readme = [
    ("PURPOSE", F_B),
    ("Excel holds the well model inputs and the injection status data. A VBA module (RLIC_Prosper_Link.bas) pushes the inputs to", None),
    ("PROSPER via Petex OpenServer, runs the System calculation, calibrates PI to measured injection, and pulls results back.", None),
    ("A native Excel model runs in parallel as an independent cross-check: water wells = hydrostatic head + Darcy-Weisbach friction + linear injectivity,", None),
    ("CO2 wells = equation of state with an energy balance.", None),
    ("", None),
    ("COLOUR CODE", F_B),
    ("Blue text = hard-coded input or imported data.  Black = formula.  Green = link from another sheet.", None),
    ("Yellow fill = ASSUMED placeholder value. No completion / reservoir data was supplied: replace every yellow cell with real well data.", None),
    ("Grey key row (row 5 on Wells and Calibration, row 4 on Prosper_Results) = field keys used by Prosper_Map and the macros. Do not rename keys.", None),
    ("", None),
    ("SHEETS", F_B),
    ("Control          Run settings: PROSPER file folder, templates, backup folder, calc command, calibration tags, tolerance, selected well.", None),
    ("Wells            One row per well: PROSPER file, run flag, APPROVED flag, reservoir, completion, fluid, calibration window.", None),
    ("SRIT_Data        Step-rate tests: one row per approved step. Paste into columns A to J.", None),
    ("AG_SRIT_Data     Step-rate tests of the CO2 wells, with the wellhead temperature of every step. Paste into columns A to H.", None),
    ("Daily_Monitor    Daily Rate, IWHP and choke per well (from RLIC_status_3y) with day status, pressure evidence, QC flag, native Pwf,", None),
    ("                 model rate, actual/model ratio and Hall plot.", None),
    ("Calibration      Test point per well (average of QC = OK days in the calibration window), native VLP, calibrated injectivity index,", None),
    ("                 theoretical II and implied skin, and comparison with PROSPER results. PI_STATE says whether the last", None),
    ("                 PROSPER calibration still matches the current inputs (CURRENT) or not (OUTDATED / NOT CALIBRATED).", None),
    ("Well_Summary     Every well on one page: test point, share of injection, uptime, day counts, PROSPER status, totals by system.", None),
    ("Comparison       Period A against period B (with the cause of the rate change), year by year, and model against measurement.", None),
    ("What_If          Rate of every water injector at each IWHP, gain from extra pressure, and how far II moves when an input is wrong.", None),
    ("SRIT_Analysis    II and reservoir pressure from each step-rate test, fracture opening, change since the test before, and what to do.", None),
    ("SRIT_Trend       II and reservoir pressure of every step-rate test over the years: selected well, trend by well and one chart per well.", None),
    ("Operating_Limits Highest rate and IWHP each well may use: fracture pressure, maximum IWHP, velocity. Type your limits here first.", None),
    ("Stimulation      Wells ranked by what a job adds within those limits, after what more pressure adds without a job.", None),
    ("Acid_Gas_EOS     CO2 wells: BHP and II from an equation of state, rate at each IWHP, effect of wellhead temperature and composition, phase check.", None),
    ("AG_SRIT          Step-rate tests of the CO2 wells: II, reservoir pressure and whether the test can be trusted.", None),
    ("Early_Warning    30-day injectivity of each well against its own history: ALARM and WATCH before the rate drops, slow declines, months until the limit.", None),
    ("Friction_Match   Calculated tubing friction against downhole gauges: the roughness that fits both the native model and PROSPER.", None),
    ("Date_Check       PROSPER against measured and native rate at up to six other dates, with the calibrated PI held fixed.", None),
    ("Sensitivity      Native VLP (several IWHP) vs IPR curves for the selected water injector, plus PROSPER operating points.", None),
    ("Plot             Actual vs model rate, injectivity ratio and Hall plot for the selected water injector.", None),
    ("Prosper_Map      Excel field <-> OpenServer tag. PUSH = Excel->PROSPER, PULL = PROSPER->Excel (Prosper_Readback), RESULT = after calc.", None),
    ("                 Column J Required = Y: if that row fails, the well stops (no calc, no save). N = failure is only a warning.", None),
    ("Prosper_Results  Written by macros: PROSPER rate / BHP at test IWHP, matched PI, iterations, status, PI found in the file,", None),
    ("                 result time, calibration time / PI / input signature and the last backup made before a save.", None),
    ("Calibration_History  One row for every calibration the macros start, and what changed since the previous one. Never overwritten.", None),
    ("Prosper_Readback Written by 'Pull inputs': PROSPER value vs Excel value for every input, and a match check per well (from column I).", None),
    ("AG_Calc          Working sheet of the CO2 wells (nothing to type).", None),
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
    ("5. Run 'Pull inputs' and read the input check on Prosper_Readback: it shows what a push would change in each .Out file.", None),
    ("   Replace the yellow placeholders on Wells with real data, then set Wells!APPROVED = Y for that well. Only APPROVED wells are", None),
    ("   pushed to PROSPER or saved. Wells with APPROVED = N run on the inputs already in their .Out file (status says so).", None),
    ("6. Start PROSPER, then run: Push inputs > Run at test IWHP > Calibrate PI (or 'Push + calibrate' in one pass).", None),
    ("   Control!C10 = Y (default N) saves the .Out after Push / Calibrate, only when every required input was pushed, the well is", None),
    ("   APPROVED and a timestamped backup copy was made first (Control!C26 backup folder). Control!C21 = Y re-pushes the Excel", None),
    ("   inputs of APPROVED wells every time a file is opened; a required input that fails stops that well.", None),
    ("   The PI pushed is Calibration!PI_PUSH: the last converged PROSPER PI while PI_STATE = CURRENT, otherwise the native calibrated II.", None),
    ("   After calibrating, run 'PROSPER at other dates' and read Date_Check: it tests the calibrated PI away from its own test point.", None),
    ("   Before raising IWHP or planning a job, type your limits on Operating_Limits, run 'Limits in PROSPER', then read Stimulation.", None),
    ("   After every monthly import, read Early_Warning. After a step-rate test with a downhole gauge, read Friction_Match and run 'Friction in PROSPER'.", None),
    ("7. 'Import status data' merges a status workbook and extends Daily_Monitor / Plot automatically when it holds newer dates", None),
    ("   (never past today; future-dated rows are reported and ignored).", None),
    ("   'Extend date range to today' adds empty days up to today. Dates before the first Daily_Monitor date are ignored and reported.", None),
    ("", None),
    ("NATIVE MODEL EQUATIONS (oilfield units)", F_B),
    ("rho_w [lb/ft3] = (62.368 + 0.438603 S + 0.00160074 S^2) * fT * fP (S = wt% solids, McCain, at 60 degF).  Ph = rho_w/144 * TVD.", None),
    ("fT = 1 - (T-60)*(0.000114 + 0.0000032 S + 0.000001 (T-60)), T = injection temperature;  fP = 1 + 0.000003 * mean tubing pressure.", None),
    ("One viscosity (Wells!MU_W) is used for the tubing and for the theoretical II: enter the value at the injection temperature.", None),
    ("v = q*5.615/86400 / (pi/4 * (ID/12)^2);  Re = 1488 rho v (ID/12) / mu;  f = 0.25 / log10(e/3.7ID + 5.74/Re^0.9)^2 (Swamee-Jain).", None),
    ("dPf = FM * f * (L/D) * rho v^2 / (2*32.174) / 144.   Injector: Pwf = IWHP + Ph - dPf.", None),
    ("Injectivity: q = II * (Pwf - Pres).  Calibrated II = q_test / (Pwf_test - Pres).", None),
    ("Rate at a given IWHP: q = 2 A / (1/II + sqrt(1/II^2 + 4 k A)), A = IWHP + Ph - Pres, k = dPf/q^2 at the test rate;", None),
    ("  then three times more with k at the last rate. The same equation is used on every sheet.", None),
    ("Theoretical II = k h / (141.2 Bw mu (ln(re/rw) - 0.75 + S)).  Implied skin solves the same equation for S using calibrated II.", None),
    ("Hall plot: cumulative sum of (Pwf - Pres) * 1 day versus cumulative injected volume; slope increase = loss of injectivity.", None),
    ("CO2 wells: Peng-Robinson equation of state with volume correction, wellhead to mid-perf with an energy balance: see Acid_Gas_EOS.", None),
    ("", None),
    ("QC RULES (Daily_Monitor)", F_B),
    ("Day status (RLIC rules, thresholds on Control!C27:C28): NO DATA = no rate, IWHP or choke; MISSING RATE; SHUT-IN = rate <= 0;", None),
    ("  ACTIVE = rate > 0 and choke > 5 %; INACTIVE (CHOKE) = rate > 0, choke <= 5 % or missing, IWHP <= 250 psig;", None),
    ("  CHECK CHOKE = rate > 0, choke <= 5 % or missing, IWHP > 250 psig (excluded until the choke is checked).", None),
    ("Pressure (active days only): VALID = IWHP > 0; REJECTED = IWHP <= 0; MISSING = no IWHP. The rate of an active day stays valid evidence.", None),
    ("QC (final): the day status when not ACTIVE; PRESSURE REJECTED / PRESSURE MISSING; RATE OUTLIER = |rate/median - 1| > Control!C16;", None),
    ("  WHP OUTLIER = |IWHP - median| > Control!C17; otherwise OK. Median = VALID days within 30 days before and after (Control!C29),", None),
    ("  so a long shut-in or a lasting change of rate does not turn good days into outliers. Slow losses are watched by Early_Warning.", None),
    ("Calibration eligibility = QC OK. PROSPER simulation eligibility = Day status ACTIVE and Pressure VALID.", None),
    ("Import: Control!C30 = IWHP unit of the file, C31 = REPLACE ALL (first real import) or UPDATE. Text, errors and negative rates become blanks.", None),
    ("For a well and date repeated in the file a value beats a blank, and of two different values the later row is kept and logged.", None),
    ("Every row that is not imported is counted in the Log with the reason. Other well names: type them on Wells column A first.", None),
    ("Only QC = OK days are used for calibration, model ratio, cumulative injection and Hall plot.  Gas wells use the same day rules.", None),
    ("", None),
    (f"Status data: RLIC_status_3y (DUMMY synthetic), {D0:%d-%b-%Y} to {D1:%d-%b-%Y}, {len(wells)} wells "
     f"({len(water_wells)} water injectors, {len(gas_wells)} acid-gas injectors).", None),
]
# Cover page: navy band, version line, then sections (B = label / sheet link, C = text).
band(rd, "RLIC Injector Well Model  ·  Excel ↔ PROSPER (OpenServer)", 4, right="V9   ")
rd.row_dimensions[2].height = 22
note(rd, "B2", "Start here: colour code, list of sheets (click a name to go there), set-up steps, equations and data rules.")
rd.column_dimensions["A"].width = 3
rd.column_dimensions["B"].width = 22
rd.column_dimensions["C"].width = 140
rd.column_dimensions["D"].width = 3
legend = [  # sample text, font, fill, border, meaning
    ("1,900", F_IN, FILL_IN, FIELD, "Input or imported data (blue text in a field). Type here."),
    ("1,900", F_IN, FILL_ASSUME, ASSUME_BOX, "ASSUMED placeholder (yellow). No completion / reservoir data was supplied: replace every yellow cell with real well data."),
    ("2,215.7", F_CALC, None, ROWLINE, "Formula (dark text). Do not overwrite."),
    ("XX-1", F_LINK, None, ROWLINE, "Link from another sheet (green text)."),
    ("TEST_RATE", F_KEY, FILL_KEY, ROWLINE, "Grey key row (row 5 on Wells and Calibration, row 4 on Prosper_Results) = field keys used by Prosper_Map and the macros. Do not rename keys."),
]
r = 4
section = None
for t, f in readme:
    if f is F_B:                                   # section heading
        section = t
        r += 1 if r > 4 else 0
        c = rd.cell(r, 2, t)
        c.font = F_SEC
        for cc in (2, 3):
            rd.cell(r, cc).border = Border(bottom=Side(style="thin", color="C9D3E1"))
        rd.row_dimensions[r].height = 22
        r += 1
        if t == "COLOUR CODE":
            for sample, fnt, fil, brd, meaning in legend:
                c = put(rd, r, 2, sample, fnt, fill=fil, border=brd)
                c.alignment = Alignment(horizontal="center")
                put(rd, r, 3, meaning, F_CALC, border=NOB).alignment = Alignment(horizontal="left", indent=1)
                r += 1
            c = rd.cell(r, 2, "OK")
            c.fill, c.font, c.alignment = fill(GOOD[0]), Font(name=FONT, bold=True, color=GOOD[1]), Alignment(horizontal="center")
            put(rd, r, 3, "Status colours: green = OK / complete, amber = warning / outdated, orange = check, red = error / rejected, grey = not active. The text says the status too.", F_CALC, border=NOB).alignment = Alignment(horizontal="left", indent=1)
            r += 1
        continue
    if section == "COLOUR CODE":
        continue                                   # replaced by the legend above
    if not t:
        continue
    if section == "SHEETS":
        name, _, desc = t.partition(" ")
        if t.startswith(" "):
            put(rd, r, 3, t.strip(), F_CALC, border=NOB)
        else:
            c = put(rd, r, 2, name, Font(name=FONT, size=10, bold=True, color="1D4ED8", underline="single"), border=NOB)
            c.hyperlink = f"#'{name}'!A1"
            put(rd, r, 3, desc.strip(), F_CALC, border=NOB)
        r += 1
        continue
    c = rd.cell(r, 2, t.strip())
    c.font = F_CALC
    if t.startswith(" "):
        c.alignment = Alignment(indent=2)
    r += 1
rd.freeze_panes = "A3"
finish(rd)

# ================================================================ Control
ct = wb.create_sheet("Control")
ct.column_dimensions["A"].width = 14
ct.column_dimensions["B"].width = 56
ct.column_dimensions["C"].width = 46
ct.column_dimensions["D"].width = 104
ct.column_dimensions["E"].width = 3
band(ct, "Control  ·  run settings for the PROSPER link", 12)
note(ct, "B2", "Blue fields are settings. Yellow fields are ASSUMED paths: replace them with your folders. "
               "Rows and column C are read by the macros: do not move them.")
for c, t in ((2, "Setting"), (3, "Value"), (4, "Note")):
    hdr(ct, 4, c, t)
    ct.cell(4, c).alignment = Alignment(horizontal="left", vertical="center", indent=1)
ct.row_dimensions[4].height = 22
controls = [
    # row, name, value, note, assumed
    (5, "PROSPER file folder", r"C:\PROSPER\RLIC", "Folder with one .Out per well (Wells!PROSPER file).", True),
    (6, "Template .Out for WATER injectors (optional)", r"C:\PROSPER\RLIC\TEMPLATE_WATER_INJ.Out", "Copied by 'Create files from template' for missing water injector files only.", True),
    (7, "Open file command", 'PROSPER.OPENFILE("{file}")', "{file} is replaced by the full path.", False),
    (8, "Save file command", 'PROSPER.SAVEFILE("{file}")', "", False),
    (9, "System calculation command", "PROSPER.ANL.SYS.CALC", "", False),
    (10, "Save PROSPER file after Push / Calibrate (Y/N)", "N", "N (default) = PROSPER memory only. Y = save the .Out (APPROVED well, all inputs pushed, backup first).", False),
    (11, "Calibration target field (Calibration key)", "TEST_RATE", "Measured rate the PI is tuned to.", False),
    (12, "Calibration knob field (Prosper_Map key)", "PI", "PI tag is varied (secant method).", False),
    (13, "Calibration result field (Prosper_Map key)", "RATE", "Calculated injection rate tag read after each run.", False),
    (14, "Calibration tolerance (fraction of rate)", 0.002, "Stop when |q_PROSPER / q_test - 1| < tolerance.", False),
    (15, "Calibration max iterations", 15, "", False),
    (16, "QC rate tolerance (fraction of median)", 0.25, "Rate further than this from the median of the valid days around it (C29) = RATE OUTLIER.", False),
    (17, "QC IWHP tolerance (psi from median)", 60, "IWHP further than this from the median of the valid days around it (C29) = WHP OUTLIER.", False),
    (18, "Selected water injector (Plot / Sensitivity)", "=Wells!$B$6", "Drop-down.", False),
    (19, "PROSPER command timeout (s)", 300, "Max wait for OPENFILE / CALC when run asynchronously. Sensitivity IWHP cases: Sensitivity!J2:N2.", False),
    (20, "Overwrite Wells inputs on Pull (Y/N)", "N", "N = Pull writes to Prosper_Readback only (recommended).", False),
    (21, "Push inputs whenever a file is opened (Y/N)", "Y", "Y = re-push APPROVED Excel inputs each time a .Out is opened. A failed required input stops the well.", False),
    (25, "Template .Out for GAS injectors (optional)", r"C:\PROSPER\RLIC\TEMPLATE_GAS_INJ.Out", "Copied for missing gas injector files only. Blank = gas wells are skipped.", True),
    (26, "Backup folder (copy of the .Out before each save)", r"C:\PROSPER\RLIC\Backup", "Blank = <PROSPER file folder>\\Backup. A save is cancelled if the backup copy fails.", True),
    (27, "Choke above which a day with rate > 0 is ACTIVE (%)", 5, "RLIC rule: rate > 0 and choke > this value = active injection day.", False),
    (28, "IWHP limit for a closed / missing choke (psig)", 250, "Choke <= C27 or missing: IWHP <= this = INACTIVE (CHOKE), above = CHECK CHOKE. Both excluded.", False),
    (29, "QC compares each day with the valid days within +/- (days)", 30, "Shut-in days do not count. Minimum 7. 5000 = compare with the whole history (a lasting change of rate then becomes an outlier).", False),
    (30, "IWHP unit in the status file (psig / psia)", "psig", "CONFIRM. psia is converted to psig at the import. A wrong choice moves BHP by 14.7 psi and II by about 5 %.", True),
    (31, "Next import (REPLACE ALL / UPDATE)", "REPLACE ALL", "REPLACE ALL first removes all days (the delivered ones are EXAMPLE data). The macro then sets UPDATE: only days in the file change.", False),
    (32, "IWHP unit used by the last import (written by the macro)", None, "Empty = example data. If it differs from C30 the next UPDATE is refused, so psig and psia days cannot be mixed.", False),
]
GROUPS = {5: "FILES", 7: "COMMANDS", 10: "SAFETY", 11: "CALIBRATION", 16: "QC", 18: "RUN", 20: "SAFETY",
          25: "FILES", 26: "SAFETY", 27: "DAY RULES", 29: "QC", 30: "IMPORT"}
for r, n, v, nt, assumed in controls:
    put(ct, r, 2, n, F_CALC).alignment = Alignment(vertical="center", indent=1)
    put(ct, r, 3, v, F_IN, fill=FILL_ASSUME if assumed else FILL_IN).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    put(ct, r, 4, nt, F_N).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ct.row_dimensions[r].height = 20
    if r in GROUPS:
        g = ct.cell(r, 1, GROUPS[r])
        g.font = F_LBL
        g.alignment = Alignment(vertical="center", indent=1)
ct["C14"].number_format = "0.0%"
ct["C16"].number_format = "0%"
dv = DataValidation(type="list", formula1=f"=Wells!$B$6:$B${5 + len(water_wells)}", allow_blank=False)
ct.add_data_validation(dv)
dv.add("C18")
ct["B24"] = "More settings"
ct["B24"].font = F_SEC
ct["B24"].alignment = Alignment(vertical="bottom", indent=1)
ct.row_dimensions[24].height = 26
for c in ("C10", "C20", "C21"):
    dvy = DataValidation(type="list", formula1='"Y,N"')
    ct.add_data_validation(dvy)
    dvy.add(c)
for c, lst in (("C30", "psig,psia"), ("C31", "REPLACE ALL,UPDATE")):
    dvi = DataValidation(type="list", formula1=f'"{lst}"', allow_blank=False)
    ct.add_data_validation(dvi)
    dvi.add(c)
ct["C32"].fill, ct["C32"].font = FILL_CARD, F_LINK
note(ct, "B22", "Action buttons (macro InstallButtons) appear from cell F4: run them top to bottom.")
ct["B23"] = "Last macro status"
ct["B23"].font = F_B
ct["B23"].alignment = Alignment(vertical="center", indent=1)
ct.merge_cells("C23:D23")
ct["C23"] = "(not run)"
ct["C23"].font = Font(name=FONT, size=10, bold=True, color=INK)
ct["C23"].fill = FILL_CARD
ct["C23"].alignment = Alignment(vertical="center", indent=1)
ct.row_dimensions[23].height = 28
chip_if(ct, "C23", 'ISNUMBER(SEARCH("ABORTED",C23))', BAD)
chip_if(ct, "C23", 'ISNUMBER(SEARCH("no errors",C23))', GOOD)
chip_if(ct, "C23", 'ISNUMBER(SEARCH("error(s)",C23))', WARN)
ct["F3"] = "Actions"
ct["F3"].font = F_SEC
ct.row_dimensions[3].height = 22
finish(ct)

# ================================================================ Wells
we = wb.create_sheet("Wells")
band(we, "Wells  ·  model inputs, one row per well", 31)
we["A2"] = ("Yellow = ASSUMED placeholder (no completion / reservoir data supplied) - replace with real data, then set APPROVED = Y. "
            "Only APPROVED wells are pushed to / saved in PROSPER. Row 5 = field keys used by Prosper_Map and macros.")
we["A2"].font = F_N
we["A2"].alignment = Alignment(vertical="center", indent=1)
# key, header, width, fmt
wcols = [
    ("NO", "#", 4, "0"),
    ("WELL", "Well", 9, None),
    ("SYSTEM", "System / status sheet", 12, None),
    ("TYPE", "Well type", 17, None),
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
    ("TBG_ROUGH", "Tubing roughness (in)", 11, "0.0000"),
    ("FRIC_MULT", "Friction multiplier (native)", 9, "0.00"),
    ("SAL_PPM", "Water salinity (ppm)", 9, "#,##0"),
    ("MU_W", "Water viscosity (cP)", 8, "0.00"),
    ("BW", "Bw (rb/stb)", 7, "0.000"),
    ("PERM", "Permeability k (mD)", 11, "#,##0"),
    ("HEIGHT", "Net height h (ft)", 8, "#,##0"),
    ("RE", "Drainage radius re (ft)", 9, "#,##0"),
    ("RW", "Wellbore radius rw (ft)", 8, "0.000"),
    ("GAS_SG", "Gas gravity (AGI)", 8, "0.000"),
    ("H2S", "H2S (mol%)", 7, "0.0"),
    ("CO2", "CO2 (mol%)", 7, "0.0"),
    ("CAL_START", "Calibration window start", 13, "dd-mmm-yyyy"),
    ("CAL_END", "Calibration window end", 13, "dd-mmm-yyyy"),
    ("NOTES", "Notes", 40, None),
    ("MISSING", "Missing or impossible inputs", 44, None),
]
WK = {k: i + 1 for i, (k, *_r) in enumerate(wcols)}
for i, (k, h, w, f) in enumerate(wcols, 1):
    hdr(we, 4, i, h, w)
    c = we.cell(5, i, k)
    c.font = F_KEY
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
        "PRES": 1900, "TRES": 180 if gas else 150, "WHT": 100 if gas else 95,
        "WC": 0 if gas else 100,
        "MD_PERF": (7200 if gas else 4000) + (600 if w.endswith(("A", "B")) else 0),
        "TVD_PERF": 6500 if gas else 4000,
        "TBG_MD": ((7200 if gas else 4000) + (600 if w.endswith(("A", "B")) else 0)) - 100,
        "TBG_ID": 2.992 if gas else 3.958, "TBG_ROUGH": 0.0006, "FRIC_MULT": 1.0,
        "SAL_PPM": 35000, "MU_W": 0.55, "BW": 1.01,
        "PERM": 250, "HEIGHT": 80, "RE": 1500, "RW": 0.354,
        "GAS_SG": 1.35 if gas else None, "H2S": 30.0 if gas else None, "CO2": 60.0 if gas else None,
        "CAL_START": cal_start, "CAL_END": cal_end,
        "NOTES": "ASSUMED placeholders: replace them." if not gas
        else "ASSUMED placeholders; rate in MMscf/d.",
    }
    w_ = lambda k: f"{CL(WK[k])}{r}"
    lack = [(f'N({w_(k)})>0', t) for k, t in ([("PRES", "Pres"), ("TRES", "reservoir temp"), ("WHT", "injection temp"), ("MD_PERF", "MD"), ("TVD_PERF", "TVD"), ("TBG_MD", "tubing MD"), ("TBG_ID", "tubing ID")]
            + ([("GAS_SG", "gas gravity")] if gas else [("MU_W", "viscosity"), ("BW", "Bw"), ("PERM", "k"), ("HEIGHT", "h"), ("RE", "re"), ("RW", "rw")])
            + [("CAL_START", "window start"), ("CAL_END", "window end")])]
    lack += [(f'AND(ISNUMBER({w_(k)}),N({w_(k)})>=0)', t) for k, t in ([("TBG_ROUGH", "roughness"), ("FRIC_MULT", "friction multiplier")]
             + ([("H2S", "H2S"), ("CO2", "CO2")] if gas else [("SAL_PPM", "salinity"), ("WC", "water cut")]))]
    lack += [(f'OR(N({w_("MD_PERF")})=0,N({w_("MD_PERF")})>=N({w_("TVD_PERF")}))', "MD smaller than TVD"), (f'N({w_("CAL_END")})>=N({w_("CAL_START")})', "window end before start")]
    vals["MISSING"] = '=MID(' + "&".join(f'IF({c_},"",", {t}")' for c_, t in lack) + ',3,300)'
    for k, col in WK.items():
        v = vals.get(k)
        f = wcols[col - 1][3]
        assumed = k in {"PRES", "TRES", "WHT", "MD_PERF", "TVD_PERF", "TBG_MD", "TBG_ID", "TBG_ROUGH",
                        "SAL_PPM", "MU_W", "BW", "PERM", "HEIGHT", "RE", "RW", "GAS_SG", "H2S", "CO2"}
        if gas and k in {"SAL_PPM", "MU_W", "BW", "WC"}:
            assumed = False
        cell = put(we, r, col, v, F_CALC if k == "MISSING" else F_IN, f, FILL_ASSUME if (assumed and v is not None) else None)
for k in ("RUN", "APPROVED"):
    dvr = DataValidation(type="list", formula1='"Y,N"')
    we.add_data_validation(dvr)
    dvr.add(f"{CL(WK[k])}6:{CL(WK[k])}{5 + len(wells)}")
we.freeze_panes = "C6"
for r in range(6, 6 + len(wells)):
    we.row_dimensions[r].height = 18
we.row_dimensions[5].height = 14
_ap, _rn = CL(WK["APPROVED"]), CL(WK["RUN"])
chip(we, f"{_ap}6:{_ap}{5 + len(wells)}", "Y", GOOD)
chip(we, f"{_ap}6:{_ap}{5 + len(wells)}", "N", WARN)
chip(we, f"{_rn}6:{_rn}{5 + len(wells)}", "N", NEUTRAL)
_ms = CL(WK["MISSING"])
chip_if(we, f"{_ms}6:{_ms}{5 + len(wells)}", f"LEN({_ms}6)>0", BAD)
for col in (_ap, _rn, CL(WK["NO"])):
    for r in range(6, 6 + len(wells)):
        we[f"{col}{r}"].alignment = Alignment(horizontal="center")
finish(we)
we.cell(7 + len(wells), 1, "Placeholder basis: water injectors 4-1/2in tubing (ID 3.958in) to ~4,000 ft TVD, Pres 1,900 psig, "
        "35,000 ppm water; deviated sidetracks (A/B) +600 ft MD. CO2 wells: 3-1/2in tubing, 6,500 ft TVD, Pres 1,900 psig. "
        "Chosen only so the synthetic status data gives physically plausible injectivity; they are not RLIC data.").font = F_N
LASTW = 5 + len(wells)


def wref(key, row):
    return f"Wells!${CL(WK[key])}${row}"


# ================================================================ Daily_Monitor (raw blocks)
dm = wb.create_sheet("Daily_Monitor")
DM_TITLE = "Daily monitor  ·  status data (blue = imported), RLIC day rules, QC and native model per day"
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
hdr(dm, 3, 1, "Well ▸", dark=True)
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
    hdr(dm, 3, col, f"=Wells!$B${6 + wells.index(w)}", dark=True)       # follows a renamed well
    for c_ in range(col + 1, col + len(cols)):
        dm.cell(3, c_).fill = FILL_HD
    for j, h in enumerate(cols):
        hdr(dm, 4, col + j, h, {"Choke": 7, "Day status": 15, "Pressure": 10, "QC": 15}.get(h, 10))
    col += len(cols)
dm.row_dimensions[4].height = 44
dm.row_dimensions[3].height = 20
dm.freeze_panes = "B5"
DM_LASTC = col - 1
band(dm, DM_TITLE, DM_LASTC)
dm["A2"].alignment = Alignment(vertical="center", indent=1)

# ================================================================ Calibration
ca = wb.create_sheet("Calibration")
band(ca, "Calibration  ·  test point, native injector model and calibrated injectivity index", 31)
ca["A2"] = ("Test point = average of QC = OK days inside the well's calibration window (Wells sheet). "
            "Green = link from Wells / Prosper_Results. Native columns apply to water injectors only. Empty results: see the last column of Wells for missing inputs.")
ca["A2"].font = F_N
ccols = [
    ("WELL", "Well", 9, None),
    ("TYPE", "Type", 17, None),
    ("MED_RATE", "Median rate (valid days)", 10, "#,##0.0"),
    ("MED_WHP", "Median IWHP (valid days)", 9, "#,##0.0"),
    ("N_OK", "OK days in window", 8, "0"),
    ("TEST_RATE", "Test rate q_test", 10, "#,##0.0"),
    ("TEST_WHP", "Test IWHP (psig)", 9, "#,##0.0"),
    ("TEST_WHT", "Test inj. temp (degF)", 9, "0"),
    ("PRES", "Pres (psig)", 9, "#,##0"),
    ("RHO", "Water density (lb/ft3)", 9, "0.00"),
    ("PH", "Hydrostatic head (psi)", 11, "#,##0.0"),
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
    c.font = F_KEY
    c.fill = FILL_KEY
    c.alignment = Alignment(horizontal="center")
ca.row_dimensions[4].height = 58
ca.freeze_panes = "B6"
CROW = {}
# Inputs that define the PROSPER model a calibrated PI belongs to (plus the test point).
SIG_KEYS = ["PRES", "TRES", "WHT", "WC", "MD_PERF", "TVD_PERF", "TBG_MD", "TBG_ID", "TBG_ROUGH", "SAL_PPM",
            "GAS_SG", "H2S", "CO2", "CAL_START", "CAL_END"]


def rho_std(s_):
    """Excel text: brine density at 60 degF and 0 psig (McCain), s_ = weight % solids."""
    return f"(62.368+0.438603*{s_}+0.00160074*{s_}^2)"


def rho_t(t_, s_):
    """Excel text: density at t_ degF / density at 60 degF. Fitted to reference data (IAPWS, sea water), 40 to 160 degF, 0 to 12 %: within 0.1 %."""
    return f"(1-({t_}-60)*(0.000114+0.0000032*{s_}+0.000001*({t_}-60)))"


def cref(key, row, absolute=True):
    return f"Calibration!${CL(CK[key])}${row}" if absolute else f"{CL(CK[key])}{row}"


def friction_k(cr, wr, q):
    """Friction coefficient dP / q^2 at rate q: the calibrated one, corrected for the friction factor at that rate."""
    re_ = f"({cref('RE_NO', cr)}*{q}/{cref('TEST_RATE', cr)})"
    return f"{cref('KFRIC', cr)}*0.25/LOG10({wref('TBG_ROUGH', wr)}/(3.7*{wref('TBG_ID', wr)})+5.74/{re_}^0.9)^2/{cref('FDARCY', cr)}"


def model_rate_at(ii, cr, wr, a_, corrections=3):
    """Native rate for injectivity ii and a_ = IWHP + head - Pres: first with the friction of the test rate, then three times with the friction at the last rate.
    Root of k*q^2 + q/ii = a, written so that the friction coefficient k appears only once. Off by at most 0.02 % at any rate; one correction alone: up to 0.5 % at twice the test rate."""
    root = lambda k_: f"2*{a_}/(1/{ii}+SQRT(1/{ii}^2+4*{k_}*{a_}))"
    k_ = cref("KFRIC", cr)
    for _ in range(corrections):
        k_ = friction_k(cr, wr, f"({root(k_)})")
    return f"IF({a_}<=0,0,{root(k_)})"


def working_rate(ii, cr, wr, a_):
    """Rate after two corrections, for sheets that show the working: the next column takes the friction at this rate, the result is then corrected three times."""
    return model_rate_at(ii, cr, wr, a_, 2)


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
    sr_ = f"Daily_Monitor!${CL(b + OFF['Pressure'])}${R0}:${CL(b + OFF['Pressure'])}${RN}"
    win = f'{dr},">="&{wref("CAL_START", wr)},{dr},"<="&{wref("CAL_END", wr)},{qr},"OK"'
    gas = w in gas_wells
    C = lambda k: f"{CL(CK[k])}{r}"
    # PROSPER results count only for the inputs (and the PI) they were calculated with
    res_ = lambda col: f'INDEX(Prosper_Results!${col}:${col},MATCH({C("WELL")},Prosper_Results!$A:$A,0))'
    RES_NOW = (f'IFERROR(AND({res_("R")}&""={C("CAL_SIG_NOW")},OR(RIGHT({C("CAL_SIG_NOW")},8)="SRC=FILE",NOT(ISNUMBER({C("PI_PUSH")})),'
               f'NOT(ISNUMBER({C("PR_PI")})),ABS(N({C("PR_PI")})-N({C("PI_PUSH")}))<=0.001*N({C("PI_PUSH")}))),FALSE)')
    f = {
        "WELL": f"={wref('WELL', wr)}",
        "TYPE": f"={wref('TYPE', wr)}",
        "MED_RATE": f'=IFERROR(MEDIAN(IF({sr_}="VALID",{rr})),"")',
        "MED_WHP": f'=IFERROR(MEDIAN(IF({sr_}="VALID",{pr})),"")',
        "N_OK": f"=COUNTIFS({win})",
        "TEST_RATE": f'=IF({C("N_OK")}>0,AVERAGEIFS({rr},{win}),"")',
        "TEST_WHP": f'=IF({C("N_OK")}>0,AVERAGEIFS({pr},{win}),"")',
        "TEST_WHT": f"={wref('WHT', wr)}",
        "PRES": f'=IF(N({wref("PRES", wr)})>0,{wref("PRES", wr)},"")',
        "PR_PI": f'=IFERROR(IF(INDEX(Prosper_Results!$D:$D,MATCH({C("WELL")},Prosper_Results!$A:$A,0))="","",INDEX(Prosper_Results!$D:$D,MATCH({C("WELL")},Prosper_Results!$A:$A,0))),"")',
        "PR_RATE": f'=IFERROR(IF(INDEX(Prosper_Results!$E:$E,MATCH({C("WELL")},Prosper_Results!$A:$A,0))="","",INDEX(Prosper_Results!$E:$E,MATCH({C("WELL")},Prosper_Results!$A:$A,0))),"")',
        "PR_BHP": f'=IFERROR(IF(INDEX(Prosper_Results!$F:$F,MATCH({C("WELL")},Prosper_Results!$A:$A,0))="","",INDEX(Prosper_Results!$F:$F,MATCH({C("WELL")},Prosper_Results!$A:$A,0))),"")',
        "D_RATE": f'=IF(AND(ISNUMBER({C("PR_RATE")}),ISNUMBER({C("TEST_RATE")})),IF({RES_NOW},{C("PR_RATE")}/{C("TEST_RATE")}-1,"outdated"),"")',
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
        ROCK = "AND(" + ",".join(f"N({wref(k, wr)})>0" for k in ("PERM", "HEIGHT", "BW", "MU_W", "RE", "RW")) + ")"
        f.update({
            # injection temperature (blank = 60 degF) and mean tubing pressure (IWHP + half the head; 3E-6 per psi)
            # empty when an input of the tubing calculation is missing: everything below then stays empty too
            "RHO": f"=IF(AND(N({wref('TVD_PERF', wr)})>0,N({wref('MD_PERF', wr)})>0,N({ID})>0,N({wref('MU_W', wr)})>0,ISNUMBER({wref('TBG_ROUGH', wr)}),ISNUMBER({wref('FRIC_MULT', wr)}),ISNUMBER({wref('SAL_PPM', wr)})),"
                   f"{rho_std(S)}*IF(N({wref('WHT', wr)})>0,{rho_t(wref('WHT', wr), S)},1)*(1+0.000003*(N({C('TEST_WHP')})+0.217*{wref('TVD_PERF', wr)})),\"\")",
            "PH": f"=IF(ISNUMBER({C('RHO')}),{C('RHO')}/144*{wref('TVD_PERF', wr)},\"\")",
            "VEL": f'=IF(AND(ISNUMBER({C("RHO")}),ISNUMBER({C("TEST_RATE")})),{C("TEST_RATE")}*5.615/86400/(PI()/4*({ID}/12)^2),"")',
            "RE_NO": f'=IF(ISNUMBER({C("VEL")}),1488*{C("RHO")}*{C("VEL")}*({ID}/12)/{wref("MU_W", wr)},"")',
            "FDARCY": f'=IF(ISNUMBER({C("RE_NO")}),0.25/LOG10({wref("TBG_ROUGH", wr)}/(3.7*{ID})+5.74/{C("RE_NO")}^0.9)^2,"")',
            "DPF": f'=IF(ISNUMBER({C("FDARCY")}),{wref("FRIC_MULT", wr)}*{C("FDARCY")}*({wref("MD_PERF", wr)}/({ID}/12))*{C("RHO")}*{C("VEL")}^2/(2*32.174)/144,"")',
            "PWF_TEST": f'=IF(ISNUMBER({C("DPF")}),{C("TEST_WHP")}+{C("PH")}-{C("DPF")},"")',
            "DP_RES": f'=IF(AND(ISNUMBER({C("PWF_TEST")}),ISNUMBER({C("PRES")})),{C("PWF_TEST")}-{C("PRES")},"")',
            "II_CAL": f'=IF(AND(ISNUMBER({C("DP_RES")}),N({C("DP_RES")})>0),{C("TEST_RATE")}/{C("DP_RES")},"")',
            "KFRIC": f'=IF(ISNUMBER({C("DPF")}),{C("DPF")}/{C("TEST_RATE")}^2,"")',
            "II_THEORY": f"=IF({ROCK},{wref('PERM', wr)}*{wref('HEIGHT', wr)}/(141.2*{wref('BW', wr)}*{wref('MU_W', wr)}*(LN({wref('RE', wr)}/{wref('RW', wr)})-0.75)),\"\")",
            "SKIN_IMPL": f'=IF(AND(ISNUMBER({C("II_CAL")}),{ROCK}),{wref("PERM", wr)}*{wref("HEIGHT", wr)}/(141.2*{wref("BW", wr)}*{wref("MU_W", wr)}*{C("II_CAL")})-(LN({wref("RE", wr)}/{wref("RW", wr)})-0.75),"")',
            "D_BHP": f'=IF(AND(ISNUMBER({C("PR_BHP")}),ISNUMBER({C("PWF_TEST")})),IF({RES_NOW},{C("PR_BHP")}-{C("PWF_TEST")},"outdated"),"")',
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
        if k in ("MED_RATE", "MED_WHP"):
            array(ca, r, colno, v)
        if v == "n/a":
            cell.font = F_N
            cell.alignment = Alignment(horizontal="center")
LASTC = 5 + len(wells)
ca.cell(LASTC + 2, 1, "Water density from salinity, injection temperature and mean tubing pressure (one value for the whole tubing); one viscosity for tubing and reservoir; "
        "tubing to mid-perf MD; no choke loss below the IWHP gauge.").font = F_N
ca.cell(LASTC + 3, 1, "Implied skin uses the Wells reservoir inputs (k, h, re, rw), which are ASSUMED placeholders: interpret only after replacing them.").font = F_N
_ps, _sg = CL(CK["PI_STATE"]), CL(CK["CAL_SIG_NOW"])
chip(ca, f"{_ps}6:{_ps}{LASTC}", "CURRENT", GOOD)
chip(ca, f"{_ps}6:{_ps}{LASTC}", "OUTDATED", WARN)
chip(ca, f"{_ps}6:{_ps}{LASTC}", "NOT CALIBRATED", NEUTRAL)
for r in range(6, LASTC + 1):
    ca[f"{_ps}{r}"].alignment = Alignment(horizontal="center")
    ca[f"{_sg}{r}"].font = Font(name="Consolas", size=8, color=MUTED)
    ca.row_dimensions[r].height = 18
ca["A2"].alignment = Alignment(vertical="center", indent=1)
finish(ca)
ca.cell(LASTC + 4, 1, "PI_STATE: CURRENT = the last accepted PROSPER calibration matches today's inputs, test point, .Out file name and input source "
        "(EXCEL = APPROVED Excel inputs pushed, FILE = inputs in the .Out); OUTDATED = one of them changed, or the macros found that the .Out file "
        "or the Prosper_Map tags changed since (Prosper_Results!CAL_CHECK starts with INVALID). PI_PUSH then falls back to the native II.").font = F_N

# ---------------------------------------------------------------- Daily_Monitor data + formulas
TOLR = "Control!$C$16"
TOLP = "Control!$C$17"
CHOKE_ON = "Control!$C$27"
P_LOW = "Control!$C$28"
QCD = "Control!$C$29"


def near_med(st_, c_):
    """Excel text (array formula): median of column c_ over the days with a VALID pressure from C29 days before to C29 days after this row (at least 7)."""
    lo, hi = f"MAX({R0},ROW()-MAX(7,{QCD}))", f"MAX(ROW()+7,ROW()+{QCD})"      # MAX around ROW(): a plain number, not a 1 x 1 array, in Excel
    w_ = lambda x: f"INDEX(${x}:${x},{lo}):INDEX(${x}:${x},{hi})"
    return f'MEDIAN(IF({w_(st_)}="VALID",{w_(c_)}))'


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
            f'IF(ABS({R}/{near_med(psc, rc)}-1)>{TOLR},"RATE OUTLIER",'
            f'IF(ABS({P}-{near_med(psc, pc)})>{TOLP},"WHP OUTLIER","OK"))))')).font = F_CALC
        array(dm, r, b + OFF["QC"], dm.cell(r, b + OFF["QC"]).value)
        if gas:
            continue
        Q = f"{qcl}{r}"
        PH, PRES, II, K = cref("PH", cr), cref("PRES", cr), cref("II_CAL", cr), cref("KFRIC", cr)
        o_pwf, o_mdl, o_rat, o_cum, o_hall = (OFF[k] for k in ("Pwf native (psig)", "Model rate @IWHP", "Actual / model",
                                                                 "Cum inj OK (bbl)", "Hall sum (psi.d)"))
        pwf = f"{CL(b + o_pwf)}{r}"
        mdl = f"{CL(b + o_mdl)}{r}"
        dm.cell(r, b + o_pwf, f'=IF(AND({Q}="OK",ISNUMBER({K})),{P}+{PH}-{friction_k(cr, WROW[w], R)}*{R}^2,"")').number_format = "#,##0.0"
        dm.cell(r, b + o_mdl, f'=IF(AND({Q}="OK",ISNUMBER({II}),ISNUMBER({K})),{model_rate_at(II, cr, WROW[w], f"({P}+{PH}-{PRES})")},"")'
                ).number_format = "#,##0"
        dm.cell(r, b + o_rat, f'=IF(AND(ISNUMBER({mdl}),N({mdl})>0),{R}/{mdl},"")').number_format = "0.000"
        prev_c = f"{CL(b + o_cum)}{r - 1}" if i else "0"
        prev_h = f"{CL(b + o_hall)}{r - 1}" if i else "0"
        dm.cell(r, b + o_cum, f'={prev_c}+IF({Q}="OK",{R},0)').number_format = "#,##0"
        dm.cell(r, b + o_hall, f'={prev_h}+IF(AND({Q}="OK",ISNUMBER({pwf}),ISNUMBER({PRES})),{pwf}-{PRES},0)').number_format = "#,##0"
        for j in range(o_pwf, o_hall + 1):
            dm.cell(r, b + j).font = F_CALC

# ---------------------------------------------------------------- Daily_Monitor look: banded rows + status chips
def _cols(key):
    return " ".join(f"{CL(BLOCK[w] + OFF[key])}{R0}:{CL(BLOCK[w] + OFF[key])}{RN}" for w in wells)


DAY_STYLE = {"ACTIVE": GOOD, "CHECK CHOKE": SERIOUS, "MISSING RATE": WARN, "NO DATA": WARN,
             "INACTIVE (CHOKE)": NEUTRAL, "SHUT-IN": NEUTRAL}
QC_STYLE = {"OK": GOOD, "RATE OUTLIER": WARN, "WHP OUTLIER": WARN, "PRESSURE MISSING": WARN, "PRESSURE REJECTED": BAD,
            **{k: v for k, v in DAY_STYLE.items() if k != "ACTIVE"}}
for v_, st_ in DAY_STYLE.items():
    chip(dm, _cols("Day status"), v_, st_)
for v_, st_ in {"VALID": GOOD, "REJECTED": BAD, "MISSING": WARN}.items():
    chip(dm, _cols("Pressure"), v_, st_)
for v_, st_ in QC_STYLE.items():
    chip(dm, _cols("QC"), v_, st_)
zebra(dm, f"A{R0}:{CL(DM_LASTC)}{RN}")
for w in wells:
    for key in ("Day status", "Pressure", "QC"):
        for r in range(R0, RN + 1):
            dm.cell(r, BLOCK[w] + OFF[key]).alignment = Alignment(horizontal="center")
finish(dm, 90)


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
band(se, "Sensitivity  ·  native VLP (several IWHP) vs IPR, selected water injector", 23)
se["A2"] = "Well selected on Control!C18. IWHP cases in blue are editable. PROSPER operating points filled by macro 'PROSPER WHP sensitivity'."
se["A2"].font = F_N
se["A2"].alignment = Alignment(vertical="center", indent=1)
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
    put(se, 4 + i, 1, l, F_CALC).alignment = Alignment(indent=1)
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
    put(se, 2, 10 + j, p, F_IN, "0", fill=FILL_IN).alignment = Alignment(horizontal="center")
se.cell(1, 10, "IWHP cases (psig) ▾").font = Font(name=FONT, size=9, bold=True, color="FFFFFF")
NQ = 33
for i in range(NQ):
    r = 4 + i
    q = i * 500
    put(se, r, 4, q, F_IN, "#,##0")
    put(se, r, 5, f'=IF(ISNUMBER($B$9),D{r}*5.615/86400/(PI()/4*($B$11/12)^2),"")', fmt="0.00")
    put(se, r, 6, f'=IF(AND(D{r}>0,ISNUMBER(E{r})),1488*$B$9*E{r}*($B$11/12)/$B$14,"")', fmt="#,##0")
    put(se, r, 7, f'=IF(ISNUMBER(F{r}),0.25/LOG10($B$12/(3.7*$B$11)+5.74/F{r}^0.9)^2,"")', fmt="0.00000")
    put(se, r, 8, f'=IF(ISNUMBER(E{r}),IF(D{r}>0,$B$15*G{r}*($B$13/($B$11/12))*$B$9*E{r}^2/(2*32.174)/144,0),"")', fmt="0.0")
    put(se, r, 9, f"=IF(ISNUMBER($B$8),$B$6+D{r}/$B$8,NA())", fmt="#,##0")
    for j in range(len(WHPS)):
        put(se, r, 10 + j, f"=IF(ISNUMBER(H{r}),{CL(10 + j)}$2+$B$7-H{r},NA())", fmt="#,##0")
# operating points
OR0 = 4 + NQ + 2
put(se, OR0, 4, "Operating points", F_SEC, border=NOB)
se.row_dimensions[OR0].height = 24
hdr(se, OR0 + 1, 4, "IWHP (psig)")
hdr(se, OR0 + 1, 5, "Native rate (bbl/d)")
hdr(se, OR0 + 1, 6, "Native Pwf (psig)")
hdr(se, OR0 + 1, 7, "PROSPER rate")
hdr(se, OR0 + 1, 8, "PROSPER BHP")
hdr(se, OR0 + 1, 9, "Rate diff")
hdr(se, OR0 + 1, 10, "IWHP used by PROSPER run")
put(se, OR0, 7, "PROSPER run for:", F_N, border=NOB).alignment = Alignment(horizontal="right")
put(se, OR0, 8, None, F_LINK)
put(se, OR0, 9, (f'=IF(H{OR0}="","NOT RUN",IF(OR(H{OR0}<>$B$4,K{OR0}<>L{OR0},SUMPRODUCT(--(J{OR0 + 2}:J{OR0 + 6}<>D{OR0 + 2}:D{OR0 + 6}))>0),'
                 f'"STALE: well, IWHP cases, inputs, .Out file or PI changed since the PROSPER run - rerun WHP sensitivity",J{OR0}))'), F_CALC)
put(se, OR0, 10, None, F_LINK)        # run result written by the macro: COMPLETE / PARTIAL / FAILED (n/5)
put(se, OR0, 11, None, F_N)           # model signature at the run, written by the macro
put(se, OR0, 12, (f'=INDEX(Calibration!${CL(CK["CAL_SIG_NOW"])}:${CL(CK["CAL_SIG_NOW"])},$B$5)&"|PI="&'
                  f'INDEX(Calibration!${CL(CK["PI_PUSH"])}:${CL(CK["PI_PUSH"])},$B$5)&"|"&'
                  f'INDEX(Calibration!${CL(CK["PI_STATE"])}:${CL(CK["PI_STATE"])},$B$5)'), F_N)
for c_ in (11, 12):
    # technical cells: white text on white keeps them out of sight (a ";;;" format would also hide the
    # value from LibreOffice's VBA .Value, which returns the displayed text)
    se.cell(OR0, c_).font = Font(name="Consolas", size=6, color="FFFFFF")
_st = f"I{OR0}"
chip_if(se, _st, f'LEFT({_st},8)="COMPLETE"', GOOD)
chip_if(se, _st, f'LEFT({_st},7)="PARTIAL"', WARN)
chip_if(se, _st, f'LEFT({_st},6)="FAILED"', BAD)
chip_if(se, _st, f'LEFT({_st},5)="STALE"', SERIOUS)
chip_if(se, _st, f'{_st}="NOT RUN"', NEUTRAL)
se[_st].alignment = Alignment(horizontal="center", vertical="center")
se[f"H{OR0}"].font = Font(name=FONT, size=10, bold=True, color=GREEN_LINK)
for r in range(4, 4 + NQ):
    for c_ in range(4, 15):
        se.cell(r, c_).border = NOB
zebra(se, f"D4:N{3 + NQ}")
chip_if(se, f"I4:N{3 + NQ}", "ISNA(I4)", (None, "B8C2CF"))
put(se, 4 + len(lab), 1, f'=IF(ISNUMBER($B$8),"","No calibrated II: "&IF(INDEX(Wells!${CL(WK["MISSING"])}:${CL(WK["MISSING"])},$B$10)="","no test point, or BHP not above Pres","missing on Wells: "&INDEX(Wells!${CL(WK["MISSING"])}:${CL(WK["MISSING"])},$B$10)))',
    Font(name=FONT, size=9, bold=True, color="C2410C"), border=NOB).alignment = Alignment(indent=1)
finish(se)
se.cell(OR0 + 8, 4, "Native: where the VLP and IPR curves meet, from the same equation as What_If. "
        "PROSPER columns G, H and J are written by the macro.").font = F_N
se.cell(OR0 + 9, 4, "Rate diff is blank when the run is STALE (other well, IWHP cases, inputs, .Out file or PI). Run result: COMPLETE = every case calculated, PARTIAL = some failed, FAILED = none.").font = F_N
for j in range(len(WHPS)):
    r = OR0 + 2 + j
    vc = CL(10 + j)
    put(se, r, 4, f"={vc}$2", F_LINK, "0")
    # same equation as What_If: friction of the test rate first, then three times the friction at the last rate
    sx = lambda key: f"INDEX(Calibration!${CL(CK[key])}:${CL(CK[key])},$B$5)"
    a_ = f"(D{r}+$B$7-$B$6)"
    root = lambda k_: f"2*{a_}/(1/$B$8+SQRT(1/$B$8^2+4*{k_}*{a_}))"
    kq = lambda q_: f"{sx('KFRIC')}*0.25/LOG10($B$12/(3.7*$B$11)+5.74/({sx('RE_NO')}*({q_})/$B$16)^0.9)^2/{sx('FDARCY')}"
    k2 = kq(root(kq(root(kq(root(sx('KFRIC')))))))
    put(se, r, 5, f'=IF(AND(ISNUMBER($B$8),ISNUMBER(D{r})),IF({a_}<=0,0,{root(k2)}),"")', fmt="#,##0")
    put(se, r, 6, f'=IF(ISNUMBER(E{r}),$B$6+E{r}/$B$8,"")', fmt="#,##0")
    put(se, r, 7, None, F_LINK, "#,##0")
    put(se, r, 8, None, F_LINK, "#,##0")
    put(se, r, 9, f'=IF(AND(ISNUMBER(G{r}),ISNUMBER(E{r}),N(E{r})>0,LEFT($I${OR0},5)<>"STALE",$H${OR0}=$B$4,J{r}=D{r}),G{r}/E{r}-1,"")', fmt="0.0%")
    put(se, r, 10, None, F_LINK, "0")

ch = ScatterChart()
ch.title = "Native VLP (by IWHP) vs IPR - selected well"
ch.x_axis.title = "Injection rate (bbl/d)"
ch.y_axis.title = "Bottom-hole pressure (psig)"
xref = Reference(se, min_col=4, min_row=4, max_row=3 + NQ)
for j in range(len(WHPS) + 1):
    colno = 9 if j == 0 else 9 + j
    yref = Reference(se, min_col=colno, min_row=3, max_row=3 + NQ)
    s_ = Series(yref, xref, title_from_data=True)
    style_series(s_, "line", [INK, "257DE0", "F47230", "00B894", "F2A600", "EE7FAC"][j], 2.25 if j == 0 else 1.75)
    ch.series.append(s_)
ch.height, ch.width = 11, 20
chart_style(ch)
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
band(pl, "Plot  ·  actual vs model rate, injectivity ratio and Hall plot (selected water injector)", 28)
pl["A2"] = "Well"
pl["A2"].font = F_N
pl["A2"].alignment = Alignment(horizontal="right", vertical="center")
pl["B2"] = "=Control!$C$18"
pl["B2"].font = Font(name=FONT, size=12, bold=True, color=GREEN_LINK)
pl["B2"].alignment = Alignment(horizontal="center", vertical="center")
pl["B2"].fill = FILL_CARD
pl.row_dimensions[2].height = 24
pl["C2"] = "Block offset"
pl["C2"].font = F_N
pl["C2"].alignment = Alignment(horizontal="right", vertical="center")
water_names_range = f"Wells!$B$6:$B${5 + len(water_wells)}"
pl["D2"] = f"=(MATCH(B2,{water_names_range},0)-1)*{len(WB_COLS)}"
pl["D2"].font = F_N
pl["D2"].alignment = Alignment(horizontal="left", vertical="center")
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
    put(pl, r, 1, f"=Daily_Monitor!$A{dr_}", F_LINK, "dd-mmm-yyyy", border=NOB)
    ro = OFF["Actual / model"] + 1
    put(pl, r, 2, f'=IF({g("QC")}="OK",{g("Rate")},NA())', fmt="#,##0", border=NOB)
    put(pl, r, 3, f'=IF(ISNUMBER({g("Model rate @IWHP")}),{g("Model rate @IWHP")},NA())', fmt="#,##0", border=NOB)
    put(pl, r, 4, f'=IF(ISNUMBER({g("Actual / model")}),{g("Actual / model")},NA())', fmt="0.000", border=NOB)
    put(pl, r, 5, f'=IFERROR(AVERAGEIF(INDEX({area},MAX(1,ROW()-33),$D$2+{ro}):INDEX({area},ROW()-4,$D$2+{ro}),">0"),NA())', fmt="0.000", border=NOB)
    put(pl, r, 6, f'={g("Cum inj OK (bbl)")}', fmt="#,##0", border=NOB)
    put(pl, r, 7, f'={g("Hall sum (psi.d)")}', fmt="#,##0", border=NOB)
    put(pl, r, 8, f'=IF({g("QC")}="OK",{g("IWHP")},NA())', fmt="0.0", border=NOB)
PR1 = 4 + NDAY


def mkchart(title, xt, yt, xcol, ycols, anchor, date_x=True, ymin=None, ymax=None):
    c = ScatterChart()
    c.title = title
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
    chart_style(c)
    c.roundedCorners = False
    c.legend.overlay = False
    c.title.overlay = False
    c.x_axis.title.overlay = False
    c.y_axis.title.overlay = False
    c.x_axis.delete = False
    c.y_axis.delete = False
    pl.add_chart(c, anchor)


mkchart("Injection rate: actual vs native model at measured IWHP", "Date", "Rate (bbl/d)", 1,
        [(3, "line", "F47230", 0.75), (2, "marker", "257DE0", 3)], "J4")
mkchart("Injectivity ratio (actual / model)", "Date", "Ratio", 1,
        [(4, "marker", "84B9F3", 3), (5, "line", "F47230", 2.25)], "J23", ymin=0.6, ymax=1.4)
mkchart("Hall plot", "Cumulative injection (bbl)", "Sum (Pwf - Pres) dt  (psi.d)", 6,
        [(7, "line", "257DE0", 2.0)], "J42", date_x=False)
pl.freeze_panes = "B5"
pl.conditional_formatting.add(f"B5:H{PR1}", FormulaRule(formula=["ISNA(B5)"], font=Font(name=FONT, color="CBD2DC")))
zebra(pl, f"A5:H{PR1}")
pl.row_dimensions[4].height = 30
finish(pl)

# ================================================================ Well_Summary / Comparison / What_If
# Multi-well tables. Everything is a live formula on Daily_Monitor / Calibration / Wells; the macros read nothing here.
DATES = f"Daily_Monitor!$A${R0}:$A${RN}"
NW, NG = len(water_wells), len(gas_wells)
CTR = Alignment(horizontal="center", vertical="center")


def drng(w, key):
    """Absolute Daily_Monitor range of one field of one well (grows when the date range is extended)."""
    c_ = CL(BLOCK[w] + OFF[key])
    return f"Daily_Monitor!${c_}${R0}:${c_}${RN}"


def heading(ws, r, text, c1=1, c2=16):
    for c_ in range(c1, c2 + 1):
        ws.cell(r, c_).border = Border(bottom=Side(style="thin", color="C9D3E1"))
    h_ = ws.cell(r, c1, text)
    h_.font = F_SEC
    h_.alignment = Alignment(vertical="bottom", indent=1 if c1 == 1 else 0)
    ws.row_dimensions[r].height = 24


def group(ws, r, c1, c2, text):
    ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    hdr(ws, r, c1, text, dark=True)
    for c_ in range(c1 + 1, c2 + 1):
        ws.cell(r, c_).fill = FILL_HD


def bar_chart(ws, title, anchor, cats, series, ytitle, fmt, horizontal=False, w=20, h=9, zero=False):
    """series = [(Reference with header cell, colour)]; one series = no legend."""
    c = BarChart()
    c.type = "bar" if horizontal else "col"
    c.title, c.y_axis.title = title, ytitle
    for ref, colr in series:
        s_ = Series(ref, title_from_data=True)
        s_.graphicalProperties.solidFill = colr
        s_.graphicalProperties.line.noFill = True
        s_.invertIfNegative = False
        c.series.append(s_)
    c.set_categories(cats)
    c.gapWidth, c.height, c.width = 60, h, w
    if zero:
        c.y_axis.scaling.min = 0
    if horizontal:
        c.overlap = 100
        c.x_axis.scaling.orientation = "maxMin"
        c.y_axis.crosses = "max"
    chart_style(c)
    c.x_axis.tickLblPos = "low"
    c.y_axis.number_format, c.y_axis.numFmt.sourceLinked = fmt, False
    c.roundedCorners = False
    c.title.overlay = c.y_axis.title.overlay = c.legend.overlay = False
    c.x_axis.delete = c.y_axis.delete = False
    if len(series) == 1:
        c.legend = None
    ws.add_chart(c, anchor)
    return c


def model_rate(ii, k_, a_):
    """Native rate for injectivity ii, friction coefficient k_ and a_ = IWHP + head - Pres ."""
    return f"IF({a_}<=0,0,IF({k_}<=0,{ii}*{a_},(SQRT(1+4*{ii}^2*{k_}*{a_})-1)/(2*{ii}*{k_})))"


def total_label(cells, n, short=""):
    """Name of a total row; when a well has no test data the row says how many wells it adds."""
    return f'=IF(COUNT({cells})={n},"All water injectors",COUNT({cells})&" of {n} wells{short}")'


# ---------------------------------------------------------------- 1. Well_Summary
su = wb.create_sheet("Well_Summary")
SCOLS = [("Well", 10), ("System", 10), ("Type", 17), ("Inputs approved", 10), ("Rate", 11), ("IWHP (psig)", 9), ("Share of water injection", 11),
         ("Native II (bbl/d/psi)", 11), ("Uptime", 9), ("OK", 8), ("Shut-in / choke closed", 10), ("Rate missing", 9), ("Outliers", 9),
         ("IWHP missing / rejected", 11), ("Check choke", 8), ("All days", 8), ("Last day with injection", 13), ("Injected in total (all days)", 14),
         ("PI status", 19), ("Calibrated PI", 10), ("PROSPER rate", 11), ("vs test rate", 9)]
band(su, "Well summary  \u00b7  every well on one page", len(SCOLS))
note(su, "A2", "Test point = average of the OK days in each well's calibration window. Day counts cover the whole history. "
               "Uptime = ACTIVE days / days with a rate reading. Water in bbl/d, acid gas in MMscf/d (assumed).")
for c1, c2, t in ((1, 4, "Well"), (5, 8, "Test point"), (9, 18, "Day counts"), (19, 22, "PROSPER")):
    group(su, 3, c1, c2, t)
for j, (h, w) in enumerate(SCOLS, 1):
    hdr(su, 4, j, h, w)
su.row_dimensions[4].height = 44
S0, S1, SG = 5, 4 + NW, 4 + len(wells)               # first water row, last water row, last row
for n, w in enumerate(wells):
    r, cr, wr, gas = S0 + n, CROW[w], WROW[w], w in gas_wells
    q_, d_ = drng(w, "QC"), drng(w, "Day status")
    cnt = lambda rng, *vals: "+".join(f'COUNTIF({rng},"{v}")' for v in vals)
    rate_fmt = "#,##0.0" if gas else "#,##0"
    vals = [
        (f"={wref('WELL', wr)}", F_LINK, None), (f"={wref('SYSTEM', wr)}", F_LINK, None), (f"={wref('TYPE', wr)}", F_LINK, None),
        (f"={wref('APPROVED', wr)}", F_LINK, None), (f"={cref('TEST_RATE', cr)}", F_LINK, rate_fmt), (f"={cref('TEST_WHP', cr)}", F_LINK, "#,##0"),
        ("n/a" if gas else f'=IF(AND(ISNUMBER(E{r}),SUM($E${S0}:$E${S1})>0),E{r}/SUM($E${S0}:$E${S1}),"")', F_CALC, "0.0%"),
        ("n/a" if gas else f"={cref('II_CAL', cr)}", F_LINK, "0.00"),
        (f'=IF(P{r}-L{r}>0,COUNTIF({d_},"ACTIVE")/(P{r}-L{r}),"")', F_CALC, "0.0%"),
        ("=" + cnt(q_, "OK"), F_CALC, "#,##0"), ("=" + cnt(q_, "SHUT-IN", "INACTIVE (CHOKE)"), F_CALC, "#,##0"),
        ("=" + cnt(q_, "MISSING RATE", "NO DATA"), F_CALC, "#,##0"), ("=" + cnt(q_, "RATE OUTLIER", "WHP OUTLIER"), F_CALC, "#,##0"),
        ("=" + cnt(q_, "PRESSURE MISSING", "PRESSURE REJECTED"), F_CALC, "#,##0"), ("=" + cnt(q_, "CHECK CHOKE"), F_CALC, "#,##0"),
        (f"=COUNT({DATES})", F_CALC, "#,##0"),
        (f'=IF(COUNTIF({drng(w, "Rate")},">0")=0,"",SUMPRODUCT(MAX(({drng(w, "Rate")}>0)*{DATES})))', F_CALC, "dd-mmm-yyyy"),
        (f'=SUMIF({drng(w, "Rate")},">0")', F_CALC, "#,##0"),
        (f"={cref('PI_STATE', cr)}", F_LINK, None), (f"={cref('CAL_PI', cr)}", F_LINK, "0.00"),
        (f"={cref('PR_RATE', cr)}", F_LINK, rate_fmt), (f"={cref('D_RATE', cr)}", F_LINK, "0.0%"),
    ]
    for j, (v, f, fmt) in enumerate(vals, 1):
        c = put(su, r, j, v, F_N if v == "n/a" else f, fmt)
        c.alignment = CTR if v == "n/a" or j in (4, 19) else Alignment(vertical="center")
    su.row_dimensions[r].height = 18
ST = SG + 1
put(su, ST, 1, total_label(f"E{S0}:E{S1}", S1 - S0 + 1, " have a test rate"), F_B)
for j in range(2, len(SCOLS) + 1):
    put(su, ST, j, None, F_B)
for j, fmt in ((5, "#,##0"), (7, "0.0%"), (18, "#,##0")):
    L_ = CL(j)
    put(su, ST, j, f"=SUM({L_}{S0}:{L_}{S1})", F_B, fmt)
for j in range(1, len(SCOLS) + 1):
    su.cell(ST, j).fill = FILL_CARD
    su.cell(ST, j).border = Border(top=Side(style="thin", color=NAVY))
chip(su, f"D{S0}:D{SG}", "Y", GOOD)
chip(su, f"V{S0}:V{SG}", "outdated", WARN)
chip(su, f"D{S0}:D{SG}", "N", WARN)
for v_, st_ in (("CURRENT", GOOD), ("OUTDATED", WARN), ("NOT CALIBRATED", NEUTRAL)):
    chip(su, f"S{S0}:S{SG}", v_, st_)
SY = ST + 2
heading(su, SY, "By system", 1, 5)
for j, h in enumerate(("System", "Wells", "Type", "", "Rate"), 1):
    hdr(su, SY + 1, j, h or None)
for i, sysn in enumerate(dict.fromkeys(system_of[w] for w in wells)):
    r = SY + 2 + i
    put(su, r, 1, sysn, F_CALC)
    put(su, r, 2, f"=COUNTIF($B${S0}:$B${SG},A{r})", F_CALC, "0").alignment = CTR
    put(su, r, 3, "GAS INJECTOR" if sysn in GAS_SYSTEMS else "WATER INJECTOR", F_CALC)
    put(su, r, 4, None)
    put(su, r, 5, f"=SUMIF($B${S0}:$B${SG},A{r},$E${S0}:$E${SG})", F_CALC, "#,##0.0" if sysn in GAS_SYSTEMS else "#,##0")
bar_chart(su, "Test rate by water injector", f"G{SY}", Reference(su, min_col=1, min_row=S0, max_row=S1),
          [(Reference(su, min_col=5, min_row=S0 - 1, max_row=S1), "257DE0")], "Rate (bbl/d)", "#,##0", w=24, zero=True)
su.freeze_panes = f"B{S0}"
finish(su)

# ---------------------------------------------------------------- 2. Comparison
cp = wb.create_sheet("Comparison")
CW = 16
band(cp, "Comparison  \u00b7  two periods, year by year, and model against measurement", CW)
note(cp, "A2", "Blue fields are yours to change. II = rate / (Pwf - Pres) on the period averages, with ONE reservoir pressure (Wells!PRES) for all dates: "
               "a real change of reservoir pressure would show up here as a change of II.")
for c_ in range(1, CW + 1):
    cp.column_dimensions[CL(c_)].width = 11.5
cp.column_dimensions["A"].width = 27
cp.column_dimensions["P"].width = 18
for j, h in enumerate(("Settings", "From", "To"), 1):
    hdr(cp, 4, j, h)
for r, lab, a, b, fmt in ((5, "Period A", D0, D0 + dt.timedelta(89), "dd-mmm-yyyy"), (6, "Period B", cal_start, cal_end, "dd-mmm-yyyy"),
                          (7, "Minimum OK days per period", 30, None, "0"), (8, "Flag an II change above", 0.05, None, "0%")):
    put(cp, r, 1, lab, F_CALC)
    put(cp, r, 2, a, F_IN, fmt, FILL_ASSUME if b is None else FILL_IN).alignment = CTR
    if b is not None:
        put(cp, r, 3, b, F_IN, fmt, FILL_IN).alignment = CTR


def period(w, a, b):
    """COUNTIFS / AVERAGEIFS criteria: OK days of well w between cells a and b."""
    return f'{DATES},">="&{a},{DATES},"<="&{b},{drng(w, "QC")},"OK"'


def period_ii(cr, wr, q, p):
    """II on period averages; equals Calibration!II_CAL when the period is the calibration window."""
    den = f"({p}+{cref('PH', cr)}-{friction_k(cr, wr, q)}*{q}^2-{cref('PRES', cr)})"
    return f'IF(AND(ISNUMBER({q}),ISNUMBER({cref("KFRIC", cr)}),ISNUMBER({cref("PRES", cr)})),IF({den}>0,{q}/{den},""),"")'


heading(cp, 10, "1.  Period A against period B", 1, CW)
for c1, c2, t in ((1, 1, ""), (2, 5, "Period A"), (6, 9, "Period B"), (10, 13, "Change, B against A"), (14, 15, "Rate change caused by"), (16, 16, "")):
    group(cp, 11, c1, c2, t)
for j, h in enumerate(("Well", "OK days", "Rate", "IWHP (psig)", "II", "OK days", "Rate", "IWHP (psig)", "II", "Rate", "Rate %", "IWHP (psi)", "II %",
                       "IWHP", "Injectivity", "Result"), 1):
    hdr(cp, 12, j, h)
P0, P1, PG = 13, 12 + NW, 12 + len(wells)
for n, w in enumerate(wells):
    r, cr, gas = P0 + n, CROW[w], w in gas_wells
    rf = "#,##0.0" if gas else "#,##0"
    put(cp, r, 1, f"={wref('WELL', WROW[w])}", F_LINK)
    for c0, (a, b) in ((2, ("$B$5", "$C$5")), (6, ("$B$6", "$C$6"))):
        nn, qq, pp = (f"{CL(c0 + i)}{r}" for i in range(3))
        put(cp, r, c0, f"=COUNTIFS({period(w, a, b)})", F_CALC, "0")
        put(cp, r, c0 + 1, f'=IF({nn}>=MAX(1,$B$7),AVERAGEIFS({drng(w, "Rate")},{period(w, a, b)}),"")', F_CALC, rf)
        put(cp, r, c0 + 2, f'=IF({nn}>=MAX(1,$B$7),AVERAGEIFS({drng(w, "IWHP")},{period(w, a, b)}),"")', F_CALC, "#,##0")
        put(cp, r, c0 + 3, "n/a" if gas else "=" + period_ii(cr, WROW[w], qq, pp), F_N if gas else F_CALC, "0.00")
    both = f"AND(ISNUMBER(C{r}),ISNUMBER(G{r}))"
    put(cp, r, 10, f'=IF({both},G{r}-C{r},"")', F_CALC, ("+#,##0.0;-#,##0.0;0.0" if gas else "+#,##0;-#,##0;0"))
    put(cp, r, 11, f'=IF({both},IF(C{r}>0,G{r}/C{r}-1,""),"")', F_CALC, "+0.0%;-0.0%;0.0%")
    put(cp, r, 12, f'=IF({both},H{r}-D{r},"")', F_CALC, "+0.0;-0.0;0.0")
    if gas:
        for c_ in (13, 14, 15):
            put(cp, r, c_, "n/a", F_N)
        put(cp, r, 16, f'=IF({both},"RATE ONLY","NOT ENOUGH DATA")', F_CALC)
    else:
        ii2 = f"AND(ISNUMBER(E{r}),ISNUMBER(I{r}))"
        a2 = f"(H{r}+{cref('PH', cr)}-{cref('PRES', cr)})"
        put(cp, r, 13, f'=IF({ii2},I{r}/E{r}-1,"")', F_CALC, "+0.0%;-0.0%;0.0%")
        put(cp, r, 14, f'=IF({ii2},{model_rate_at(f"E{r}", cr, WROW[w], a2)}-C{r},"")', F_CALC, "+#,##0;-#,##0;0")
        put(cp, r, 15, f'=IF({ii2},J{r}-N{r},"")', F_CALC, "+#,##0;-#,##0;0")
        put(cp, r, 16, f'=IF({ii2},IF(M{r}<-$B$8,"LOSS",IF(M{r}>$B$8,"GAIN","STABLE")),"NOT ENOUGH DATA")', F_CALC)
    for c_ in range(5, 17):
        if cp.cell(r, c_).value == "n/a" or c_ == 16:
            cp.cell(r, c_).alignment = CTR
for v_, st_ in (("STABLE", GOOD), ("LOSS", BAD), ("GAIN", ("E8EFFD", "1D4ED8")), ("NOT ENOUGH DATA", WARN), ("RATE ONLY", NEUTRAL)):
    chip(cp, f"P{P0}:P{PG}", v_, st_)

Y_ = PG + 3
heading(cp, Y_, "2.  Year by year (12-month periods from the first day of data)", 1, CW)
group(cp, Y_ + 1, 1, 1, "")
YN = 4                                                # years shown
for c1, c2, t in ((2, 5, "Average rate (bbl/d)"), (6, 9, "Average IWHP (psig)"), (10, 13, "II (bbl/d/psi)"), (14, 14, "II change")):
    group(cp, Y_ + 1, c1, c2, t)
hdr(cp, Y_ + 2, 1, "Year starting")
for b0 in (2, 6, 10):
    for k in range(YN):
        c_ = b0 + k
        h = hdr(cp, Y_ + 2, c_, (f"=Daily_Monitor!$A${R0}" if k == 0 else f"=EDATE({CL(c_ - 1)}{Y_ + 2},12)") if b0 == 2 else f"={CL(2 + k)}{Y_ + 2}")
        h.number_format = "dd-mmm-yyyy"
hdr(cp, Y_ + 2, 14, "Latest vs first year")
YR0, YR1 = Y_ + 3, Y_ + 2 + NW
for n, w in enumerate(water_wells):
    r, cr = YR0 + n, CROW[w]
    put(cp, r, 1, f"={wref('WELL', WROW[w])}", F_LINK)
    for k in range(YN):
        a = f"{CL(2 + k)}${Y_ + 2}"
        crit = f'{DATES},">="&{a},{DATES},"<"&EDATE({a},12),{drng(w, "QC")},"OK"'
        ok_ = f"COUNTIFS({crit})>=MAX(1,$B$7)"
        put(cp, r, 2 + k, f'=IF({ok_},AVERAGEIFS({drng(w, "Rate")},{crit}),"")', F_CALC, "#,##0")
        put(cp, r, 6 + k, f'=IF({ok_},AVERAGEIFS({drng(w, "IWHP")},{crit}),"")', F_CALC, "0")
        put(cp, r, 10 + k, "=" + period_ii(cr, WROW[w], f"{CL(2 + k)}{r}", f"{CL(6 + k)}{r}"), F_CALC, "0.00")
    put(cp, r, 14, f'=IF(AND(ISNUMBER(J{r}),COUNT(K{r}:M{r})>0),LOOKUP(9.9E+307,K{r}:M{r})/J{r}-1,"")', F_CALC, "+0.0%;-0.0%;0.0%")
note(cp, f"A{YR1 + 1}", "A year with fewer OK days than the minimum above stays blank. The latest year may be incomplete.")

M_ = YR1 + 4
heading(cp, M_, "3.  How well the native model follows the measured rate (all OK days)", 1, CW)
for j, h in enumerate(("Well", "OK days", "Average error", "Typical daily error", "Days within", "Days within", "Error of a constant rate", "Better than constant?",
                       "Rate follows IWHP?"), 1):
    hdr(cp, M_ + 1, j, h)
put(cp, M_ + 2, 1, "Limit for 'days within'", F_N)
for c_ in range(2, 10):
    put(cp, M_ + 2, c_, None)
for c_, v in ((5, 0.05), (6, 0.10)):
    put(cp, M_ + 2, c_, v, F_IN, "0%", FILL_IN).alignment = CTR
M0, M1 = M_ + 3, M_ + 2 + NW
for n, w in enumerate(water_wells):
    r, cr = M0 + n, CROW[w]
    x, q_, qc_, T_ = drng(w, "Actual / model"), drng(w, "Rate"), drng(w, "QC"), cref("TEST_RATE", cr)
    put(cp, r, 1, f"={wref('WELL', WROW[w])}", F_LINK)
    put(cp, r, 2, f"=COUNT({x})", F_CALC, "#,##0")
    put(cp, r, 3, f'=IF(B{r}>0,AVERAGE({x})-1,"")', F_CALC, "+0.0%;-0.0%;0.0%")
    # mean |actual/model - 1| without an array formula
    put(cp, r, 4, f'=IF(B{r}>0,(SUMIF({x},">1")-COUNTIF({x},">1")+COUNTIF({x},"<1")-SUMIF({x},"<1"))/B{r},"")', F_CALC, "0.0%")
    for c_ in (5, 6):
        lim = f"{CL(c_)}${M_ + 2}"
        put(cp, r, c_, f'=IF($B{r}>0,COUNTIFS({x},">="&(1-{lim}),{x},"<="&(1+{lim}))/$B{r},"")', F_CALC, "0%")
    hi, lo = f'{qc_},"OK",{q_},">"&{T_}', f'{qc_},"OK",{q_},"<"&{T_}'
    put(cp, r, 7, f'=IF(AND(B{r}>0,ISNUMBER({T_})),(SUMIFS({q_},{hi})-COUNTIFS({hi})*{T_}+COUNTIFS({lo})*{T_}-SUMIFS({q_},{lo}))/({T_}*B{r}),"")', F_CALC, "0.0%")
    put(cp, r, 8, f'=IF(AND(ISNUMBER(D{r}),ISNUMBER(G{r})),IF(D{r}<G{r},"YES","NO"),"")', F_CALC).alignment = CTR
    put(cp, r, 9, f'=IFERROR(CORREL({q_},{drng(w, "Model rate @IWHP")}),"")', F_CALC, "0.00")
chip(cp, f"H{M0}:H{M1}", "YES", GOOD)
chip(cp, f"H{M0}:H{M1}", "NO", WARN)
note(cp, f"A{M1 + 1}", "Error = actual / model - 1. 'Constant rate' = simply assuming the test rate every day. "
                       "'Rate follows IWHP?' is a correlation: near 1 = yes, near 0 = no relation, so the model cannot be checked with this data.")
cp.row_dimensions[M_ + 1].height = 32
bar_chart(cp, "Why the rate changed, period B against period A", "R10", Reference(cp, min_col=1, min_row=P0, max_row=P1),
          [(Reference(cp, min_col=14, min_row=12, max_row=P1), "257DE0"), (Reference(cp, min_col=15, min_row=12, max_row=P1), "F47230")],
          "Rate change (bbl/d)", "#,##0", w=22, h=10)
cp.freeze_panes = "B4"
finish(cp)

# ---------------------------------------------------------------- 3. What_If
wi = wb.create_sheet("What_If")
WW = 17
band(wi, "What if  \u00b7  more pressure, and wrong inputs", WW)
note(wi, "A2", "Native model, water injectors only, at each well's calibrated II. The rates themselves have no ceiling: see Operating_Limits for the allowed ones.")
for c_ in range(1, WW + 1):
    wi.column_dimensions[CL(c_)].width = 11
wi.column_dimensions["A"].width = 24
wi.column_dimensions["Q"].width = 22
heading(wi, 4, "1.  Rate of every water injector at each IWHP", 1, WW)
put(wi, 5, 1, "Raise IWHP from (psig)", F_CALC)
put(wi, 5, 2, 500, F_IN, "0", FILL_IN).alignment = CTR
put(wi, 6, 1, "by (psi)", F_CALC)
put(wi, 6, 2, 100, F_IN, "0", FILL_IN).alignment = CTR
note(wi, "C5", "The IWHP cases in the table are the ones on Sensitivity!J2:N2.")
for c1, c2, t in ((1, 3, ""), (4, 8, "Rate (bbl/d) at IWHP (psig)"), (9, 11, "Extra pressure")):
    group(wi, 8, c1, c2, t)
for j, h in enumerate(("Well", "Test rate", "Test IWHP"), 1):
    hdr(wi, 9, j, h)
for j in range(5):
    hdr(wi, 9, 4 + j, f"=Sensitivity!{CL(10 + j)}$2").number_format = "0"
for j, h in enumerate(("Gain (bbl/d)", "Gain %", "Rank"), 9):
    hdr(wi, 9, j, h)
G0, G1 = 10, 9 + NW
# case table (section 2) and working blocks sit below; their first rows are needed here
C_ = G1 + 4
C0, C1 = C_ + 4, C_ + 3 + NW
T_0 = C1 + 4
K_ = T_0 + 22                                          # working section
K0 = K_ + 4
for n, w in enumerate(water_wells):
    r, cr, wr, k = G0 + n, CROW[w], WROW[w], K0 + n
    II, PH, PR, KF = cref("II_CAL", cr), cref("PH", cr), cref("PRES", cr), cref("KFRIC", cr)
    put(wi, r, 1, f"={wref('WELL', wr)}", F_LINK)
    put(wi, r, 2, f"={cref('TEST_RATE', cr)}", F_LINK, "#,##0")
    put(wi, r, 3, f"={cref('TEST_WHP', cr)}", F_LINK, "0")
    put(wi, k, 1, f"=A{r}", F_CALC)
    for j in range(7):                                 # 5 cases, then "from" and "from + by"
        p_ = f"{CL(2 + j)}${K_ + 3}"
        a_ = f"({p_}+{PH}-{PR})"
        q0, k1 = f"{CL(2 + j)}{k}", f"{CL(9 + j)}{k}"
        # rate after two friction corrections, friction at that rate, then the final rate (corrected three times)
        put(wi, k, 2 + j, f'=IF(AND(ISNUMBER({II}),ISNUMBER({KF})),{working_rate(II, cr, wr, a_)},"")', F_CALC, "#,##0")
        re_ = f"({cref('RE_NO', cr)}*{q0}/{cref('TEST_RATE', cr)})"
        put(wi, k, 9 + j, f'=IF(ISNUMBER({q0}),IF({q0}>0,{KF}*0.25/LOG10({wref("TBG_ROUGH", wr)}/(3.7*{wref("TBG_ID", wr)})+5.74/{re_}^0.9)^2/{cref("FDARCY", cr)},{KF}),"")',
            F_CALC, "0.000E+00")
        rate2 = model_rate(II, k1, a_)
        if j < 5:
            put(wi, r, 4 + j, f'=IF(ISNUMBER({k1}),{rate2},"")', F_CALC, "#,##0")
        else:
            put(wi, k, 16 + j - 5, f'=IF(ISNUMBER({k1}),{rate2},"")', F_CALC, "#,##0")
    put(wi, r, 9, f'=IF(AND(ISNUMBER(P{k}),ISNUMBER(Q{k})),Q{k}-P{k},"")', F_CALC, "+#,##0;-#,##0;0")
    put(wi, r, 10, f'=IF(ISNUMBER(I{r}),IF(P{k}>0,I{r}/P{k},""),"")', F_CALC, "+0.0%;-0.0%;0.0%")
    put(wi, r, 11, f'=IF(ISNUMBER(I{r}),RANK(I{r},$I${G0}:$I${G1}),"")', F_CALC, "0").alignment = CTR
put(wi, G1 + 1, 1, total_label(f"B{G0}:B{G1}", NW), F_B)
for j in range(2, 12):
    put(wi, G1 + 1, j, f"=SUM({CL(j)}{G0}:{CL(j)}{G1})" if j in (2, 4, 5, 6, 7, 8, 9) else None, F_B, "+#,##0;-#,##0;0" if j == 9 else "#,##0")
for j in range(1, 12):
    wi.cell(G1 + 1, j).fill = FILL_CARD
    wi.cell(G1 + 1, j).border = Border(top=Side(style="thin", color=NAVY))

heading(wi, C_, "2.  How far the calibrated II moves when one input is wrong", 1, WW)
INP = [("Reservoir pressure", "psi", 100, '"\u00b1 "0'), ("Mid-perf TVD", "ft", 100, '"\u00b1 "0'), ("Tubing ID", "in", 0.25, '"\u00b1 "0.00'),
       ("Tubing roughness", "times", 3, '"\u00f7 or \u00d7 "0.0'), ("Water salinity", "ppm", 20000, '"\u00b1 "#,##0'), ("Water viscosity", "cP", 0.2, '"\u00b1 "0.0')]
group(wi, C_ + 1, 1, 4, "Calibration today")
for i, (nm, u, v, f_) in enumerate(INP):
    group(wi, C_ + 1, 5 + 2 * i, 6 + 2 * i, f"{nm} ({u})")
group(wi, C_ + 1, 17, 17, "")
put(wi, C_ + 2, 1, "Test size (assumed: edit)", F_N)
for c_ in range(2, WW + 1):
    put(wi, C_ + 2, c_, None)
for i, (nm, u, v, f_) in enumerate(INP):
    wi.merge_cells(start_row=C_ + 2, start_column=5 + 2 * i, end_row=C_ + 2, end_column=6 + 2 * i)
    put(wi, C_ + 2, 5 + 2 * i, v, F_IN, f_, FILL_ASSUME).alignment = CTR
    wi.cell(C_ + 2, 6 + 2 * i).border = ASSUME_BOX
for j, h in enumerate(("Well", "II today", "Pwf - Pres (psi)", "Highest possible Pres") + ("if lower", "if higher") * 6 + ("Most important input",), 1):
    hdr(wi, C_ + 3, j, h)
wi.row_dimensions[C_ + 1].height = 30
wi["A" + str(C_ + 1)].alignment = CTR
wi.row_dimensions[C_ + 3].height = 30
for n, w in enumerate(water_wells):
    r, cr, wr = C0 + n, CROW[w], WROW[w]
    q, II, DP, DF, F_, RH, RE_, PH = (cref(k, cr) for k in ("TEST_RATE", "II_CAL", "DP_RES", "DPF", "FDARCY", "RHO", "RE_NO", "PH"))
    ID, E_, SA, MU, TW = (wref(k, wr) for k in ("TBG_ID", "TBG_ROUGH", "SAL_PPM", "MU_W", "WHT"))
    sz = [f"${CL(5 + 2 * i)}${C_ + 2}" for i in range(6)]

    def ff(e, d, re_):                                 # Swamee-Jain, relative to the calibration friction factor
        return f"(0.25/LOG10({e}/(3.7*{d})+5.74/({re_})^0.9)^2/{F_})"

    def salt(x):
        s1 = f"(MAX(0,{x})/10000)"
        s0, tw = f"({SA}/10000)", f"IF(N({TW})>0,{TW},60)"
        rr = f"({rho_std(s1)}*{rho_t(tw, s1)}/({rho_std(s0)}*{rho_t(tw, s0)}))"
        return f"{DP}+{PH}*({rr}-1)+{DF}-{DF}*{ff(E_, ID, f'{RE_}*{rr}')}*{rr}"

    def tube(d):
        return f"{DP}+{DF}-{DF}*{ff(E_, d, f'{RE_}*{ID}/{d}')}*({ID}/{d})^5"

    dens = [f"{DP}+{sz[0]}", f"{DP}-{sz[0]}", f"{DP}-{RH}/144*{sz[1]}", f"{DP}+{RH}/144*{sz[1]}",
            tube(f"({ID}-{sz[2]})"), tube(f"({ID}+{sz[2]})"),
            f"{DP}+{DF}-{DF}*{ff(f'({E_}/{sz[3]})', ID, RE_)}", f"{DP}+{DF}-{DF}*{ff(f'({E_}*{sz[3]})', ID, RE_)}",
            salt(f"{SA}-{sz[4]}"), salt(f"{SA}+{sz[4]}"),
            f"{DP}+{DF}-{DF}*{ff(E_, ID, f'{RE_}*{MU}/({MU}-{sz[5]})')}", f"{DP}+{DF}-{DF}*{ff(E_, ID, f'{RE_}*{MU}/({MU}+{sz[5]})')}"]
    put(wi, r, 1, f"={wref('WELL', wr)}", F_LINK)
    put(wi, r, 2, f"={II}", F_LINK, "0.00")
    put(wi, r, 3, f"={DP}", F_LINK, "0")
    put(wi, r, 4, f"={cref('PWF_TEST', cr)}", F_LINK, "#,##0")
    for j, d in enumerate(dens):
        put(wi, r, 5 + j, f'=IF(ISNUMBER($B{r}),IFERROR(IF(({d})<=0,"impossible",{q}/({d})/$B{r}-1),"check size"),"")', F_CALC, "+0%;-0%;0%").alignment = Alignment(horizontal="right")
    rng = f"E{r}:P{r}"
    big = f"MAX(MAX({rng}),-MIN({rng}))"
    pos = f'IFERROR(MATCH("impossible",{rng},0),IFERROR(MATCH({big},{rng},0),MATCH(-{big},{rng},0)))'
    put(wi, r, 17, f'=IF(ISNUMBER($B{r}),INDEX($A${K_ - 8}:$A${K_ - 3},INT(({pos}+1)/2)),"")', F_CALC).alignment = Alignment(indent=1)
_cr = f"E{C0}:P{C1}"
chip(wi, _cr, "impossible", BAD)
chip_if(wi, _cr, f"AND(ISNUMBER(E{C0}),ABS(N(E{C0}))>=0.2)", SERIOUS)
chip_if(wi, _cr, f"AND(ISNUMBER(E{C0}),ABS(N(E{C0}))>=0.1)", WARN)
note(wi, f"A{C1 + 1}", "Amber = II moves 10 % or more, orange = 20 % or more. 'impossible' = with that input the well could not have taken the measured rate at the measured IWHP. "
                       "Highest possible Pres = Pwf at the test point: a reservoir pressure above it contradicts the measurement.")

heading(wi, T_0, "3.  Ranked for the selected well", 1, WW)
put(wi, T_0 + 1, 1, "Well (from Control!C18)", F_CALC)
put(wi, T_0 + 1, 2, "=Control!$C$18", F_LINK).alignment = CTR
for j, h in enumerate(("Input", "if lower", "if higher"), 1):
    hdr(wi, T_0 + 2, j, h)
U0 = K_ - 8                                            # unsorted copy (working rows)
for i, (nm, u, v, f_) in enumerate(INP):
    r, u_ = T_0 + 3 + i, U0 + i
    row_ = f"MATCH($B${T_0 + 1},$A${C0}:$A${C1},0)"
    put(wi, u_, 1, nm, F_N)
    for j in (0, 1):
        col_ = CL(5 + 2 * i + j)
        put(wi, u_, 2 + j, f'=IFERROR(INDEX({col_}${C0}:{col_}${C1},{row_}),"")', F_N, "+0%;-0%;0%")
    put(wi, u_, 4, f'=IF(COUNTIF(B{u_}:C{u_},"impossible")>0,99,MAX(MAX(B{u_}:C{u_}),-MIN(B{u_}:C{u_})))-ROW()/1000000', F_N, "0.000")
    pick = f"MATCH(LARGE($D${U0}:$D${U0 + 5},{i + 1}),$D${U0}:$D${U0 + 5},0)"
    put(wi, r, 1, f"=INDEX($A${U0}:$A${U0 + 5},{pick})", F_CALC)
    for j in (2, 3):
        put(wi, r, j, f"=INDEX(${CL(j)}${U0}:${CL(j)}${U0 + 5},{pick})", F_CALC, "+0%;-0%;0%").alignment = Alignment(horizontal="right")
bar_chart(wi, "Change of II when one input is wrong", f"E{T_0 + 1}", Reference(wi, min_col=1, min_row=T_0 + 3, max_row=T_0 + 8),
          [(Reference(wi, min_col=2, min_row=T_0 + 2, max_row=T_0 + 8), "257DE0"), (Reference(wi, min_col=3, min_row=T_0 + 2, max_row=T_0 + 8), "F47230")],
          "Change of II", "0%", horizontal=True, w=20, h=7.5)
note(wi, f"A{U0 - 1}", "Working rows for the ranking above")

heading(wi, K_, "Working: friction corrected three times (feeds table 1)", 1, WW)
group(wi, K_ + 1, 1, 1, "")
for c1, c2, t in ((2, 8, "Rate, friction corrected twice (bbl/d)"), (9, 15, "Friction coefficient at that rate"), (16, 17, "Final rate (bbl/d)")):
    group(wi, K_ + 1, c1, c2, t)
hdr(wi, K_ + 3, 1, "IWHP (psig)")
for j in range(7):
    v = f"={CL(4 + j)}$9" if j < 5 else ("=$B$5" if j == 5 else "=$B$5+$B$6")
    for c_ in (2 + j, 9 + j):
        hdr(wi, K_ + 3, c_, v).number_format = "0"
for c_, v in ((16, "=$B$5"), (17, "=$B$5+$B$6")):
    hdr(wi, K_ + 3, c_, v).number_format = "0"
wi.freeze_panes = "B4"
finish(wi)

# ================================================================ SRIT_Data / SRIT_Analysis
# Step-rate injectivity tests. SRIT_Data: one row per approved step (A:I typed or pasted, the rest are formulas and macro results).
# SRIT_Analysis: a straight line Pwf = Pres + rate / II through the steps of each test gives II AND reservoir pressure.
# Macro RunSRIT finds rows and columns by the grey keys (SD_* and ST_*).
NSR, NST, NSP = 2400, 400, 8                           # step rows, tests, steps shown for the selected test
sd = wb.create_sheet("SRIT_Data")
sa = wb.create_sheet("SRIT_Analysis")
SDC = [("SD_WELL", "Well", 10, None), ("SD_DATE", "Test date", 13, "dd-mmm-yyyy"), ("SD_STEP", "Step", 7, "0"), ("SD_RATE", "Rate (bbl/d)", 11, "#,##0"),
       ("SD_WHP", "IWHP (psig)", 10, "0"), ("SD_WHT", "Injection temp (degF)", 11, "0"), ("SD_BHP", "Downhole gauge (psig), optional", 14, "#,##0"),
       ("SD_USE", "Use step? (Y/N)", 9, None), ("SD_NOTE", "Note", 34, None), ("SD_GTVD", "Gauge TVD (ft), empty = at mid-perf", 11, "#,##0"),
       ("SD_TEST", "Test no.", 8, "0"), ("SD_DPF", "Friction (psi)", 9, "0.0"), ("SD_PWF", "BHP (psig)", 10, "#,##0"), ("SD_DIFF", "Calculated minus gauge (psi)", 12, "+0.0;-0.0;0.0"),
       ("SD_LINE", "Line through the lower steps (psig)", 13, "#,##0"), ("SD_RES", "Against that line (psi)", 11, "+0;-0;0"), ("SD_STATUS", "Status", 16, None),
       ("SD_USED", "IWHP used", 10, "0"), ("SD_Q_NOW", "Rate, today's model", 11, "#,##0"), ("SD_B_NOW", "BHP, today's model", 11, "#,##0"),
       ("SD_Q_SRIT", "Rate, SRIT model", 11, "#,##0"), ("SD_B_SRIT", "BHP, SRIT model", 11, "#,##0"),
       ("SD_E_NOW", "Error, today's model", 11, "+0.0%;-0.0%;0.0%"), ("SD_E_SRIT", "Error, SRIT model", 11, "+0.0%;-0.0%;0.0%"),
       ("SD_WR", "Well row", 8, "0"), ("SD_OK", "Counts", 8, "0"), ("SD_Q2", "q2", 11, "0.00E+00"), ("SD_QP", "q x P", 11, "0.00E+00"), ("SD_P2", "P2", 11, "0.00E+00"),
       ("SD_NP", "Lower steps", 8, "0"), ("SD_SL", "Their slope", 10, "0.00000"), ("SD_BRK", "1 / rate if below", 10, "0.00E+00"), ("SD_ORD", "Order", 10, "0"),
       ("SD_GMID", "Gauge at mid-perf (psig)", 11, "#,##0"), ("SD_FB0", "PROSPER BHP at the measured rate, roughness now", 13, "#,##0"), ("SD_FB1", "PROSPER BHP, roughness that fits", 13, "#,##0"),
       ("SD_FX", "Calculated friction to the gauge", 11, "0.0"), ("SD_FY", "IWHP + head - gauge", 11, "0.0"), ("SD_FN", "1 / points of the test", 9, "0.00"), ("SD_FXC", "Friction less test average", 11, "0.0"), ("SD_FYC", "Same for the measured", 11, "0.0"),
       ("SD_FXX", "x x", 10, "0.00E+00"), ("SD_FXY", "x y", 10, "0.00E+00"), ("SD_FYY", "y y", 10, "0.00E+00"), ("SD_FPX", "x friction", 10, "0.00E+00"), ("SD_FP0", "x PROSPER now", 10, "0.00E+00"), ("SD_FP1", "x PROSPER fits", 10, "0.00E+00"), ("SD_FO", "Order in the well", 9, "0"),
       ("SD_PH", "Head at the step's temperature (psi)", 12, "#,##0.0")]
SC = {k: CL(i) for i, (k, *_r) in enumerate(SDC, 1)}
D0_, D1_ = 6, 5 + NSR


def sr(key):
    return f"SRIT_Data!${SC[key]}${D0_}:${SC[key]}${D1_}"


def sl(key):                                          # same range, used on SRIT_Data itself
    return f"${SC[key]}${D0_}:${SC[key]}${D1_}"


STC = [("ST_WELL", "Well", None), ("ST_DATE", "Test date", "dd-mmm-yyyy"), ("ST_NO", "Test no.", "0"), ("ST_RESULT", "Result", None), ("ST_N", "Steps used", "0"),
       ("ST_NFIT", "Steps on the line", "0"), ("ST_II", "II (bbl/d/psi)", "0.0"), ("ST_IIPM", "\u00b1 (95 %)", "0.0"), ("ST_PRES", "Reservoir pressure (psig)", "#,##0"),
       ("ST_PRPM", "\u00b1 (95 %)", "0"), ("ST_MISS", "Typical miss of the line (psi)", "0.0"), ("ST_FS", "Friction part of the pressure rise", "0%"), ("ST_QMAX", "Highest rate (bbl/d)", "#,##0"),
       ("ST_FLO", "Fracture opened above BHP (psig)", "#,##0"), ("ST_FHI", "and below BHP (psig)", "#,##0"), ("ST_FWHP", "Highest IWHP without opening (psig)", "0"),
       ("ST_FGR", "Gradient at that BHP (psi/ft)", "0.000"), ("ST_GAUGE", "Calculated minus gauge BHP (psi)", "+0.0;-0.0;0.0"), ("ST_LATEST", "Latest of the well?", None),
       ("ST_DATA", "Data", None), ("ST_STATE", "PROSPER run", None), ("ST_E_NOW", "Typical error, today's model", "0.0%"), ("ST_E_SRIT", "Typical error, SRIT model", "0.0%"),
       ("ST_RUN", "Run result", None), ("ST_TIME", "Run time", "dd-mmm-yyyy hh:mm"), ("ST_PI", "PI of today's model", "0.000"), ("ST_SIG", "Model at the run", None), ("ST_SIGNOW", "Model now", None),
       ("ST_OKD", "Date if usable", "0"), ("ST_BRK", "1 / opening rate", "0.00E+00"), ("ST_SX", "Sum q", "0.00E+00"), ("ST_SY", "Sum P", "0.00E+00"), ("ST_SXX", "Sum q2", "0.00E+00"),
       ("ST_SXY", "Sum qP", "0.00E+00"), ("ST_SYY", "Sum P2", "0.00E+00"), ("ST_SLOPE", "Slope", "0.00000"), ("ST_SE", "Scatter", "0.00"), ("ST_SEQ", "Well and order", "0")]
TC = {k: CL(i) for i, (k, *_r) in enumerate(STC, 1)}
SW = 19                                               # width of the visible part of SRIT_Analysis
W_ = 24                                               # section 1: by well
W0, W1 = W_ + 3, W_ + 2 + NW
TT = W1 + 4                                           # section 2: all tests
TK, T0 = TT + 3, TT + 4
T1 = T0 + NST - 1


def tr(key):
    return f"SRIT_Analysis!${TC[key]}${T0}:${TC[key]}${T1}"


def tl(key):
    return f"${TC[key]}${T0}:${TC[key]}${T1}"


# ---------------------------------------------------------------- SRIT_Data
band(sd, "SRIT data  \u00b7  one row per approved step", len(SDC))
note(sd, "A2", "Type or paste into columns A to J only; the rest fills itself. Steps of one well that are at most 7 days apart form one test (SRIT_Analysis!B10). Use the stabilised value of each step; rows with rate 0 are not used. Water injectors only (CO2 wells: AG_SRIT_Data). Surface readings only? Leave columns G and J empty.")
note(sd, "A3", "The rows marked EXAMPLE are not RLIC data: clear them (A to J) before you enter real tests.")
for c1, c2, t in ((11, 17, "Calculated"), (18, 24, "PROSPER (macro 'SRIT in PROSPER')"), (25, 33, "Working columns"), (34, 36, "Gauge and friction (macro 'Friction in PROSPER')"), (37, 49, "Working columns, friction match")):
    group(sd, 3, c1, c2, t)
for j, (k, h, w, f_) in enumerate(SDC, 1):
    hdr(sd, 4, j, h, w)
    c = sd.cell(5, j, k)
    c.font, c.fill, c.alignment = F_KEY, FILL_KEY, Alignment(horizontal="center")
sd.row_dimensions[4].height = 58
_ex1 = [(3000, 180, 92), (4500, 260, 93), (6000, 345, 94), (7500, 450, 95), (8500, 525, 96)]          # the illustrative XX-1 steps from the project brief
_ex2 = [(3200, 205, 90), (4700, 302, 91), (6300, 404, 92), (7800, 502, 92), (9900, 560, 93)]          # made up here: the last step shows an opening fracture
_ex = [("XX-1", dt.date(2026, 11, 10), i + 1, q, p, t, "EXAMPLE - illustrative steps") for i, (q, p, t) in enumerate(_ex1)] + \
      [("XX-1", dt.date(2026, 5, 12), i + 1, q, p, t, "EXAMPLE - made up, opens a fracture") for i, (q, p, t) in enumerate(_ex2)]
_wx = lambda key: f"INDEX(Wells!${CL(WK[key])}$6:${CL(WK[key])}${LASTW}"
_fromx = lambda key: f"INDEX(Friction_Match!$C$13:$C${12 + NW}"      # 'Use tests since' of each well (same order as Wells)
_cx = lambda key: f"INDEX(Calibration!${CL(CK[key])}$6:${CL(CK[key])}${LASTC}"
for r in range(D0_, D1_ + 1):
    V = {k: f"${a}{r}" for k, a in SC.items()}
    ex = _ex[r - D0_] if r - D0_ < len(_ex) else None
    vals = dict(zip(("SD_WELL", "SD_DATE", "SD_STEP", "SD_RATE", "SD_WHP", "SD_WHT"), ex[:6]), SD_USE="Y", SD_NOTE=ex[6]) if ex else {}
    for k, h, w, f_ in SDC[:10]:
        c = put(sd, r, 1 + [x[0] for x in SDC].index(k), vals.get(k), F_IN, f_, border=ROWLINE)
        if k in ("SD_WELL", "SD_DATE", "SD_STEP", "SD_USE"):
            c.alignment = Alignment(horizontal="center")
    wr = V["SD_WR"]
    x_ = lambda f, key: f"{f(key)},{wr})"
    ID, RH, PHx, TW, S_ = x_(_wx, "TBG_ID"), x_(_cx, "RHO"), x_(_cx, "PH"), x_(_wx, "WHT"), f'({x_(_wx, "SAL_PPM")}/10000)'
    vel = f"({V['SD_RATE']}*5.615/86400/(PI()/4*({ID}/12)^2))"
    re_ = f"(1488*{RH}*{vel}*({ID}/12)/{x_(_wx, 'MU_W')})"
    good = f"{V['SD_OK']}=1"
    same = f"{sl('SD_TEST')},{V['SD_TEST']},{sl('SD_OK')},1,{sl('SD_RATE')},\"<\"&({V['SD_RATE']}-0.001)"      # "<"&rate is text of 15 digits: a long rate must not count itself
    up = r - 1                                        # rows above, from the key row (text there is ignored)
    T_ = SC["SD_TEST"]
    # last step above of the same well, not more than SRIT_Analysis!B10 days away (one step a day is usual); LOOKUP skips the #DIV/0! of the others
    prev = f'LOOKUP(2,1/(($A$5:$A{up}={V["SD_WELL"]})*ISNUMBER(${T_}$5:${T_}{up})*(ABS(INT($B$5:$B{up})-INT({V["SD_DATE"]}))<=N(SRIT_Analysis!$B$10))),${T_}$5:${T_}{up})'
    shut = f'AND(ISNUMBER({V["SD_RATE"]}),N({V["SD_RATE"]})=0)'
    F = {
        "SD_TEST": f'=IF(AND({V["SD_WELL"]}<>"",ISNUMBER({V["SD_DATE"]}),NOT({shut})),IFERROR({prev},MAX(${T_}$5:${T_}{up})+1),"")',
        "SD_WR": f'=IF({V["SD_WELL"]}="","",IFERROR(IF(ISNUMBER({_cx("RHO")},MATCH({V["SD_WELL"]},Wells!$B$6:$B${LASTW},0))),MATCH({V["SD_WELL"]},Wells!$B$6:$B${LASTW},0),""),""))',
        "SD_DPF": f'=IF(AND(ISNUMBER({wr}),ISNUMBER({V["SD_RATE"]})),IF({V["SD_RATE"]}>0,{x_(_wx, "FRIC_MULT")}*0.25/LOG10({x_(_wx, "TBG_ROUGH")}/(3.7*{ID})+5.74/{re_}^0.9)^2'
                  f'*({x_(_wx, "MD_PERF")}/({ID}/12))*{RH}*{vel}^2/(2*32.174)/144,""),"")',
        "SD_PWF": f'=IF(ISNUMBER({V["SD_DPF"]}),IF(ISNUMBER({V["SD_GMID"]}),{V["SD_GMID"]},IF(ISNUMBER({V["SD_WHP"]}),{V["SD_WHP"]}+{V["SD_PH"]}-{V["SD_DPF"]},"")),"")',
        # head of this step: the calibration head moved to the temperature typed for the step and to its IWHP
        "SD_PH": f'=IF(ISNUMBER({wr}),{PHx}*IF(ISNUMBER({V["SD_WHT"]}),{rho_t(V["SD_WHT"], S_)}/IF(N({TW})>0,{rho_t(TW, S_)},1),1)*IF(ISNUMBER({V["SD_WHP"]}),(1+0.000003*({V["SD_WHP"]}+0.217*{x_(_wx, "TVD_PERF")}))/(1+0.000003*(N({x_(_cx, "TEST_WHP")})+0.217*{x_(_wx, "TVD_PERF")})),1),"")',
        "SD_DIFF": f'=IF(AND(ISNUMBER({V["SD_DPF"]}),ISNUMBER({V["SD_GMID"]}),ISNUMBER({V["SD_WHP"]})),{V["SD_WHP"]}+{V["SD_PH"]}-{V["SD_DPF"]}-{V["SD_GMID"]},"")',
        # gauge hung higher than mid-perf: add the head and take off the friction of the piece below it
        "SD_GMID": f'=IF(AND(ISNUMBER({V["SD_DPF"]}),ISNUMBER({V["SD_BHP"]})),{V["SD_BHP"]}+IF(ISNUMBER({V["SD_GTVD"]}),({V["SD_PH"]}-{V["SD_DPF"]})*(1-{V["SD_GTVD"]}/{x_(_wx, "TVD_PERF")}),0),"")',
        "SD_FX": f'=IF(AND({good},ISNUMBER({V["SD_DIFF"]}),LEFT({V["SD_NOTE"]},7)<>"EXAMPLE"),IF({V["SD_DATE"]}>=N({x_(_fromx, "")}),{V["SD_DPF"]}*IF(ISNUMBER({V["SD_GTVD"]}),{V["SD_GTVD"]}/{x_(_wx, "TVD_PERF")},1),""),"")',
        "SD_FY": f'=IF(ISNUMBER({V["SD_FX"]}),{V["SD_DIFF"]}+{V["SD_FX"]},"")',
        "SD_FN": f'=IF(ISNUMBER({V["SD_FX"]}),1/COUNTIFS({sl("SD_TEST")},{V["SD_TEST"]},{sl("SD_FX")},">0"),"")',
        "SD_FXC": f'=IF(ISNUMBER({V["SD_FX"]}),{V["SD_FX"]}-AVERAGEIFS({sl("SD_FX")},{sl("SD_TEST")},{V["SD_TEST"]}),"")',
        "SD_FYC": f'=IF(ISNUMBER({V["SD_FX"]}),{V["SD_FY"]}-AVERAGEIFS({sl("SD_FY")},{sl("SD_TEST")},{V["SD_TEST"]}),"")',
        "SD_FXX": f'=IF(ISNUMBER({V["SD_FXC"]}),{V["SD_FXC"]}^2,"")', "SD_FXY": f'=IF(ISNUMBER({V["SD_FXC"]}),{V["SD_FXC"]}*{V["SD_FYC"]},"")', "SD_FYY": f'=IF(ISNUMBER({V["SD_FYC"]}),{V["SD_FYC"]}^2,"")',
        "SD_FPX": f'=IF(AND(ISNUMBER({V["SD_FXC"]}),ISNUMBER({V["SD_FB0"]})),{V["SD_FXC"]}*{V["SD_DPF"]},"")',
        "SD_FP0": f'=IF(AND(ISNUMBER({V["SD_FXC"]}),ISNUMBER({V["SD_FB0"]})),{V["SD_FXC"]}*({V["SD_WHP"]}+{V["SD_PH"]}-{V["SD_FB0"]}),"")',
        "SD_FP1": f'=IF(AND(ISNUMBER({V["SD_FXC"]}),ISNUMBER({V["SD_FB1"]})),{V["SD_FXC"]}*({V["SD_WHP"]}+{V["SD_PH"]}-{V["SD_FB1"]}),"")',
        "SD_FO": f'=IF(ISNUMBER({V["SD_FX"]}),{wr}*1000+COUNTIFS($A$5:$A{up},{V["SD_WELL"]},{"$" + SC["SD_FX"]}$5:{"$" + SC["SD_FX"]}{up},">0")+1,"")',
        "SD_OK": f'=IF(AND(ISNUMBER({V["SD_TEST"]}),ISNUMBER({V["SD_PWF"]})),IF(AND(UPPER({V["SD_USE"]})<>"N",{V["SD_TEST"]}<={NST}),1,0),0)',
        "SD_Q2": f'=IF({good},{V["SD_RATE"]}^2,"")', "SD_QP": f'=IF({good},{V["SD_RATE"]}*{V["SD_PWF"]},"")', "SD_P2": f'=IF({good},{V["SD_PWF"]}^2,"")',
        "SD_NP": f'=IF({good},COUNTIFS({same}),"")',
        "SD_SL": f'=IF(N({V["SD_NP"]})>=3,({V["SD_NP"]}*SUMIFS({sl("SD_QP")},{same})-SUMIFS({sl("SD_RATE")},{same})*SUMIFS({sl("SD_PWF")},{same}))'
                 f'/({V["SD_NP"]}*SUMIFS({sl("SD_Q2")},{same})-SUMIFS({sl("SD_RATE")},{same})^2),"")',
        "SD_LINE": f'=IF(ISNUMBER({V["SD_SL"]}),SUMIFS({sl("SD_PWF")},{same})/{V["SD_NP"]}+{V["SD_SL"]}*({V["SD_RATE"]}-SUMIFS({sl("SD_RATE")},{same})/{V["SD_NP"]}),"")',
        "SD_RES": f'=IF(ISNUMBER({V["SD_LINE"]}),{V["SD_PWF"]}-{V["SD_LINE"]},"")',
        "SD_BRK": f'=IF(ISNUMBER({V["SD_RES"]}),IF({V["SD_RES"]}<-SRIT_Analysis!$B$5,1/{V["SD_RATE"]},0),0)',
        "SD_STATUS": f'=IF(COUNTA($A{r}:$G{r})=0,"",IF({shut},"shut-in",IF(NOT(AND(ISNUMBER({V["SD_TEST"]}),ISNUMBER({V["SD_PWF"]}))),"CHECK ROW",IF({V["SD_TEST"]}>{NST},"CHECK ROW",IF({V["SD_OK"]}=0,"not used",'
                     f'IF({V["SD_RATE"]}*INDEX({tr("ST_BRK")},{V["SD_TEST"]})>=0.9999,"above fracture","fit"))))))',
        "SD_ORD": f'=IF({good},{V["SD_TEST"]}*100+{V["SD_NP"]}+COUNTIFS(${T_}$5:${T_}{up},{V["SD_TEST"]},${SC["SD_OK"]}$5:${SC["SD_OK"]}{up},1,$D$5:$D{up},">="&({V["SD_RATE"]}-0.001),$D$5:$D{up},"<="&({V["SD_RATE"]}+0.001))+1,"")',
    }
    for a, b in (("SD_E_NOW", "SD_Q_NOW"), ("SD_E_SRIT", "SD_Q_SRIT")):
        F[a] = f'=IF(AND({good},ISNUMBER({V[b]}),ISNUMBER({V["SD_USED"]})),IF(ABS({V["SD_USED"]}-N({V["SD_WHP"]}))<0.001,{V[b]}/{V["SD_RATE"]}-1,""),"")'
    for j, (k, h, w, f_) in enumerate(SDC, 1):
        if j > 10:
            c = put(sd, r, j, F.get(k), F_LINK if k not in F else F_N if j > 24 and k != "SD_GMID" else F_CALC, f_, border=ROWLINE)
            if k in ("SD_TEST", "SD_STATUS"):
                c.alignment = Alignment(horizontal="center")
for col_, lst in (("A", f"=Wells!$B$6:$B${5 + NW}"), ("H", '"Y,N"')):
    d_ = DataValidation(type="list", formula1=lst, allow_blank=True)
    sd.add_data_validation(d_)
    d_.add(f"{col_}{D0_}:{col_}{D1_}")
_q = f"{SC['SD_STATUS']}{D0_}:{SC['SD_STATUS']}{D1_}"
for v_, st_ in (("fit", GOOD), ("above fracture", SERIOUS), ("not used", NEUTRAL), ("shut-in", NEUTRAL), ("CHECK ROW", BAD)):
    chip(sd, _q, v_, st_)
chip_if(sd, f"I{D0_}:I{D1_}", f'LEFT(I{D0_},7)="EXAMPLE"', WARN)
sd.freeze_panes = f"D{D0_}"
finish(sd, 90)

# ---------------------------------------------------------------- SRIT_Analysis
band(sa, "SRIT analysis  \u00b7  injectivity and reservoir pressure from step-rate tests", SW)
note(sa, "A2", "Each test: straight line BHP = reservoir pressure + rate / II through its steps. One test point can never separate the two; several rates can. "
               "It holds only if every step was stabilised and lasted about the same time.")
for c_ in range(1, len(STC) + 1):
    sa.column_dimensions[CL(c_)].width = 12
sa.column_dimensions["A"].width = 47
sa.column_dimensions["D"].width = 16
sa.column_dimensions["S"].width = 46
sa.column_dimensions["T"].width = 14
sa.column_dimensions[TC["ST_RUN"]].width = 34
sa.column_dimensions[TC["ST_TIME"]].width = 18
hdr(sa, 4, 1, "Settings")
hdr(sa, 4, 2, "Value")
for r, lab, v, fm, fl in ((5, "Fracture flag: BHP below the line by more than (psi)", 25, "0", FILL_ASSUME), (6, "Reservoir pressure is good if known within \u00b1 (psi)", 50, "0", FILL_ASSUME),
                          (7, "Compare rates at IWHP (psig)", 600, "0", FILL_IN), (8, "Tests to run in PROSPER (LATEST / ALL)", "LATEST", None, FILL_IN)):
    put(sa, r, 1, lab, F_CALC)
    put(sa, r, 2, v, F_IN, fm, fl).alignment = CTR
put(sa, 10, 1, "Steps at most this many days apart = one test", F_CALC)
put(sa, 10, 2, 7, F_IN, "0", FILL_ASSUME).alignment = CTR
put(sa, 11, 1, "Not used when friction is more than this part of the rise", F_CALC)
put(sa, 11, 2, .5, F_IN, "0%", FILL_ASSUME).alignment = CTR
put(sa, 9, 1, "Test shown on the right (type a test no. to change)", F_CALC)
put(sa, 9, 2, f'=IFERROR(INDEX($T${W0}:$T${W1},MATCH(Control!$C$18,$A${W0}:$A${W1},0)),0)', F_LINK, "0", FILL_IN).alignment = CTR
d_ = DataValidation(type="list", formula1='"LATEST,ALL"')
sa.add_data_validation(d_)
d_.add("B8")
note(sa, "A16", "GOOD = reservoir pressure known within B6 and II within \u00b1 50 %. Otherwise WEAK.")
note(sa, "A12", "Limits: a fracture that opens within the first three steps cannot be seen.")
note(sa, "A13", "PROSPER's PI model is a straight line too, so it is judged on the 'fit' steps only.")
note(sa, "A14", "Surface readings only: friction is calculated from the tubing ID on Wells, not measured.")
note(sa, "A15", "Where it is half of the pressure rise (column L of table 2), a 20 % friction error moves II by 25 %.")
# selected test
for j, h in enumerate(("Step (by rate)", "Rate (bbl/d)", "IWHP (psig)", "BHP (psig)", "Line (psig)", "Miss (psi)", "PROSPER, today", "PROSPER, SRIT", "Status"), 4):
    hdr(sa, 4, j, h)
sa.row_dimensions[4].height = 30
_t = "$B$9"
for i in range(NSP):
    r = 5 + i
    m_ = f"MATCH({_t}*100+{i + 1},{sr('SD_ORD')},0)"
    sp = lambda key: f"INDEX({sr(key)},{m_})"
    tx = lambda key: f"INDEX({tl(key)},{_t})"
    put(sa, r, 4, f'=IF(ISNUMBER({m_}),"Step {i + 1}","")', F_CALC).alignment = CTR
    has = f'ISNUMBER({m_})'
    put(sa, r, 5, f'=IF({has},{sp("SD_RATE")},"")', F_CALC, "#,##0")
    put(sa, r, 6, f'=IF({has},IF(ISNUMBER({sp("SD_WHP")}),{sp("SD_WHP")},""),"")', F_CALC, "0")
    put(sa, r, 7, f'=IF({has},{sp("SD_PWF")},"")', F_CALC, "#,##0")
    put(sa, r, 8, f'=IF({has},IF(ISNUMBER({tx("ST_II")}),{tx("ST_PRES")}+E{r}/{tx("ST_II")},""),"")', F_CALC, "#,##0")
    put(sa, r, 9, f'=IF(AND(ISNUMBER(G{r}),ISNUMBER(H{r})),G{r}-H{r},"")', F_CALC, "+0;-0;0")
    for c_, e_, q_ in ((10, "SD_E_NOW", "SD_Q_NOW"), (11, "SD_E_SRIT", "SD_Q_SRIT")):
        put(sa, r, c_, f'=IF({has},IF(AND({tx("ST_STATE")}="OK",ISNUMBER({sp(e_)})),{sp(q_)},""),"")', F_CALC, "#,##0")
    put(sa, r, 12, f'=IF({has},{sp("SD_STATUS")},"")', F_CALC).alignment = CTR
for v_, st_ in (("fit", GOOD), ("above fracture", SERIOUS)):
    chip(sa, f"L5:L{4 + NSP}", v_, st_)
put(sa, 13, 4, f'=IF(N({_t})>0,IFERROR(INDEX({tl("ST_WELL")},{_t})&", test "&{_t}&" of "&MAX({sr("SD_TEST")})&": reservoir pressure "&FIXED(INDEX({tl("ST_PRES")},{_t}),0)&" \u00b1 "&ROUND(INDEX({tl("ST_PRPM")},{_t}),0)'
               f'&" psig, II "&ROUND(INDEX({tl("ST_II")},{_t}),1)&" \u00b1 "&ROUND(INDEX({tl("ST_IIPM")},{_t}),1),"This test has no result"),"No test for the selected well")', F_B, border=NOB)

heading(sa, W_, "1.  By well: latest usable test, and what it means for the model", 1, SW)
for c1, c2, t in ((1, 4, ""), (5, 8, "Latest test"), (9, 11, "Against the test before"), (12, 14, "Model today"), (15, 17, "Rate at the IWHP in B7 (bbl/d)"), (18, 19, "")):
    group(sa, W_ + 1, c1, c2, t)
for j, h in enumerate(("Well", "Usable tests", "Latest test", "Result", "II (bbl/d/psi)", "\u00b1 (95 %)", "Reservoir pressure (psig)", "\u00b1 (95 %)", "II before", "II change",
                       "Clear change?", "Wells!PRES (psig)", "SRIT minus Wells!PRES (psi)", "II today", "SRIT model", "Today's model", "Difference", "Highest IWHP without opening", "What to do"), 1):
    hdr(sa, W_ + 2, j, h)
hdr(sa, W_ + 2, 20, "Test no.")
hdr(sa, W_ + 2, 21, "Working: date of the test before")
group(sa, W_ + 1, 20, 21, "")
sa.row_dimensions[W_ + 2].height = 44
for n, w in enumerate(water_wells):
    r, cr, wr = W0 + n, CROW[w], WROW[w]
    a = f"({tl('ST_WELL')}=$A{r})"
    L_ = f"$T{r}"
    tx = lambda key: f"INDEX({tl(key)},{L_})"
    has = f"N({L_})>0"
    put(sa, r, 1, f"={wref('WELL', wr)}", F_LINK)
    put(sa, r, 20, f"=SUMPRODUCT({a}*({tl('ST_LATEST')}=\"YES\")*{tl('ST_NO')})", F_N, "0")
    put(sa, r, 2, f"=SUMPRODUCT({a}*({tl('ST_OKD')}>0))", F_CALC, "0").alignment = CTR
    put(sa, r, 3, f'=IF({has},{tx("ST_DATE")},"")', F_CALC, "dd-mmm-yyyy")
    put(sa, r, 4, f'=IF({has},IF({tx("ST_DATA")}="EXAMPLE","EXAMPLE",{tx("ST_RESULT")}),IF(COUNTIF({tl("ST_WELL")},$A{r})>0,"NONE USABLE","NO TEST"))', F_CALC).alignment = CTR
    for c_, key, fm in ((5, "ST_II", "0.0"), (6, "ST_IIPM", "0.0"), (7, "ST_PRES", "#,##0"), (8, "ST_PRPM", "0")):
        put(sa, r, c_, f'=IF({has},{tx(key)},"")', F_CALC, fm)
    pd_ = f"SUMPRODUCT(MAX({a}*({tl('ST_OKD')}<N({tx('ST_OKD')}))*{tl('ST_OKD')}))"
    pr_ = f"SUMPRODUCT({a}*({tl('ST_OKD')}=$U{r})*{tl('ST_NO')})"
    put(sa, r, 21, f"=IF({has},{pd_},0)", F_N, "0")
    put(sa, r, 9, f'=IF($U{r}>0,INDEX({tl("ST_II")},{pr_}),"")', F_CALC, "0.0")
    put(sa, r, 10, f'=IF(ISNUMBER(I{r}),E{r}/I{r}-1,"")', F_CALC, "+0%;-0%;0%")
    put(sa, r, 11, f'=IF(ISNUMBER(I{r}),IF(AND(ISNUMBER(F{r}),ISNUMBER(INDEX({tl("ST_IIPM")},{pr_}))),IF(ABS(E{r}-I{r})>SQRT(F{r}^2+INDEX({tl("ST_IIPM")},{pr_})^2),"YES","no"),""),"")', F_CALC).alignment = CTR
    put(sa, r, 12, f"={wref('PRES', wr)}", F_LINK, "#,##0")
    put(sa, r, 13, f'=IF(ISNUMBER(G{r}),G{r}-L{r},"")', F_CALC, "+#,##0;-#,##0;0")
    put(sa, r, 14, f"={cref('II_CAL', cr)}", F_LINK, "0.0")
    PH, KF = cref("PH", cr), cref("KFRIC", cr)
    put(sa, r, 15, f'=IF(AND(ISNUMBER(E{r}),ISNUMBER({KF})),{model_rate_at(f"E{r}", cr, wr, f"($B$7+{PH}-G{r})")},"")', F_CALC, "#,##0")
    put(sa, r, 16, f'=IF(AND(ISNUMBER(N{r}),ISNUMBER({KF})),{model_rate_at(f"N{r}", cr, wr, f"($B$7+{PH}-L{r})")},"")', F_CALC, "#,##0")
    put(sa, r, 17, f'=IF(AND(ISNUMBER(O{r}),ISNUMBER(P{r})),O{r}-P{r},"")', F_CALC, "+#,##0;-#,##0;0")
    put(sa, r, 18, f'=IF({has},{tx("ST_FWHP")},"")', F_CALC, "0")
    put(sa, r, 19, f'=IF(D{r}="NO TEST","",IF(D{r}="NONE USABLE",IF(COUNTIFS({tl("ST_WELL")},$A{r},{tl("ST_RESULT")},"MOSTLY FRICTION")>0,"Friction is most of the IWHP rise: check tubing ID","No straight line possible: see table 2"),IF(D{r}="EXAMPLE","Example data: replace with a real test",IF(D{r}<>"GOOD","Weak test: do not change inputs on this alone",'
                   f'IF(ABS(M{r})<=H{r},"Reservoir pressure agrees with Wells!PRES","Set Wells!PRES to "&FIXED(G{r},0)&" (now "&FIXED(L{r},0)&"), recalibrate")))))', F_CALC).alignment = Alignment(indent=1)
    sa.row_dimensions[r].height = 18
note(sa, f"A{W1 + 1}", "Orange rate = the IWHP in B7 is above the highest IWHP tested without a fracture opening, so the straight-line model no longer applies there. "
                       "'Clear change' = the II change is larger than both uncertainties together.")
chip_if(sa, f"O{W0}:O{W1}", f"AND(ISNUMBER(O{W0}),ISNUMBER(R{W0}),$B$7>N(R{W0}))", SERIOUS)
for rg in (f"D{W0}:D{W1}", f"D{T0}:D{T1}"):
    for v_, st_ in (("GOOD", GOOD), ("WEAK", WARN), ("TOO FEW STEPS", WARN), ("MOSTLY FRICTION", SERIOUS), ("NONE USABLE", SERIOUS), ("NOT POSSIBLE", BAD), ("EXAMPLE", ("E8EFFD", "1D4ED8")), ("NO TEST", NEUTRAL)):
        chip(sa, rg, v_, st_)
chip(sa, f"K{W0}:K{W1}", "YES", WARN)

heading(sa, TT, "2.  All tests", 1, SW)
for c1, c2, t in ((1, 6, "Test"), (7, 12, "Straight line through the steps"), (13, 17, "Fracture opening"), (18, 20, ""), (21, 28, "PROSPER (macro 'SRIT in PROSPER')"), (29, 38, "Working columns")):
    group(sa, TT + 1, c1, c2, t)
for j, (k, h, f_) in enumerate(STC, 1):
    hdr(sa, TT + 2, j, h)
    c = sa.cell(TK, j, k)
    c.font, c.fill, c.alignment = F_KEY, FILL_KEY, Alignment(horizontal="center")
sa.row_dimensions[TT + 2].height = 58
for n in range(NST):
    r = T0 + n
    V = {k: f"${a}{r}" for k, a in TC.items()}
    k_ = V["ST_NO"]
    fit = f"{sr('SD_TEST')},{k_},{sr('SD_STATUS')},\"fit\""
    abv = f"{sr('SD_TEST')},{k_},{sr('SD_STATUS')},\"above fracture\""
    on = f'{V["ST_WELL"]}=""'
    nf, sx, sy, sxx, sxy, syy, b_, se = (V[x] for x in ("ST_NFIT", "ST_SX", "ST_SY", "ST_SXX", "ST_SXY", "ST_SYY", "ST_SLOPE", "ST_SE"))
    den = f"({nf}*{sxx}-{sx}^2)"
    wx = f"MATCH({V['ST_WELL']},Wells!$B$6:$B${LASTW},0)"
    F = {
        "ST_WELL": f'=IFERROR(INDEX({sr("SD_WELL")},MATCH({k_},{sr("SD_TEST")},0)),"")',
        "ST_DATE": f'=IFERROR(INT(INDEX({sr("SD_DATE")},MATCH({k_},{sr("SD_TEST")},0))),"")',
        "ST_NO": n + 1,
        "ST_N": f'=IF({on},"",COUNTIFS({sr("SD_TEST")},{k_},{sr("SD_OK")},1))',
        "ST_NFIT": f'=IF({on},"",COUNTIFS({fit}))',
        "ST_BRK": f"=SUMPRODUCT(MAX(({sr('SD_TEST')}={k_})*{sr('SD_BRK')}))",
        "ST_SX": f'=IF({on},"",SUMIFS({sr("SD_RATE")},{fit}))', "ST_SY": f'=IF({on},"",SUMIFS({sr("SD_PWF")},{fit}))', "ST_SXX": f'=IF({on},"",SUMIFS({sr("SD_Q2")},{fit}))',
        "ST_SXY": f'=IF({on},"",SUMIFS({sr("SD_QP")},{fit}))', "ST_SYY": f'=IF({on},"",SUMIFS({sr("SD_P2")},{fit}))',
        "ST_SLOPE": f'=IF({on},"",IF({nf}>=2,IF({den}>0,({nf}*{sxy}-{sx}*{sy})/{den},""),""))',
        "ST_SE": f'=IF(ISNUMBER({b_}),IF({nf}>=3,SQRT(MAX(0,{syy}-({sy}-{b_}*{sx})/{nf}*{sy}-{b_}*{sxy})/({nf}-2)),""),"")',
        "ST_II": f'=IF(AND(ISNUMBER({b_}),N({nf})>=3),IF({b_}>0,1/{b_},""),"")',
        "ST_IIPM": f'=IF(ISNUMBER({V["ST_II"]}),TINV(0.05,{nf}-2)*{se}*SQRT({nf}/{den})*{V["ST_II"]}^2,"")',
        "ST_PRES": f'=IF(ISNUMBER({V["ST_II"]}),({sy}-{b_}*{sx})/{nf},"")',
        "ST_PRPM": f'=IF(ISNUMBER({V["ST_II"]}),TINV(0.05,{nf}-2)*{se}*SQRT({sxx}/{den}),"")',
        "ST_MISS": f'=IF(ISNUMBER({V["ST_II"]}),{se},"")',
        "ST_RESULT": f'=IF({on},"",IF({nf}<3,"TOO FEW STEPS",IF(N({V["ST_FS"]})>$B$11,"MOSTLY FRICTION",IF(NOT(ISNUMBER({V["ST_II"]})),"NOT POSSIBLE",IF(AND({V["ST_PRPM"]}<=$B$6,{V["ST_IIPM"]}<=0.5*{V["ST_II"]}),"GOOD","WEAK")))))',
        "ST_GAUGE": f'=IF({on},"",IFERROR(AVERAGEIFS({sr("SD_DIFF")},{sr("SD_TEST")},{k_},{sr("SD_OK")},1),""))',
        "ST_OKD": f'=IF(OR({V["ST_RESULT"]}="GOOD",{V["ST_RESULT"]}="WEAK"),IF(AND({V["ST_DATA"]}="EXAMPLE",COUNTIFS({tl("ST_WELL")},{V["ST_WELL"]},{tl("ST_DATA")},"real")>0),0,{V["ST_DATE"]}),0)',
        "ST_SEQ": f'=IF({V["ST_OKD"]}>0,{wx}*1000+COUNTIFS({tl("ST_WELL")},{V["ST_WELL"]},{tl("ST_OKD")},">0",{tl("ST_OKD")},"<"&{V["ST_OKD"]})+1,"")',
        "ST_LATEST": f'=IF({V["ST_OKD"]}>0,IF({V["ST_OKD"]}=SUMPRODUCT(MAX(({tl("ST_WELL")}={V["ST_WELL"]})*{tl("ST_OKD")})),"YES","no"),"")',
        "ST_DATA": f'=IF({on},"",IF(COUNTIFS({sr("SD_TEST")},{k_},{sr("SD_NOTE")},"EXAMPLE*")>0,"EXAMPLE","real"))',
        "ST_SIGNOW": f'=IF(ISNUMBER({V["ST_II"]}),{_cx("CAL_SIG_NOW")},{wx})&"|PI="&{_cx("PI_PUSH")},{wx})&"|"&{_cx("PI_STATE")},{wx})&"|II="&{V["ST_II"]}&"|P="&{V["ST_PRES"]}'
                     f'&"|"&SUMIFS({sr("SD_WHP")},{sr("SD_TEST")},{k_},{sr("SD_OK")},1)&"|"&SUMIFS({sr("SD_WHT")},{sr("SD_TEST")},{k_},{sr("SD_OK")},1),"")',
        "ST_STATE": f'=IF({V["ST_RUN"]}="",IF({on},"","NOT RUN"),IF({V["ST_SIG"]}<>{V["ST_SIGNOW"]},"STALE",IF(LEFT({V["ST_RUN"]},7)="Stopped","FAILED","OK")))',
        "ST_E_NOW": f'=IF({V["ST_STATE"]}="OK",IFERROR((SUMIFS({sr("SD_E_NOW")},{fit},{sr("SD_E_NOW")},">0")-SUMIFS({sr("SD_E_NOW")},{fit},{sr("SD_E_NOW")},"<0"))/SUMPRODUCT(({sr("SD_TEST")}={k_})*({sr("SD_STATUS")}="fit")*ISNUMBER({sr("SD_E_NOW")})),""),"")',
        "ST_E_SRIT": f'=IF({V["ST_STATE"]}="OK",IFERROR((SUMIFS({sr("SD_E_SRIT")},{fit},{sr("SD_E_SRIT")},">0")-SUMIFS({sr("SD_E_SRIT")},{fit},{sr("SD_E_SRIT")},"<0"))/SUMPRODUCT(({sr("SD_TEST")}={k_})*({sr("SD_STATUS")}="fit")*ISNUMBER({sr("SD_E_SRIT")})),""),"")',
    }
    # steps in rate order: test*100 + position
    pos = lambda key, i_: f"INDEX({sr(key)},MATCH({k_}*100+{i_},{sr('SD_ORD')},0))"
    F["ST_QMAX"] = f'=IF({on},"",IF(N({V["ST_N"]})>0,{pos("SD_RATE", V["ST_N"])},""))'
    # how much of the rise from the lowest to the highest step on the line is calculated friction (no matter when a gauge gives the BHP)
    dF = f'({pos("SD_DPF", nf)}-{pos("SD_DPF", 1)})'
    rise = f'({dF}+{b_}*({pos("SD_RATE", nf)}-{pos("SD_RATE", 1)}))'
    F["ST_FS"] = f'=IF(AND(ISNUMBER({b_}),NOT(ISNUMBER({V["ST_GAUGE"]}))),IFERROR(IF({rise}>0,MIN(1,{dF}/{rise}),""),""),"")'
    opened = f'AND(N({nf})>0,N({V["ST_BRK"]})>0)'
    F["ST_FLO"] = f'=IF({opened},{pos("SD_PWF", nf)},"")'
    F["ST_FHI"] = f'=IF({opened},{pos("SD_PWF", nf + "+1")},"")'
    F["ST_FWHP"] = f'=IF(N({nf})>0,IF(ISNUMBER({pos("SD_WHP", nf)}),{pos("SD_WHP", nf)},""),"")'
    F["ST_FGR"] = f'=IF(N({nf})>0,({pos("SD_PWF", nf)}+14.7)/{_wx("TVD_PERF")},{wx}),"")'
    for j, (k, h, f_) in enumerate(STC, 1):
        c = put(sa, r, j, F.get(k), F_LINK if k not in F else F_N if j > 26 else F_CALC, f_, border=ROWLINE)
        if k in ("ST_NO", "ST_RESULT", "ST_N", "ST_NFIT", "ST_LATEST", "ST_DATA", "ST_STATE"):
            c.alignment = Alignment(horizontal="center")
        elif k in ("ST_SIG", "ST_SIGNOW"):
            c.alignment = Alignment(horizontal="fill")
chip(sa, f"{TC['ST_LATEST']}{T0}:{TC['ST_LATEST']}{T1}", "YES", GOOD)
chip(sa, f"{TC['ST_DATA']}{T0}:{TC['ST_DATA']}{T1}", "EXAMPLE", ("E8EFFD", "1D4ED8"))
for v_, st_ in (("OK", GOOD), ("STALE", SERIOUS), ("FAILED", BAD), ("NOT RUN", NEUTRAL)):
    chip(sa, f"{TC['ST_STATE']}{T0}:{TC['ST_STATE']}{T1}", v_, st_)
note(sa, f"A{T1 + 2}", "Fracture columns: with an opening, the BHP between which it happened; the gradient and IWHP are those of the highest step still on the line (the highest step when nothing opened).")

# plot data: #N/A on purpose where there is no point (charts skip it)
PX = 40
for j, h in enumerate(("x fit", "Steps on the line", "x above", "Steps above the fracture opening", "x line", "Straight line, slope 1 / II"), PX):
    hdr(sa, 4, j, h)
fx, fy = "N($E$5)", f"IF(ISNUMBER(INDEX({tl('ST_PRES')},{_t})),INDEX({tl('ST_PRES')},{_t}),$G$5)"
for i in range(NSP):
    r = 5 + i
    for c_, stt in ((PX, "fit"), (PX + 2, "above fracture")):
        put(sa, r, c_, f'=IF($L{r}="{stt}",$E{r},{fx})', F_N, "0")
        put(sa, r, c_ + 1, f'=IF($L{r}="{stt}",$G{r}-{fy},NA())', F_N, "0")
_ti = lambda key: f"INDEX({tl(key)},{_t})"
for r, x_ in ((5, "0"), (6, "MAX($E$5:$E$12)")):
    put(sa, r, PX + 4, f"={x_}", F_N, "0")
    put(sa, r, PX + 5, f'=IFERROR(IF(ISNUMBER({_ti("ST_II")}),{CL(PX + 4)}{r}/{_ti("ST_II")},0),0)', F_N, "0")
sc_ = ScatterChart()
sc_.title, sc_.x_axis.title, sc_.y_axis.title = "Selected test: BHP above reservoir pressure", "Rate (bbl/d)", "BHP minus reservoir pressure (psi)"
for xc, r1, kind, colr, sz in ((PX + 4, 6, "line", MUTED, 1.5), (PX + 2, 4 + NSP, "marker", "F47230", 9), (PX, 4 + NSP, "marker", "257DE0", 9)):
    s_ = Series(Reference(sa, min_col=xc + 1, min_row=4, max_row=r1), Reference(sa, min_col=xc, min_row=5, max_row=r1), title_from_data=True)
    style_series(s_, kind, colr, sz)
    sc_.series.append(s_)
sc_.x_axis.scaling.min = 0
sc_.y_axis.scaling.min = 0
sa.conditional_formatting.add(f"{CL(PX)}5:{CL(PX + 5)}12", FormulaRule(formula=[f"ISNA({CL(PX)}5)"], font=Font(name=FONT, color="E3E8EF")))
sc_.height, sc_.width = 9.2, 13.5
chart_style(sc_)
sc_.x_axis.number_format = sc_.y_axis.number_format = "#,##0"
sc_.roundedCorners = False
sc_.title.overlay = sc_.x_axis.title.overlay = sc_.y_axis.title.overlay = sc_.legend.overlay = False
sc_.x_axis.delete = sc_.y_axis.delete = False
sa.add_chart(sc_, "M4")
bar_chart(sa, "Selected test: measured rate and PROSPER", "S4", Reference(sa, min_col=4, min_row=5, max_row=4 + NSP),
          [(Reference(sa, min_col=5, min_row=4, max_row=4 + NSP), INK), (Reference(sa, min_col=10, min_row=4, max_row=4 + NSP), "F47230"), (Reference(sa, min_col=11, min_row=4, max_row=4 + NSP), "257DE0")],
          "Rate (bbl/d)", "#,##0", w=17, h=9.2, zero=True)
sa.freeze_panes = "B4"
finish(sa, 90)

# ---------------------------------------------------------------- SRIT_Trend: every test of every well in time order (10 years and more)
NK = 30                                               # tests per well (two a year = 15 years)
trend_sheet = st_ = wb.create_sheet("SRIT_Trend")
TW = 21
band(st_, "SRIT trend  \u00b7  injectivity of every test over the years", TW)
note(st_, "A2", "Every usable test from SRIT_Analysis in date order. Each test has its own reservoir pressure, so a change of reservoir pressure is not mistaken for a change of II.")
for c_ in range(1, TW + 1):
    st_.column_dimensions[CL(c_)].width = 11.5
st_.column_dimensions["A"].width = 15
_tk = lambda key: f"INDEX({tl(key).replace('$' + TC[key], 'SRIT_Analysis!$' + TC[key], 1)}"


def decimal_year(e):
    """2017.04 = mid January 2017: whole numbers on a chart axis are then the first day of each year."""
    return f"YEAR({e})+({e}-DATE(YEAR({e}),1,1))/366"


# rows of the sheet: selected well table + charts, trend by well, one small chart per well, then the matrices the charts read
S0_, S1_ = 7, 6 + NK
R_H = S1_ + 3                                         # trend by well
R0_, R1_ = R_H + 3, R_H + 2 + NW
CH_ = R1_ + 4                                         # small charts
NCOL, CHH = 4, 13                                     # charts per row, rows per chart
M_H = CH_ + 2 + CHH * ((NW + NCOL - 1) // NCOL) + 1   # matrices
MAT = {}
for i, key in enumerate(("DATE", "II", "PM", "PRES", "PRPM", "ROW", "CHG", "X", "Y")):
    MAT[key] = M_H + 3 + i * (NW + 3)


def mat(key, n, k=None):
    r = MAT[key] + 1 + n
    return f"$B{r}:${CL(1 + NK)}{r}" if k is None else f"{CL(2 + k)}{r}"


heading(st_, M_H, "Working tables (read by the charts and tables above)", 1, 1 + NK)
TITLES = {"DATE": ("Test date", "dd-mmm-yyyy"), "II": ("II (bbl/d/psi)", "0.0"), "PM": ("II \u00b1 (95 %)", "0.0"), "PRES": ("Reservoir pressure (psig)", "#,##0"),
          "PRPM": ("Reservoir pressure \u00b1 (95 %)", "0"), "ROW": ("Test no.", "0"), "CHG": ("II against the test before", "+0%;-0%;0%"), "X": ("Chart: year", "0.00"), "Y": ("Chart: II (#N/A = no point)", "0.0")}
for key, r0 in MAT.items():
    hdr(st_, r0, 1, TITLES[key][0])
    for k in range(NK):
        hdr(st_, r0, 2 + k, k + 1)
for n, w in enumerate(water_wells):
    for key, r0 in MAT.items():
        put(st_, r0 + 1 + n, 1, f"={wref('WELL', WROW[w])}", F_LINK, border=NOB)
    for k in range(NK):
        put(st_, MAT["ROW"] + 1 + n, 2 + k, f'=IFERROR(MATCH({(n + 1) * 1000 + k + 1},{tr("ST_SEQ")},0),"")', F_N, "0", border=NOB)
        row_ = mat("ROW", n, k)
        for key, src in (("DATE", "ST_DATE"), ("II", "ST_II"), ("PM", "ST_IIPM"), ("PRES", "ST_PRES"), ("PRPM", "ST_PRPM")):
            put(st_, MAT[key] + 1 + n, 2 + k, f'=IF(ISNUMBER({row_}),INDEX({tr(src)},{row_}),"")', F_N, TITLES[key][1], border=NOB)
        put(st_, MAT["CHG"] + 1 + n, 2 + k, None if k == 0 else f'=IF(ISNUMBER({mat("II", n, k)}),{mat("II", n, k)}/{mat("II", n, k - 1)}-1,"")', F_N, TITLES["CHG"][1], border=NOB)
        put(st_, MAT["X"] + 1 + n, 2 + k, f'=IF(COUNT({mat("DATE", n)})=0,$AT$11,' + decimal_year(f'IF(ISNUMBER({mat("DATE", n, k)}),{mat("DATE", n, k)},MAX({mat("DATE", n)}))') + ")", F_N, TITLES["X"][1], border=NOB)
        put(st_, MAT["Y"] + 1 + n, 2 + k, f'=IF(ISNUMBER({mat("II", n, k)}),{mat("II", n, k)},NA())', F_N, "0.0", border=NOB)
st_.conditional_formatting.add(f"B{MAT['Y'] + 1}:{CL(1 + NK)}{MAT['Y'] + NW}", FormulaRule(formula=[f"ISNA(B{MAT['Y'] + 1})"], font=Font(name=FONT, color="E3E8EF")))

# ---- selected well
put(st_, 4, 1, "Well", F_B)
put(st_, 4, 2, "=Control!$C$18", F_LINK, None, FILL_IN).alignment = CTR
note(st_, "C4", "Follows Control!C18. Pick another well here to look at it without changing Control.")
d_ = DataValidation(type="list", formula1=f"=Wells!$B$6:$B${5 + NW}")
st_.add_data_validation(d_)
d_.add("B4")
for j, h in enumerate(("Test date", "Result", "II (bbl/d/psi)", "\u00b1 (95 %)", "Against first test", "Against test before", "Reservoir pressure (psig)", "\u00b1 (95 %)", "Highest IWHP without opening", "Fracture opened above BHP"), 1):
    hdr(st_, 6, j, h)
st_.row_dimensions[6].height = 44
_wn = f"MATCH($B$4,$A${MAT['ROW'] + 1}:$A${MAT['ROW'] + NW},0)"
for k in range(NK):
    r = S0_ + k
    pick = lambda key: f"INDEX(${CL(2 + k)}${MAT[key] + 1}:${CL(2 + k)}${MAT[key] + NW},{_wn})"
    row_ = pick("ROW")
    has = f"ISNUMBER({row_})"
    put(st_, r, 1, f'=IF({has},{pick("DATE")},"")', F_CALC, "dd-mmm-yyyy").alignment = CTR
    put(st_, r, 2, f'=IF({has},IF(INDEX({tr("ST_DATA")},{row_})="EXAMPLE","EXAMPLE",INDEX({tr("ST_RESULT")},{row_})),"")', F_CALC).alignment = CTR
    put(st_, r, 3, f'=IF({has},{pick("II")},"")', F_B, "0.0")
    put(st_, r, 4, f'=IF({has},{pick("PM")},"")', F_CALC, "0.0")
    put(st_, r, 5, None if k == 0 else f'=IF({has},C{r}/$C${S0_}-1,"")', F_CALC, "+0%;-0%;0%")
    put(st_, r, 6, None if k == 0 else f'=IF({has},C{r}/C{r - 1}-1,"")', F_CALC, "+0%;-0%;0%")
    put(st_, r, 7, f'=IF({has},{pick("PRES")},"")', F_CALC, "#,##0")
    put(st_, r, 8, f'=IF({has},{pick("PRPM")},"")', F_CALC, "0")
    put(st_, r, 9, f'=IF({has},INDEX({tr("ST_FWHP")},{row_}),"")', F_CALC, "0")
    put(st_, r, 10, f'=IF({has},INDEX({tr("ST_FLO")},{row_}),"")', F_CALC, "#,##0")
    # chart columns, far right
    for c_, v, fm in ((40, f"=INDEX(${CL(2 + k)}${MAT['X'] + 1}:${CL(2 + k)}${MAT['X'] + NW},{_wn})", "0.00"), (41, f"=IF(ISNUMBER(C{r}),C{r},NA())", "0.0"), (42, f"=N(D{r})", "0.0"),
                      (43, f"=IF(ISNUMBER(G{r}),G{r},NA())", "0"), (44, f"=N(H{r})", "0")):
        put(st_, r, c_, v, F_N, fm, border=NOB)
for c_, h in ((40, "Year"), (41, "II of each SRIT (\u00b1 95 %)"), (42, "\u00b1"), (43, "Reservoir pressure of each SRIT (\u00b1 95 %)"), (44, "\u00b1")):
    hdr(st_, 6, c_, h, 12)
hdr(st_, 6, 46, "Year", 12)
hdr(st_, 6, 47, "Wells!PRES (one value for all dates)", 12)
for r, f_ in ((7, 11), (8, 12)):
    put(st_, r, 46, f"=$AT${f_}", F_N, "0", border=NOB)
    put(st_, r, 47, f"=INDEX(Wells!${CL(WK['PRES'])}$6:${CL(WK['PRES'])}${LASTW},MATCH($B$4,Wells!$B$6:$B${LASTW},0))", F_N, "0", border=NOB)
_da = f"$B${MAT['DATE'] + 1}:${CL(1 + NK)}${MAT['DATE'] + NW}"         # whole years around all tests: the time axis of every chart
hdr(st_, 10, 46, "Time axis", 12)
hdr(st_, 10, 47, "(invisible)", 12)
put(st_, 11, 46, f"=IF(COUNT({_da})>0,YEAR(MIN({_da})),YEAR(Daily_Monitor!$A${R0}))", F_N, "0", border=NOB)
put(st_, 12, 46, f"=MAX($AT$11+2,IF(COUNT({_da})>0,YEAR(MAX({_da}))+1,0))", F_N, "0", border=NOB)
for r in (11, 12):
    put(st_, r, 47, 0, F_N, "0", border=NOB)
st_.conditional_formatting.add(f"AO{S0_}:AR{S1_}", FormulaRule(formula=[f"ISNA(AO{S0_})"], font=Font(name=FONT, color="E3E8EF")))
for v_, stl in (("GOOD", GOOD), ("WEAK", WARN), ("EXAMPLE", ("E8EFFD", "1D4ED8"))):
    chip(st_, f"B{S0_}:B{S1_}", v_, stl)
zebra(st_, f"A{S0_}:J{S1_}")


def at_cm(ws, x, row, w, h):
    """Chart anchor x cm from the left edge, at the top of a row: charts keep their distance whatever the column widths are."""
    left, c = x / 2.54 * 96, 1
    while True:
        px = int((ws.column_dimensions[CL(c)].width or 8.43) * 7 + 5)
        if left < px:
            break
        left, c = left - px, c + 1
    return OneCellAnchor(_from=AnchorMarker(col=c - 1, colOff=int(left * 9525), row=row - 1), ext=XDRPositiveSize2D(cm_to_EMU(w), cm_to_EMU(h)))


def date_chart(title, anchor, series, ytitle, w, h, small=False, ws=None, axis=None):
    """Scatter against real dates. series = [(x col, y col, first row, last row, colour, error column or None, marker size)]; rows or matrix rows."""
    c = ScatterChart()
    c.title, c.y_axis.title = title, None if small else ytitle
    for x, y, colr, err, ms, dash, ttl in series:
        s_ = Series(y, x, title=ttl)
        s_.marker.symbol = "circle" if ms else "none"
        if ms:
            s_.marker.size = ms
            s_.marker.graphicalProperties = GraphicalProperties(solidFill=colr)
            s_.marker.graphicalProperties.line.solidFill = colr
        s_.graphicalProperties.line.solidFill = colr
        s_.graphicalProperties.line.width = int(1.5 * 12700)
        if dash:
            s_.graphicalProperties.line.dashStyle = "dash"
        s_.smooth = False
        if err is not None:
            src = NumDataSource(numRef=NumRef(f=err))
            s_.errBars = ErrorBars(errDir="y", errBarType="both", errValType="cust", plus=src, minus=src, noEndCap=False)
            s_.errBars.spPr = GraphicalProperties(ln=LineProperties(solidFill="9AA7B8"))
        c.series.append(s_)
    if axis:                                          # two points nobody sees: they fix the time axis, also when there is no data
        s_ = Series(axis[1], axis[0], title="axis")
        s_.marker.symbol = "none"
        s_.graphicalProperties.line.noFill = True
        c.series.append(s_)
    c.height, c.width = h, w
    chart_style(c)
    if axis:
        c.legend.legendEntry = [LegendEntry(idx=len(c.series) - 1, delete=True)]
    c.x_axis.number_format, c.y_axis.number_format = "0", "#,##0"
    c.x_axis.majorUnit = 2 if small else 1
    c.y_axis.scaling.min = 0
    c.roundedCorners = False
    c.title.overlay = c.legend.overlay = False
    if small:
        c.title.tx.rich.p[0].r[0].rPr = CharacterProperties(sz=1100, b=True) if c.title.tx and c.title.tx.rich and c.title.tx.rich.p[0].r else None
        c.legend = None
    else:
        c.y_axis.title.overlay = False
    c.x_axis.delete = c.y_axis.delete = False
    (ws or trend_sheet).add_chart(c, anchor)
    return c


rf_ = lambda c_: Reference(st_, min_col=c_, min_row=S0_, max_row=S1_)
AXIS = (Reference(st_, min_col=46, min_row=11, max_row=12), Reference(st_, min_col=47, min_row=11, max_row=12))
date_chart("Selected well: II of each SRIT", "L4", [(rf_(40), rf_(41), "257DE0", f"'SRIT_Trend'!$AP${S0_}:$AP${S1_}", 8, False, "II (\u00b1 95 %)")], "II (bbl/d/psi)", 24, 9.2, axis=AXIS)
_pc = date_chart("Selected well: reservoir pressure of each SRIT", "L23",
                 [(rf_(40), rf_(43), "00B894", f"'SRIT_Trend'!$AR${S0_}:$AR${S1_}", 8, False, "Reservoir pressure (\u00b1 95 %)"),
                  (Reference(st_, min_col=46, min_row=7, max_row=8), Reference(st_, min_col=47, min_row=7, max_row=8), MUTED, None, 0, True, "Wells!PRES (one value for all dates)")],
                 "Reservoir pressure (psig)", 24, 8.6)
_pc.y_axis.scaling.min = None                          # pressures far from zero: let the axis follow the data

# ---- trend by well
heading(st_, R_H, "Trend by well", 1, TW)
for c1, c2, t in ((1, 2, ""), (3, 6, "II (bbl/d/psi)"), (7, 10, "Trend"), (11, 13, "Largest drop between two tests"), (14, 16, "Reservoir pressure (psig)"), (17, 21, "")):
    group(st_, R_H + 1, c1, c2, t)
for j, h in enumerate(("Well", "Usable tests", "First", "Latest", "Change", "Highest", "First test", "Latest test", "II change per year", "Clear trend?", "Drop", "After test of", "Seen in test of", "First", "Latest", "Change", "Remark"), 1):
    hdr(st_, R_H + 2, j, h)
for c_ in range(18, TW + 1):
    hdr(st_, R_H + 2, c_, None)
st_.row_dimensions[R_H + 2].height = 32
for n, w in enumerate(water_wells):
    r = R0_ + n
    dd, ii_, pp, cg = (mat(k, n) for k in ("DATE", "II", "PRES", "CHG"))
    cn = f"$B{r}"
    put(st_, r, 1, f"={wref('WELL', WROW[w])}", F_LINK)
    put(st_, r, 2, f"=COUNT({ii_})", F_CALC, "0").alignment = CTR
    at = lambda rng, i_: f"INDEX({rng},{i_})"
    put(st_, r, 3, f'=IF({cn}>0,{at(ii_, 1)},"")', F_CALC, "0.0")
    put(st_, r, 4, f'=IF({cn}>0,{at(ii_, cn)},"")', F_B, "0.0")
    put(st_, r, 5, f'=IF({cn}>1,D{r}/C{r}-1,"")', F_CALC, "+0%;-0%;0%")
    put(st_, r, 6, f'=IF({cn}>0,MAX({ii_}),"")', F_CALC, "0.0")
    put(st_, r, 7, f'=IF({cn}>0,{at(dd, 1)},"")', F_CALC, "mmm-yyyy")
    put(st_, r, 8, f'=IF({cn}>0,{at(dd, cn)},"")', F_CALC, "mmm-yyyy")
    put(st_, r, 9, f'=IF({cn}>2,SLOPE({ii_},{dd})*365.25/AVERAGE({ii_}),"")', F_CALC, "+0.0%;-0.0%;0.0%")
    put(st_, r, 10, f'=IF({cn}>3,IF(ABS(SLOPE({ii_},{dd}))>TINV(0.05,{cn}-2)*STEYX({ii_},{dd})/SQRT(DEVSQ({dd})),IF(I{r}<0,"DECLINING","IMPROVING"),"no clear trend"),IF({cn}=0,"NO TEST","needs 4 tests"))', F_CALC).alignment = CTR
    put(st_, r, 11, f'=IF({cn}>1,IF(MIN({cg})<0,MIN({cg}),"none"),"")', F_CALC, "+0%;-0%;0%").alignment = Alignment(horizontal="right")
    put(st_, r, 12, f'=IF(ISNUMBER(K{r}),{at(dd, f"MATCH(K{r},{cg},0)-1")},"")', F_CALC, "mmm-yyyy")
    put(st_, r, 13, f'=IF(ISNUMBER(K{r}),{at(dd, f"MATCH(K{r},{cg},0)")},"")', F_CALC, "mmm-yyyy")
    put(st_, r, 14, f'=IF({cn}>0,{at(pp, 1)},"")', F_CALC, "#,##0")
    put(st_, r, 15, f'=IF({cn}>0,{at(pp, cn)},"")', F_CALC, "#,##0")
    put(st_, r, 16, f'=IF({cn}>1,O{r}-N{r},"")', F_CALC, "+#,##0;-#,##0;0")
    put(st_, r, 17, f'=IF(COUNTIF({tr("ST_WELL")},$A{r})=0,"",IF(COUNTIFS({tr("ST_WELL")},$A{r},{tr("ST_DATA")},"EXAMPLE",{tr("ST_OKD")},">0")>0,"contains EXAMPLE data: clear it on SRIT_Data",IF(COUNTIF({tr("ST_WELL")},$A{r})>{cn},(COUNTIF({tr("ST_WELL")},$A{r})-{cn})&" test(s) not usable: see SRIT_Analysis","")))', F_N).alignment = Alignment(horizontal="left", indent=1)
    for c_ in range(18, TW + 1):
        put(st_, r, c_, None)
for v_, stl in (("DECLINING", BAD), ("IMPROVING", GOOD), ("no clear trend", NEUTRAL), ("NO TEST", NEUTRAL), ("needs 4 tests", NEUTRAL)):
    chip(st_, f"J{R0_}:J{R1_}", v_, stl)
note(st_, f"A{R1_ + 1}", "Clear trend = the slope through all tests is larger than its 95 % uncertainty. Change per year is relative to the average II of the well.")
heading(st_, CH_, "II of each SRIT, one chart per well (bbl/d/psi, axis from zero)", 1, TW)
for n, w in enumerate(water_wells):
    x_ = Reference(st_, min_col=2, max_col=1 + NK, min_row=MAT["X"] + 1 + n)
    y_ = Reference(st_, min_col=2, max_col=1 + NK, min_row=MAT["Y"] + 1 + n)
    date_chart(w, f"{CL(1 + 5 * (n % NCOL))}{CH_ + 2 + CHH * (n // NCOL)}", [(x_, y_, "257DE0", None, 6, False, w)], "II", 11.2, 6.3, small=True, axis=AXIS)
st_.freeze_panes = "B4"
finish(st_, 90)

# ================================================================ Operating_Limits / Stimulation
# Operating_Limits: highest rate and IWHP each well may use (fracture pressure, maximum IWHP, erosional velocity, maximum rate).
# Stimulation: what a job would add WITHIN those limits, against what more pressure adds without a job.
# Macro RunLimits finds rows and columns by the grey keys (OL_* and SM_*). Limits are never assumed: an empty limit stays "LIMITS MISSING".
ol = wb.create_sheet("Operating_Limits")
sm = wb.create_sheet("Stimulation")
OLC = [("OL_WELL", "Well", 12, None), ("OL_STATUS", "Status", 18, None), ("OL_FG", "Fracture gradient (psi/ft)", 11, "0.000"), ("OL_HMAX", "Maximum IWHP (psig)", 11, "#,##0"),
       ("OL_QMAX", "Maximum rate, optional", 11, "#,##0"), ("OL_DO", "What to do", 66, None),
       ("OL_FP", "Fracture pressure (psig)", 10, "#,##0"), ("OL_SRC", "Taken from", 12, None), ("OL_GLIM", "Allowed BHP (psig)", 10, "#,##0"), ("OL_HLIM", "Maximum IWHP (psig)", 10, "#,##0"),
       ("OL_Q", "Rate", 10, "#,##0"), ("OL_H", "IWHP (psig)", 9, "#,##0"), ("OL_G", "BHP (psig)", 9, "#,##0"), ("OL_GR", "Gradient (psi/ft)", 9, "0.000"),
       ("OL_QF", "Fracture", 10, "#,##0"), ("OL_QH", "Maximum IWHP", 10, "#,##0"), ("OL_QV", "Velocity", 10, "#,##0"),
       ("OL_QA", "Rate", 10, "#,##0"), ("OL_HA", "IWHP (psig)", 9, "#,##0"), ("OL_GA", "BHP (psig)", 9, "#,##0"), ("OL_BY", "Limited by", 15, None),
       ("OL_DQ", "Rate left", 10, "+#,##0;-#,##0;0"), ("OL_DH", "IWHP left (psi)", 9, "+0;-0;0"),
       ("OL_NH", "Days above max. IWHP", 10, "0"), ("OL_NG", "Days above allowed BHP", 10, "0"), ("OL_LAST", "Last such day", 12, "dd-mmm-yyyy"),
       ("OL_PH", "Allowed IWHP (psig)", 10, "#,##0"), ("OL_PQ", "Allowed rate", 10, "#,##0"), ("OL_PB", "BHP (psig)", 9, "#,##0"), ("OL_PBY", "Limited by", 15, None),
       ("OL_PD", "Rate against native", 10, "+0.0%;-0.0%;0.0%"), ("OL_STATE", "PROSPER run", 11, None), ("OL_RUN", "Run result", 30, None), ("OL_TIME", "Run time", 17, "dd-mmm-yyyy hh:mm"),
       ("OL_SIG", "Model at the run", 10, None), ("OL_SIGNOW", "Model now", 10, None),
       ("OL_W1", "Rate at max. IWHP, before last step", 10, "#,##0"), ("OL_W2", "Friction coefficient", 10, "0.00E+00"), ("OL_HF", "IWHP at the fracture limit", 10, "0"), ("OL_QLIM", "Lowest rate limit", 10, "#,##0"),
       ("OL_SD", "SRIT with an opening", 11, "dd-mmm-yyyy;;"), ("OL_SP", "Held without opening (psig)", 10, "#,##0"), ("OL_GN", "Gradient from which the maximum IWHP limits first (psi/ft)", 13, "0.000")]
OC = {k: CL(i) for i, (k, *_r) in enumerate(OLC, 1)}
SMC = [("SM_WELL", "Well", 12, None), ("SM_DEC", "Decision", 18, None), ("SM_X", "Your value: II after / II today", 11, "0.00"), ("SM_EV", "Evidence", 15, None), ("SM_R", "II after / II today, used", 11, "0.00"),
       ("SM_WHY", "What the evidence says", 74, None),
       ("SM_N", "Usable tests", 10, "0"), ("SM_DB", "Reference test", 12, "dd-mmm-yyyy"), ("SM_IB", "Reference II", 10, "0.0"), ("SM_DL", "Latest test", 12, "dd-mmm-yyyy"), ("SM_IL", "Latest II", 10, "0.0"),
       ("SM_LOSS", "II lost", 15, "+0%;-0%;0%"), ("SM_CLEAR", "Clear loss?", 9, None),
       ("SM_S", "Skin today", 9, "0.0"), ("SM_SX", "II after / II today", 10, "0.00"),
       ("SM_II", "II today", 9, "0.0"), ("SM_IA", "II after", 9, "0.0"),
       ("SM_Q0", "Rate today", 10, "#,##0"), ("SM_Q1", "Rate after", 10, "#,##0"), ("SM_G0", "Gain", 10, "+#,##0;-#,##0;0"),
       ("SM_QA", "Allowed rate, no job", 10, "#,##0"), ("SM_QB", "Allowed rate after job", 10, "#,##0"), ("SM_HB", "IWHP after job (psig)", 10, "0"), ("SM_BY", "Limited by", 15, None),
       ("SM_GP", "Pressure alone adds", 10, "+#,##0;-#,##0;0"), ("SM_GS", "Job adds on top", 10, "+#,##0;-#,##0;0"),
       ("SM_PH", "IWHP after job (psig)", 10, "0"), ("SM_PQ", "Allowed rate after job", 10, "#,##0"), ("SM_PG", "Job adds on top", 10, "+#,##0;-#,##0;0"), ("SM_STATE", "PROSPER run", 11, None),
       ("SM_RUN", "Run result", 30, None), ("SM_TIME", "Run time", 17, "dd-mmm-yyyy hh:mm"), ("SM_SIG", "Model at the run", 10, None), ("SM_SIGNOW", "Model now", 10, None),
       ("SM_W1", "Today's IWHP, before last step", 10, "#,##0"), ("SM_W2", "Friction coefficient", 10, "0.00E+00"), ("SM_W3", "Max. IWHP, before last step", 10, "#,##0"), ("SM_W4", "Friction coefficient", 10, "0.00E+00"),
       ("SM_W5", "Rate at max. IWHP", 10, "#,##0"), ("SM_W6", "Rate at the fracture limit", 10, "#,##0"), ("SM_ORD", "Order", 13, "0")]
MC = {k: CL(i) for i, (k, *_r) in enumerate(SMC, 1)}
ALL_W = water_wells + gas_wells
OK_ = 13                                              # key row of Operating_Limits
O0, O1, O2 = OK_ + 1, OK_ + NW, OK_ + NW + NG         # first well, last water injector, last gas injector
OROW = {w: O0 + i for i, w in enumerate(ALL_W)}
SR0, SR1 = 11, 10 + NW                                # ranked list on Stimulation
SK = SR1 + 28                                         # key row of the table by well
S0, S1 = SK + 1, SK + NW


def oref(key, w):
    return f"Operating_Limits!${OC[key]}${OROW[w]}"


def iwhp_at(cr, wr, ii, q):
    """IWHP needed for rate q (exact, no iteration)."""
    return f"({cref('PRES', cr)}+{q}/{ii}-{cref('PH', cr)}+IF({q}>0,{friction_k(cr, wr, q)}*{q}^2,0))"


def put_table(ws, cols, head_row, key_row, height):
    for j, (k, h, w_, f_) in enumerate(cols, 1):
        hdr(ws, head_row, j, h, w_)
        c = ws.cell(key_row, j, k)
        c.font, c.fill, c.alignment = F_KEY, FILL_KEY, Alignment(horizontal="center")
    ws.row_dimensions[head_row].height = height


def setting(ws, r, label, v, fmt, fl, text):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    put(ws, r, 1, label, F_CALC)
    put(ws, r, 2, None)
    c = put(ws, r, 3, v, F_IN, fmt, fl)
    c.alignment = CTR
    note(ws, f"D{r}", text)


def limit_check(ws, rng, lo, hi, what):
    d_ = DataValidation(type="decimal", operator="between", formula1=str(lo), formula2=str(hi), allow_blank=True, showErrorMessage=True, errorTitle=what, error=f"{what}: type a number from {lo} to {hi}, or leave the cell empty.")
    ws.add_data_validation(d_)
    for part in rng.split():
        d_.add(part)


STATE_CHIPS = (("OK", GOOD), ("STALE", SERIOUS), ("FAILED", BAD), ("NOT RUN", NEUTRAL))
# ---------------------------------------------------------------- Acid gas: AG_Calc / Acid_Gas_EOS / AG_SRIT_Data / AG_SRIT
# Peng-Robinson equation of state with the density-dependent volume correction of Abudour et al. (2012), Lohrenz-Bray-Clark viscosity,
# pressure AND temperature from wellhead to mid-perf (energy balance) in two fourth-order Runge-Kutta steps. One row of AG_Calc = one well calculation.
ge, gd, gs, gc = (wb.create_sheet(x) for x in ("Acid_Gas_EOS", "AG_SRIT_Data", "AG_SRIT", "AG_Calc"))
GAS_R = "10.7316"                                     # psia ft3 / (lbmol R)
NMIX = 5 * NG                                         # per gas well: as typed, H2S up, H2S down, light ends up, light ends down
GW0, GWN = 6 + NW, 5 + NW + NG                        # rows of the gas wells on Wells and Calibration
G2 = [CL(2 + i) for i in range(NG)]                   # their columns on Acid_Gas_EOS
E_SET = {"TS": 5, "U": 6, "DZ": 7, "SENS": 8, "TOL": 9, "SHOW": 10}
es = lambda k: f"Acid_Gas_EOS!$B${E_SET[k]}"
E_ITEMS = ["STATUS", "Q", "H", "T", "PRES", "CO2", "H2S", "C1", "C2", "COMP", "PHASE", "TOP", "RHO0", "RHO1", "BHT", "HEAD", "FRIC", "BHP", "DP", "II", "VEL", "VLIM", "SENS",
           "PQ", "PB", "EB", "DB", "PV"]
E_DO = 13                                             # what to do, one line per well
E0 = E_DO + NG + 2
ei = lambda k, n, own=False: ("" if own else "Acid_Gas_EOS!") + f"${G2[n]}${E0 + E_ITEMS.index(k)}"
IW_ = [1100, 1150, 1200, 1250, 1300, 1400, 1500, 1600]
DT_ = [-20, -10, 0, 10, 20]
E_IW = E0 + len(E_ITEMS) + 5                          # first rows of the tables on Acid_Gas_EOS
E_DT = E_IW + len(IW_) + 5
E_CO = E_DT + len(DT_) + 5
E_PR = E_CO + 4 + 5
NPR = 11
E_MAP = E_PR + NPR + 5
NMP, NMT = 10, 6                                      # phase map: pressures, temperatures
E_CP = E_MAP + NG * (NMP + 3) + 3                     # component list
NGS, NGT = 250, 60                                    # acid-gas SRIT: step rows, tests
GD0, GD1 = 6, 5 + NGS

# ---- AG_Calc: components and mixtures
band(gc, "Acid gas, working sheet  \u00b7  one row per well calculation (nothing to type here)", 30)
note(gc, "A2", "Components and mixtures first, then the calculations. Each calculation goes from the wellhead (stage 1) to the target depth in two steps of four stages. Results and explanations: Acid_Gas_EOS.")
hdr(gc, 4, 1, "Component")
K0 = 5                                                # component rows 5..8
CPD = [("TC", "Tc (R)"), ("PC", "Pc (psia)"), ("W", "Acentric factor"), ("MW", "Molecular weight"), ("VC", "Vc (ft3/lbmol)"), ("C1", "Volume constant c1"), ("M", "m"), ("S", "root of a at Tc"), ("AL", "alpha"), ("BE", "beta"),
       ("B", "b"), ("XI", "viscosity parameter"), ("V1", "low-p viscosity at 520 R"), ("V2", "low-p viscosity at 640 R"), ("CA", "cp ideal, T2"), ("CB", "cp ideal, T"), ("CC", "cp ideal, 1")]
kc = {k: CL(2 + i) for i, (k, _h) in enumerate(CPD)}
CP_ID = [(-3.3374e-06, 0.0096584, 4.6488), (1.6083e-06, -0.00016944, 7.7751), (6.795e-06, -0.0021859, 7.7474), (2.9402e-06, 0.01314, 4.6388)]
for k, h in CPD:
    hdr(gc, 4, openpyxl.utils.column_index_from_string(kc[k]), h)
gc.row_dimensions[4].height = 44
for i in range(4):
    r, s_ = K0 + i, E_CP + 2 + i                      # component row on Acid_Gas_EOS
    x = lambda k: f"${kc[k]}{r}"
    put(gc, r, 1, f"=Acid_Gas_EOS!$A{s_}", F_LINK)
    vis = lambda t: (f"IF({t}/{x('TC')}<=1.5,0.00034*({t}/{x('TC')})^0.94,0.0001778*(4.58*{t}/{x('TC')}-1.67)^0.625)/{x('XI')}")
    for k, v in {"TC": f"=Acid_Gas_EOS!$D{s_}+459.67", "PC": f"=Acid_Gas_EOS!$E{s_}", "W": f"=Acid_Gas_EOS!$F{s_}", "MW": f"=Acid_Gas_EOS!$G{s_}", "VC": f"=Acid_Gas_EOS!$H{s_}", "C1": f"=Acid_Gas_EOS!$I{s_}",
                 "M": f"=0.37464+1.54226*{x('W')}-0.26992*{x('W')}^2", "S": f"=SQRT(0.457235)*{GAS_R}*{x('TC')}/SQRT({x('PC')})", "AL": f"={x('S')}*(1+{x('M')})", "BE": f"={x('S')}*{x('M')}/SQRT({x('TC')})",
                 "B": f"=0.077796*{GAS_R}*{x('TC')}/{x('PC')}", "XI": f"=({x('TC')}/1.8)^(1/6)/(SQRT({x('MW')})*({x('PC')}/14.696)^(2/3))", "V1": "=" + vis("520"), "V2": "=" + vis("640"),
                 "CA": CP_ID[i][0], "CB": CP_ID[i][1], "CC": CP_ID[i][2]}.items():
        put(gc, r, openpyxl.utils.column_index_from_string(kc[k]), v, F_N, "0.0000E+00" if k in ("CA", "CB", "V1", "V2") else "0.0000")
cpx = lambda k, i: f"${kc[k]}${K0 + i}"
kij = lambda i, j: f"Acid_Gas_EOS!${CL(10 + j)}${E_CP + 2 + i}"
PAIRS = [(i, j) for i in range(4) for j in range(i + 1, 4)]
MXR = 11                                              # mixture table: rows from here, columns C..
MIX = ["WELL", "OK", "Z1", "Z2", "Z3", "Z4", "M", "A0", "A1", "A2", "B", "TCM", "VCM", "PCM", "K", "C1", "DC", "RTC", "MA", "MB", "XI", "VM", "CA", "CB", "CC", "TVD", "RATIO", "D", "ED", "FM", "TS", "DT", "HQ"]
MIX_T = {"WELL": "Well no.", "OK": "Well data complete (1 = yes)", "Z1": "CO2", "Z2": "H2S", "Z3": "CH4", "Z4": "C2H6", "M": "Molecular weight", "A0": "a: constant", "A1": "a: root T", "A2": "a: T", "B": "b", "TCM": "Critical temperature (R)", "VCM": "Critical volume",
         "PCM": "Critical pressure (psia)", "K": "R Tc / Pc", "C1": "Volume constant c1", "DC": "Correction at the critical point", "RTC": "R Tc", "MA": "Low-p viscosity: constant", "MB": "Low-p viscosity: T", "XI": "Viscosity parameter",
         "VM": "Critical volume / M", "CA": "cp ideal, T2", "CB": "cp ideal, T", "CC": "cp ideal, 1", "TVD": "Mid-perf TVD (ft)", "RATIO": "MD / TVD", "D": "Tubing ID (ft)", "ED": "Roughness / 3.7 ID", "FM": "Friction multiplier",
         "TS": "Ground temperature (R)", "DT": "Earth temperature rise (F)", "HQ": "Heat exchange"}
mxr = {k: MXR + 1 + i for i, k in enumerate(MIX)}
hdr(gc, MXR, 1, "Mixture")
hdr(gc, MXR, 2, "Key")
for k in MIX:
    put(gc, mxr[k], 1, MIX_T[k], F_CALC)
    put(gc, mxr[k], 2, k, F_KEY)
for m in range(NMIX):
    n, var = divmod(m, 5)
    c_, L = 3 + m, CL(3 + m)
    x = lambda k: f"{L}${mxr[k]}"
    zz = [x(f"Z{i + 1}") for i in range(4)]
    base = [ei(k, n) for k in ("CO2", "H2S", "C1", "C2")]
    d_ = f"{es('DZ')}"
    up_h = {1: 1, 2: -1}.get(var, 0)
    up_l = {3: 1, 4: -1}.get(var, 0)
    lt = f"({base[2]}+{base[3]})"
    move = f"MIN({d_},{base[0]})" if var in (1, 3) else f"MIN({d_},{base[1]})" if var == 2 else f"MIN({d_},{lt})" if var == 4 else "0"
    wr = GW0 + n
    wx_ = lambda k: f"Wells!${CL(WK[k])}${wr}"
    s1 = lambda k: "+".join(f"{zz[i]}*{cpx(k, i)}" for i in range(4))
    pair = lambda a, b: "+".join(f"{kij(i, j)}*{zz[i]}*{zz[j]}*({cpx(a, i)}*{cpx(b, j)}+{cpx(a, j)}*{cpx(b, i)})" for i, j in PAIRS)
    th = "(" + "+".join(f"{zz[i]}*{cpx('VC', i)}^(2/3)" for i in range(4)) + ")"
    F = {"WELL": n + 1, "OK": f"=IF(AND({','.join(f'N({wx_(k)})>0' for k in ('PRES', 'TRES', 'TVD_PERF', 'MD_PERF', 'TBG_ID', 'RW'))},N({wx_('CO2')})+N({wx_('H2S')})<=100),1,0)",
         "Z1": f"=({base[0]}-({up_h + up_l})*{move})/100", "Z2": f"=({base[1]}+({up_h})*{move})/100",
         "Z3": f"=IF({lt}>0,{base[2]}/{lt}*({lt}+({up_l})*{move}),({up_l})*{move}*({up_l}>0))/100", "Z4": f"=IF({lt}>0,{base[3]}/{lt}*({lt}+({up_l})*{move}),0)/100",
         "M": "=" + s1("MW"), "A0": f"=({s1('AL')})^2-({pair('AL', 'AL')})", "A1": f"=-2*(({s1('AL')})*({s1('BE')})-({pair('AL', 'BE')}))", "A2": f"=({s1('BE')})^2-({pair('BE', 'BE')})", "B": "=" + s1("B"),
         "TCM": "=(" + "+".join(f"{zz[i]}*{cpx('VC', i)}^(2/3)*{cpx('TC', i)}" for i in range(4)) + f")/{th}", "VCM": "=(" + "+".join(f"{zz[i]}*{cpx('VC', i)}^(5/3)" for i in range(4)) + f")/{th}",
         "PCM": f"=(0.2905-0.085*({s1('W')}))*{GAS_R}*{x('TCM')}/{x('VCM')}", "K": f"={GAS_R}*{x('TCM')}/{x('PCM')}", "C1": "=" + s1("C1"), "DC": f"={x('K')}*(0.3074-{x('PCM')}*{x('VCM')}/({GAS_R}*{x('TCM')}))", "RTC": f"={GAS_R}*{x('TCM')}",
         "XI": f"=(({s1('TC')})/1.8)^(1/6)/(SQRT({x('M')})*(({s1('PC')})/14.696)^(2/3))", "VM": f"=({s1('VC')})/{x('M')}", "CA": "=" + s1("CA"), "CB": "=" + s1("CB"), "CC": "=" + s1("CC"),
         "TVD": f"={wx_('TVD_PERF')}", "RATIO": f"=IF({x('OK')}=1,{wx_('MD_PERF')}/{wx_('TVD_PERF')},0)", "D": f"={wx_('TBG_ID')}/12", "ED": f"=IF({x('OK')}=1,{wx_('TBG_ROUGH')}/(3.7*{wx_('TBG_ID')}),0)", "FM": f"={wx_('FRIC_MULT')}",
         "TS": f"={es('TS')}+459.67", "DT": f"={wx_('TRES')}-{es('TS')}",
         # Ramey: overall coefficient on the tubing wall, earth conductivity 1.4 Btu/hr/ft/F, three years of injection
         "HQ": f"=IF(AND({x('OK')}=1,N({es('U')})>0),2*PI()/3600*{x('RATIO')}/(1/({x('D')}/2*1.17*{es('U')})+MAX(0.1,LN(2*SQRT(0.04*1095*24)/{wx_('RW')})-0.29)/1.4),0)"}
    sq = "(" + "+".join(f"{zz[i]}*SQRT({cpx('MW', i)})" for i in range(4)) + ")"
    mix_v = lambda k: "(" + "+".join(f"{zz[i]}*SQRT({cpx('MW', i)})*{cpx(k, i)}" for i in range(4)) + f")/{sq}"
    F["MB"] = f"=({mix_v('V2')}-{mix_v('V1')})/120"
    F["MA"] = f"={mix_v('V1')}-520*{x('MB')}"
    hdr(gc, MXR, c_, f"{gas_wells[n]}" + ("", " H2S up", " H2S down", " light up", " light down")[var])
    for k in MIX:
        put(gc, mxr[k], c_, F[k], F_N, "0.0000E+00" if k in ("CA", "CB", "MA", "MB", "HQ", "ED") else "0.0000")

# ---- AG_Calc: one row per calculation
QR = mxr[MIX[-1]] + 4                                 # header row of the calculations
CQ = [("LABEL", "Calculation"), ("MIX", "Mixture no."), ("Q", "Rate (MMscf/d)"), ("H", "IWHP (psig)"), ("T", "Wellhead temp (F)"), ("F", "Part of the depth"), ("OK", "Calculate"), ("BHP", "Pressure at depth (psig)"), ("BHT", "Temperature at depth (F)"),
      ("HEAD", "Head (psi)"), ("FRIC", "Friction (psi)"), ("LINE", "Reservoir needs (psig)"), ("MISS", "Miss (psi)"), ("SLOPE", "Slope")]
CONST = ["A0", "A1", "A2", "B", "M", "K", "C1", "DC", "RTC", "MA", "MB", "XI", "VM", "CA", "CB", "CC", "ED", "TS", "DT"]
qc_ = {k: CL(1 + i) for i, (k, _h) in enumerate(CQ)}
qc_.update({"c" + k: CL(len(CQ) + 1 + i) for i, k in enumerate(CONST)})
qc_.update({k: CL(len(CQ) + len(CONST) + 1 + i) for i, k in enumerate(("STEP", "FC", "REC", "HQ"))})
ST0 = len(CQ) + len(CONST) + 5                        # first column of stage 1
STG = ["P", "T", "a", "A", "B", "p", "q", "Z1", "ZL", "Z", "V", "DV", "DT", "RHO", "GP", "GT"]
sc = lambda s, k: CL(ST0 + s * len(STG) + STG.index(k))
for j, (k, h) in enumerate(CQ, 1):
    hdr(gc, QR, j, h, 12)
for k in CONST:
    hdr(gc, QR, openpyxl.utils.column_index_from_string(qc_["c" + k]), k)
for k, h in (("STEP", "Step (ft)"), ("FC", "Friction constant"), ("REC", "Reynolds x viscosity"), ("HQ", "Heat per lb, ft and F")):
    hdr(gc, QR, openpyxl.utils.column_index_from_string(qc_[k]), h)
for s in range(8):
    for k in STG:
        hdr(gc, QR, openpyxl.utils.column_index_from_string(sc(s, k)), f"{s + 1} {k}")
gc.column_dimensions["A"].width = 38
for c_ in range(2, openpyxl.utils.column_index_from_string(sc(7, STG[-1])) + 1):
    gc.column_dimensions[CL(c_)].width = 14
gc.row_dimensions[QR].height = 44
gc_row = [QR + 1]


def cubic(P, T, a, A, B, p, q, Z1, ZL):
    """Peng-Robinson: compressibility from the cubic equation (Cardano). Three roots: the one with the lowest Gibbs energy."""
    return [(p, f"{A}-3*{B}^2-2*{B}-(1-{B})^2/3"), (q, f"2*({B}-1)^3/27-({B}-1)*({A}-3*{B}^2-2*{B})/3-({A}*{B}-{B}^2-{B}^3)"),
            (Z1, f"IF({q}^2/4+{p}^3/27>0,SIGN(SQRT(MAX(0,{q}^2/4+{p}^3/27))-{q}/2)*ABS(SQRT(MAX(0,{q}^2/4+{p}^3/27))-{q}/2)^(1/3)-SIGN({q}/2+SQRT(MAX(0,{q}^2/4+{p}^3/27)))*ABS({q}/2+SQRT(MAX(0,{q}^2/4+{p}^3/27)))^(1/3),"
                 f"2*SQRT(MAX(0,(0-{p})/3))*COS(ACOS(MAX(-1,MIN(1,(0-{q})/2/SQRT(MAX(1E-30,(0-{p})^3/27)))))/3))-({B}-1)/3"),
            (ZL, f'IF({q}^2/4+{p}^3/27>0,"",((1-{B}-{Z1})-SQRT(MAX(0,({Z1}+{B}-1)^2-4*({A}-3*{B}^2-2*{B}+{Z1}*({Z1}+{B}-1)))))/2)')]


def z_pick(A, B, Z1, ZL):
    return (f"IF(ISNUMBER({ZL}),IF(N({ZL})>{B},IF(({ZL}-{Z1})-LN(({ZL}-{B})/({Z1}-{B}))-{A}/(2.828427*{B})*LN(({ZL}+2.41421356*{B})*({Z1}-0.41421356*{B})/(({ZL}-0.41421356*{B})*({Z1}+2.41421356*{B})))<0,{ZL},{Z1}),{Z1}),{Z1})")


def viscosity(rho, T, c):
    x_ = f"({rho}*{c('VM')})"
    return f"({c('MA')}+{c('MB')}*{T}+((0.1023+{x_}*(0.023364+{x_}*(0.058533+{x_}*(-0.040758+{x_}*0.0093324))))^4-0.0001)/{c('XI')})"


def stage(r, s, Pe, Te_, frac, grad=True):
    """One evaluation of density, pressure gradient and temperature gradient. frac = place on the way down (0 to 1 of the calculated depth)."""
    c = lambda k: f"${qc_['c' + k]}{r}"
    P, T, a, A, B, p, q, Z1, ZL, Z, V, DV, DTv, RHO, GP, GT = (f"{sc(s, k)}{r}" for k in STG)
    q2 = f"({V}^2+2*{c('B')}*{V}-{c('B')}^2)"
    cells = [(P, Pe), (T, Te_), (a, f"{c('A0')}+{c('A1')}*SQRT({T})+{c('A2')}*{T}"), (A, f"{a}*{P}/({GAS_R}*{T})^2"), (B, f"{c('B')}*{P}/({GAS_R}*{T})")] + cubic(P, T, a, A, B, p, q, Z1, ZL) + \
            [(Z, z_pick(A, B, Z1, ZL)), (V, f"{Z}*{GAS_R}*{T}/{P}"), (DV, f"2*{a}*({V}+{c('B')})/{q2}^2-{GAS_R}*{T}/({V}-{c('B')})^2"),
             (DTv, f"{GAS_R}/({V}-{c('B')})-({c('A1')}/(2*SQRT({T}))+{c('A2')})/{q2}"),
             (RHO, f"{c('M')}/({V}+{c('K')}*({c('C1')}-(0.004+{c('C1')})*EXP(2*{V}^2*{DV}/{c('RTC')}))-{c('DC')}*0.35/(0.35-{V}^2*{DV}/{c('RTC')}))")]
    if grad:
        cells += [(GP, f"{RHO}/144-${qc_['FC']}{r}*0.25/LOG10({c('ED')}+5.74/(${qc_['REC']}{r}/{viscosity(RHO, T, c)})^0.9)^2/{RHO}"),
                  (GT, f"((1/778.17+${qc_['HQ']}{r}*({c('TS')}+{c('DT')}*${qc_['F']}{r}*{frac}-{T}))*{c('M')}*5.40395-({V}+{T}*{DTv}/{DV})*{GP})"
                       f"/(({c('CA')}*{T}^2+{c('CB')}*{T}+{c('CC')})*5.40395-{GAS_R}-{c('A1')}/(4*SQRT({T}))/(2.828427*{c('B')})*LN(({Z}+2.41421356*{B})/({Z}-0.41421356*{B}))-{T}*{DTv}^2/{DV})")]
    for ref, f_ in cells:
        cell = gc[ref]
        cell.value, cell.font, cell.number_format = f'=IF(${qc_["OK"]}{r}=1,{f_},"")', F_N, "0.0000"


def calc_row(label, mix, q=None, h=None, t=None, frac=1, prop=False):
    """New row: a well calculation (prop=False) or the density at one pressure and temperature (prop=True). Values are formulas without '='."""
    r = gc_row[0]
    gc_row[0] += 1
    X = lambda k: f"${qc_[k]}{r}"
    val = lambda v: v if v is None or isinstance(v, (int, float)) else "=" + v
    for k, v in (("LABEL", label if not label.startswith("=") else label), ("MIX", val(mix)), ("Q", val(q)), ("H", val(h)), ("T", val(t)), ("F", None if prop else val(frac))):
        put(gc, r, 1 + [a for a, _ in CQ].index(k), v, F_N, {"Q": "0.00", "H": "0.0", "T": "0.0", "F": "0.00"}.get(k), border=NOB)
    ok = f"ISNUMBER({X('MIX')}),ISNUMBER({X('H')}),ISNUMBER({X('T')})" + ("" if prop else f",ISNUMBER({X('Q')})")
    put(gc, r, 7, f"=IF(AND({ok}),IF(N({X('H')})>-14,IF(AND(N({X('T')})>20,INDEX($C${mxr['OK']}:${CL(2 + NMIX)}${mxr['OK']},{X('MIX')})=1{'' if prop else ',N(' + X('Q') + ')>0'}),1,0),0),0)", F_N, "0", border=NOB)
    mx = lambda k: f"INDEX($C${mxr[k]}:${CL(2 + NMIX)}${mxr[k]},{X('MIX')})"
    on = lambda f_: f'=IF({X("OK")}=1,{f_},"")'
    for k in CONST:
        put(gc, r, openpyxl.utils.column_index_from_string(qc_["c" + k]), on(mx(k)), F_N, "0.0000", border=NOB)
    P0, T0 = f"{X('H')}+14.7", f"{X('T')}+459.67"
    if prop:
        stage(r, 0, P0, T0, 0, grad=False)
        put(gc, r, 8, on(f"{sc(0, 'RHO')}{r}"), F_N, "0.000", border=NOB)
        put(gc, r, 9, on(viscosity(f"{sc(0, 'RHO')}{r}", f"{sc(0, 'T')}{r}", lambda k: f"${qc_['c' + k]}{r}")), F_N, "0.00000", border=NOB)
        return r
    flow = f"({X('Q')}*1000000/379.482*{X('cM')}/86400)"
    for k, f_ in (("STEP", f"{mx('TVD')}*{X('F')}/2"), ("FC", f"{mx('FM')}*{mx('RATIO')}/{mx('D')}*({flow}/(PI()/4*{mx('D')}^2))^2/(2*32.174*144)"), ("REC", f"1488*{flow}/(PI()/4*{mx('D')})"), ("HQ", f"{mx('HQ')}/{flow}")):
        put(gc, r, openpyxl.utils.column_index_from_string(qc_[k]), on(f_), F_N, "0.0000E+00", border=NOB)
    st = X("STEP")
    g = lambda s, k: f"{sc(s, k)}{r}"
    lim_p, lim_t = lambda e: f"MAX(300,{e})", lambda e: f"MAX(480,MIN(900,{e}))"
    full = lambda s, k, v: f"{g(s, v)}+{st}/6*({g(s, k)}+2*{g(s + 1, k)}+2*{g(s + 2, k)}+{g(s + 3, k)})"
    for s0, f0 in ((0, 0), (4, 0.5)):
        stage(r, s0, P0 if s0 == 0 else lim_p(full(0, "GP", "P")), T0 if s0 == 0 else lim_t(full(0, "GT", "T")), f0)
        for s, src_, part, fr in ((1, 0, "/2", .25), (2, 1, "/2", .25), (3, 2, "", .5)):
            stage(r, s0 + s, lim_p(f"{g(s0, 'P')}+{st}{part}*{g(s0 + src_, 'GP')}"), lim_t(f"{g(s0, 'T')}+{st}{part}*{g(s0 + src_, 'GT')}"), f0 + fr)
    put(gc, r, 8, on(full(4, "GP", "P") + "-14.7"), F_CALC, "0.0", border=NOB)
    put(gc, r, 9, on(full(4, "GT", "T") + "-459.67"), F_CALC, "0.0", border=NOB)
    put(gc, r, 10, on(f"{st}/6/144*(" + "+".join(f"{w_}*{g(s, 'RHO')}" for s, w_ in enumerate((1, 2, 2, 1, 1, 2, 2, 1))) + ")"), F_CALC, "0.0", border=NOB)
    put(gc, r, 11, on(f"{X('H')}+{X('HEAD')}-{X('BHP')}"), F_CALC, "0.0", border=NOB)
    return r


qx = lambda k, r: f"AG_Calc!${qc_[k]}${r}"
test_q = lambda n: f"Calibration!${CL(CK['TEST_RATE'])}${GW0 + n}"
test_h = lambda n: f"Calibration!${CL(CK['TEST_WHP'])}${GW0 + n}"
gwel = lambda k, n: f"Wells!${CL(WK[k])}${GW0 + n}"
base_mix = lambda n: 5 * n + 1

# reservoir fluid tables: density / viscosity against pressure at reservoir temperature, and its integral (1 = at reservoir pressure)
NPT, DPT, PT0 = 64, 125, 200
PSI = []
for n in range(NG):
    a = gc_row[0]
    for i in range(NPT):
        calc_row(f"{gas_wells[n]}: fluid at reservoir temperature", base_mix(n), h=f"{PT0 + DPT * i}-14.7", t=gwel("TRES", n), prop=True)
    PSI.append(a)
RM = {}                                               # reservoir mobility at Pres and its integral
for n, a in enumerate(PSI):
    b_ = a + NPT - 1
    i_ = f"MAX(1,MIN({NPT - 1},INT(({gwel('PRES', n)}+14.7-{PT0})/{DPT})+1))"
    mob = f"($H${a}:$H${b_}/$I${a}:$I${b_})"
    for i in range(NPT):                              # J = mobility against that at Pres, K = integral from the first pressure
        r = a + i
        f1 = f"({gwel('PRES', n)}+14.7-{PT0}-{DPT}*({i_}-1))/{DPT}"
        at_ = lambda k: f"INDEX($H${a}:$H${b_},{i_}+{k})/INDEX($I${a}:$I${b_},{i_}+{k})"
        put(gc, r, 10, f'=IF(ISNUMBER(H{r}),(H{r}/I{r})/({at_(0)}+({at_(1)}-{at_(0)})*{f1}),"")', F_N, "0.0000", border=NOB)
        put(gc, r, 11, 0 if i == 0 else f'=IF(ISNUMBER(J{r}),K{r - 1}+(J{r}+J{r - 1})/2*{DPT},"")', F_N, "0.00", border=NOB)


def psi_of(n, p):
    """Pressure (psig) -> integral of mobility, in psi at the mobility of reservoir pressure."""
    J_, K_i = (f"AG_Calc!${c}${PSI[n]}:${c}${PSI[n] + NPT - 1}" for c in "JK")
    i_ = f"MAX(1,MIN({NPT - 1},INT(({p}+14.7-{PT0})/{DPT})+1))"
    d_ = f"({p}+14.7-{PT0}-{DPT}*({i_}-1))"
    return f"(INDEX({K_i},{i_})+INDEX({J_},{i_})*{d_}+(INDEX({J_},{i_}+1)-INDEX({J_},{i_}))*{d_}^2/{2 * DPT})"


def p_of(n, s):
    """The reverse: integral -> pressure (psig)."""
    J_, K_i = (f"AG_Calc!${c}${PSI[n]}:${c}${PSI[n] + NPT - 1}" for c in "JK")
    i_ = f"MIN({NPT - 1},MATCH(MAX(0,{s}),{K_i},1))"
    y_, d_ = f"INDEX({J_},{i_})", f"({s}-INDEX({K_i},{i_}))"
    c4 = f"4*(INDEX({J_},{i_}+1)-{y_})/{2 * DPT}"
    return f"({PT0}+{DPT}*({i_}-1)+2*{d_}/({y_}+SQRT(MAX(0,{y_}^2+{c4}*{d_})))-14.7)"


RES = {}
for n in range(NG):                                   # one row per well: integral at Pres
    r = gc_row[0]
    gc_row[0] += 1
    put(gc, r, 1, f"{gas_wells[n]}: integral at reservoir pressure", F_N, border=NOB)
    put(gc, r, 8, f'=IF(ISNUMBER($J${PSI[n]}),{psi_of(n, gwel("PRES", n))},"")', F_N, "0.00", border=NOB)
    RES[n] = f"AG_Calc!$H${r}"
II_ = lambda n: ei("II", n)
line_p = lambda n, q: p_of(n, f"({RES[n]}+{q}/{II_(n)})")
R_TEST = [calc_row(f"{w}: test point", base_mix(n), test_q(n), test_h(n), gwel("WHT", n)) for n, w in enumerate(gas_wells)]
R_BOT = [calc_row(f"{w}: density at mid-perf", base_mix(n), h=qx("BHP", R_TEST[n]), t=qx("BHT", R_TEST[n]), prop=True) for n, w in enumerate(gas_wells)]
R_PRO = [calc_row(f"{w}: at PROSPER's rate", base_mix(n), f"Calibration!${CL(CK['PR_RATE'])}${GW0 + n}", test_h(n), gwel("WHT", n)) for n, w in enumerate(gas_wells)]
R_DT = {(n, d): R_TEST[n] if d == 0 else calc_row(f"{w}: wellhead {d:+d} F", base_mix(n), test_q(n), test_h(n), f"{gwel('WHT', n)}{d:+d}") for n, w in enumerate(gas_wells) for d in DT_}
R_CO = {(n, v): calc_row(f"{w}: {t}", base_mix(n) + v, test_q(n), test_h(n), gwel("WHT", n)) for n, w in enumerate(gas_wells) for v, t in ((1, "H2S up"), (2, "H2S down"), (3, "light ends up"), (4, "light ends down"))}
_sh = f"MATCH({es('SHOW')},Wells!$B${GW0}:$B${GWN},0)"
_ps = lambda f, k: f"INDEX({f}!${CL((WK if f == 'Wells' else CK)[k])}${GW0}:${CL((WK if f == 'Wells' else CK)[k])}${GWN},{_sh})"
R_PF = [calc_row(f"Selected well: {round(100 * i / (NPR - 1))} % of the depth", f"5*{_sh}-4", _ps("Calibration", "TEST_RATE"), _ps("Calibration", "TEST_WHP"), _ps("Wells", "WHT"), i / (NPR - 1)) for i in range(1, NPR)]
R_PD = [calc_row("Selected well: density", f"5*{_sh}-4", h=_ps("Calibration", "TEST_WHP") if i == 0 else qx("BHP", R_PF[i - 1]), t=_ps("Wells", "WHT") if i == 0 else qx("BHT", R_PF[i - 1]), prop=True) for i in range(NPR)]
NPASS = 6


def solve_rate(label, n, h, t):
    """Rate at which the wellbore delivers the pressure the reservoir needs. Six passes (secant); returns the row of the last pass."""
    ok = f"AND(ISNUMBER({II_(n)}),ISNUMBER({h}))"
    for i in range(NPASS):
        r = gc_row[0]
        pr_ = lambda k: f"${qc_[k]}{r - 1}"
        q = f'IF({ok},{test_q(n)},"")' if i == 0 else f'IF(ISNUMBER({pr_("SLOPE")}),MAX(0.2,0.4*{pr_("Q")},MIN(1.8*{pr_("Q")},{pr_("Q")}-{pr_("MISS")}/{pr_("SLOPE")})),"")'
        calc_row(f"{label}, pass {i + 1}", base_mix(n), q, h, t)
        X = lambda k: f"${qc_[k]}{r}"
        on = lambda f_: f'=IF({X("OK")}=1,{f_},"")'
        put(gc, r, 12, on(line_p(n, X("Q"))), F_N, "0.0", border=NOB)
        put(gc, r, 13, on(f"{X('BHP')}-{X('LINE')}"), F_N, "0.00", border=NOB)
        put(gc, r, 14, on(f"0-(2*MAX(0,{X('FRIC')})/{X('Q')}+1/{II_(n)})" if i == 0 else
                          f"IF(ABS({X('Q')}-{pr_('Q')})<0.000001,{pr_('SLOPE')},MIN(({X('MISS')}-{pr_('MISS')})/({X('Q')}-{pr_('Q')}),-0.1/{II_(n)}))"), F_N, "0.0000", border=NOB)
    return r


def solve_iwhp(label, n, q, goal, t):
    """IWHP at which the wellbore gives BHP = goal at rate q."""
    for i in range(NPASS):
        r = gc_row[0]
        pr_ = lambda k: f"${qc_[k]}{r - 1}"
        h = f'IF(AND(ISNUMBER({q}),ISNUMBER({goal})),{test_h(n)},"")' if i == 0 else f'IF(ISNUMBER({pr_("SLOPE")}),MAX(300,0.6*{pr_("H")},MIN(1.6*{pr_("H")},{pr_("H")}-{pr_("MISS")}/{pr_("SLOPE")})),"")'
        calc_row(f"{label}, pass {i + 1}", base_mix(n), q, h, t)
        X = lambda k: f"${qc_[k]}{r}"
        on = lambda f_: f'=IF({X("OK")}=1,{f_},"")'
        put(gc, r, 12, on(goal), F_N, "0.0", border=NOB)
        put(gc, r, 13, on(f"{X('BHP')}-{X('LINE')}"), F_N, "0.00", border=NOB)
        put(gc, r, 14, on("2" if i == 0 else f"IF(ABS({X('H')}-{pr_('H')})<0.000001,{pr_('SLOPE')},MAX(0.5,({X('MISS')}-{pr_('MISS')})/({X('H')}-{pr_('H')})))"), F_N, "0.0000", border=NOB)
    return r


def solved(r, k="Q"):
    """Result of a solve: last pass plus its last correction, empty when it did not settle."""
    m_, s_ = qx("MISS", r), qx("SLOPE", r)
    return f'IF(ISNUMBER({m_}),IF(ABS({m_})<20,{qx(k, r)}-{m_}/{s_},""),"")'


R_IW = {(n, i): solve_rate(f"{w}: rate at IWHP no. {i + 1}", n, f"Acid_Gas_EOS!$A${E_IW + i}", gwel("WHT", n)) for n, w in enumerate(gas_wells) for i in range(len(IW_))}
R_IS = {(n, i): calc_row(f"{w}: 1 F warmer at IWHP no. {i + 1}", base_mix(n), qx("Q", R_IW[n, i]), f"Acid_Gas_EOS!$A${E_IW + i}", f"{gwel('WHT', n)}+1") for n, w in enumerate(gas_wells) for i in range(len(IW_))}
R_QT = {(n, d): solve_rate(f"{w}: rate, wellhead {d:+d} F", n, test_h(n), f"{gwel('WHT', n)}{d:+d}") for n, w in enumerate(gas_wells) for d in DT_ if d}
R_HM = [solve_rate(f"{w}: rate at the maximum IWHP", n, oref("OL_HLIM", w), gwel("WHT", n)) for n, w in enumerate(gas_wells)]
R_HA = [solve_iwhp(f"{w}: IWHP for the allowed rate", n, oref("OL_QA", w), oref("OL_GA", w), gwel("WHT", n)) for n, w in enumerate(gas_wells)]
GDC = [("AS_WELL", "Well", 10, None), ("AS_DATE", "Test date", 13, "dd-mmm-yyyy"), ("AS_STEP", "Step", 7, "0"), ("AS_RATE", "Rate (MMscf/d)", 11, "0.00"), ("AS_WHP", "IWHP (psig)", 10, "#,##0.0"), ("AS_WHT", "Wellhead temp (degF)", 11, "0.0"),
       ("AS_USE", "Use step? (Y/N)", 9, None), ("AS_NOTE", "Note", 52, None),
       ("AS_TEST", "Test no.", 8, "0"), ("AS_FRIC", "Friction (psi)", 9, "0"), ("AS_BHT", "Bottomhole temp (degF)", 11, "0"), ("AS_BHP", "BHP (psig)", 10, "#,##0"), ("AS_BHP2", "BHP if the temperature were higher (psig)", 14, "#,##0"),
       ("AS_LINE", "Line of the test (psig)", 11, "#,##0"), ("AS_MISS", "Against that line (psi)", 11, "+0;-0;0"), ("AS_STATUS", "Status", 21, None),
       ("AS_WN", "Gas well no.", 8, "0"), ("AS_OK", "Counts", 8, "0"), ("AS_Y", "Integral", 10, "0.0"), ("AS_Y2", "Integral, warmer", 10, "0.0"), ("AS_QQ", "q2", 10, "0.00"), ("AS_QY", "q x integral", 11, "0.0"), ("AS_YY", "integral2", 11, "0"), ("AS_QY2", "q x integral, warmer", 11, "0.0")]
GC = {k: CL(i) for i, (k, *_r) in enumerate(GDC, 1)}
gdr = lambda k: f"AG_SRIT_Data!${GC[k]}${GD0}:${GC[k]}${GD1}"
R_SR = gc_row[0]                                      # step i of AG_SRIT_Data: rows R_SR + 2 i (as typed) and + 1 (warmer)
for i in range(NGS):
    x = lambda k: f"AG_SRIT_Data!${GC[k]}${GD0 + i}"
    mix_ = f'IF(ISNUMBER({x("AS_WN")}),5*{x("AS_WN")}-4,"")'
    blank = lambda e: f'IF(ISNUMBER({e}),{e},"")'
    calc_row(f"SRIT step, data row {GD0 + i}", mix_, blank(x("AS_RATE")), blank(x("AS_WHP")), blank(x("AS_WHT")))
    calc_row(f"SRIT step, data row {GD0 + i}, warmer", mix_, blank(x("AS_RATE")), blank(x("AS_WHP")), f'IF(ISNUMBER({x("AS_WHT")}),{x("AS_WHT")}+AG_SRIT!$B$5,"")')

# ---- AG_Calc: does the gas split into two phases? Stability test with four passes from a gas-like and a liquid-like start
PH_ = gc_row[0] + 3
hdr(gc, PH_, 1, "Phase check")
for j, h in enumerate(("Mixture no.", "Wellhead temp (F)", "Pressure (psig)", "Calculate", "Two phases? (1 = yes)", "Largest sum"), 2):
    hdr(gc, PH_, j, h)
gc.row_dimensions[PH_].height = 44


def phase_row(label, mix, t, p):
    r = phase_row.r
    phase_row.r += 1
    for c_, v, f_ in ((1, label, None), (2, mix, "0"), (3, "=" + t, "0"), (4, "=" + p, "0")):
        put(gc, r, c_, v, F_N, f_, border=NOB)
    put(gc, r, 5, f"=IF(AND(ISNUMBER($C{r}),ISNUMBER($D{r}),ISNUMBER($B{r})),1,0)", F_N, "0", border=NOB)
    col = [8]

    def new(f_):
        ref = f"{CL(col[0])}{r}"
        gc[ref].value, gc[ref].font, gc[ref].number_format = f'=IF($E{r}=1,{f_},"")', F_N, "0.0000"
        col[0] += 1
        return ref
    P, T = new(f"$D{r}+14.7"), new(f"$C{r}+459.67")
    z = [new(f"MAX(1E-12,INDEX($C${mxr[f'Z{i + 1}']}:${CL(2 + NMIX)}${mxr[f'Z{i + 1}']},$B{r}))") for i in range(4)]
    al = [new(f"{cpx('AL', i)}-{cpx('BE', i)}*SQRT({T})") for i in range(4)]
    kf = lambda i, j: "1" if i == j else f"(1-{kij(min(i, j), max(i, j))})"

    def lnphi(Y, tot):
        S = [new("(" + "+".join(f"{Y[j]}*{al[j]}*{kf(i, j)}" for j in range(4)) + f")/{tot}") for i in range(4)]
        a = new("(" + "+".join(f"{Y[i]}*{al[i]}*{S[i]}" for i in range(4)) + f")/{tot}")
        b = new("(" + "+".join(f"{Y[i]}*{cpx('B', i)}" for i in range(4)) + f")/{tot}")
        A, B = new(f"{a}*{P}/({GAS_R}*{T})^2"), new(f"{b}*{P}/({GAS_R}*{T})")
        ref = [f"{CL(col[0] + k)}{r}" for k in range(4)]
        for _, f_ in cubic(P, T, a, A, B, *ref):
            new(f_)
        Z = new(z_pick(A, B, ref[2], ref[3]))
        return lambda i: f"{cpx('B', i)}/{b}*({Z}-1)-LN({Z}-{B})-{A}/(2.828427*{B})*(2*{al[i]}*{S[i]}/{a}-{cpx('B', i)}/{b})*LN(({Z}+2.41421356*{B})/({Z}-0.41421356*{B}))"
    f0 = lnphi(z, "1")
    d = [new(f"LN({z[i]})+{f0(i)}") for i in range(4)]
    tots = []
    for power in (1, -1):
        Y = [new(f"{z[i]}*({cpx('PC', i)}/{P}*EXP(5.373*(1+{cpx('W', i)})*(1-{cpx('TC', i)}/{T})))^{'1' if power == 1 else '(-1)'}") for i in range(4)]
        for _ in range(4):
            tot = new("+".join(Y))
            fi = lnphi(Y, tot)
            Y = [new(f"EXP({d[i]}-({fi(i)}))") for i in range(4)]
        tots.append(new("+".join(Y)))
    put(gc, r, 7, f'=IF($E{r}=1,MAX({",".join(tots)}),"")', F_N, "0.00000", border=NOB)
    put(gc, r, 6, f'=IF($E{r}=1,IF($G{r}>1.0001,1,0),"")', F_N, "0", border=NOB)
    return r


phase_row.r = PH_ + 1
R_PH = [phase_row(f"{w}: wellhead at the test point", base_mix(n), gwel("WHT", n), f'IF(ISNUMBER({test_h(n)}),{test_h(n)},"")') for n, w in enumerate(gas_wells)]
map_top = lambda n: E_MAP + n * (NMP + 3)             # header row (temperatures) of the map of well n
R_MAP = {(n, i, j): phase_row(f"{w}: map", base_mix(n), f"Acid_Gas_EOS!${CL(2 + j)}${map_top(n)}", f"Acid_Gas_EOS!$A${map_top(n) + 1 + i}") for n, w in enumerate(gas_wells) for i in range(NMP) for j in range(NMT)}
# second, finer scan around the tip of the two-phase range: from the warmest two-phase temperature of the map up, 2 degF and 25 psi apart
R_FN = {}
for n, w in enumerate(gas_wells):
    m0, m1, r = R_MAP[n, 0, 0], R_MAP[n, NMP - 1, NMT - 1], phase_row.r
    phase_row.r += 1
    f_, c_, d_ = (f"$%s${m0}:$%s${m1}" % (x, x) for x in "FCD")
    put(gc, r, 1, f"{w}: warmest two phases in the map, and their highest pressure", F_N, border=NOB)
    put(gc, r, 3, f'=IF(SUM({f_})>0,SUMPRODUCT(MAX(({f_}=1)*{c_})),"")', F_N, "0", border=NOB)
    put(gc, r, 4, f'=IF(ISNUMBER($C{r}),SUMPRODUCT(MAX(({f_}=1)*({c_}=$C{r})*{d_})),"")', F_N, "0", border=NOB)
    fine = [phase_row(f"{w}: fine scan", base_mix(n), f'IF(ISNUMBER($C${r}),$C${r}+{2 * i},"")', f'IF(ISNUMBER($D${r}),$D${r}+{25 * j},"")') for i in range(1, 6) for j in range(8)]
    R_FN[n] = (fine[0], fine[-1])
gc.freeze_panes = "B5"
finish(gc, 85)

# ---------------------------------------------------------------- Acid_Gas_EOS
AW_ = 11                                              # table columns; charts start to the right of them
band(ge, "Acid-gas wells  \u00b7  bottomhole pressure and injectivity from an equation of state", 26)
note(ge, "A2", "For the acid-gas (CO2) wells. Density, friction and temperature are calculated from the wellhead down with the Peng-Robinson equation of state, from CO2, H2S and gas gravity on Wells. One phase is assumed: see the phase check.")
note(ge, "A3", "Checked against the CoolProp reference equations for a 60 % CO2, 30 % H2S gas: BHP 15 to 55 psi high from 90 to 100 F, but 150 psi high at 110 F and 1,200 psig, close to the critical point.")
ge.column_dimensions["A"].width = 49
for c_ in range(2, 14):
    ge.column_dimensions[CL(c_)].width = 13
hdr(ge, 4, 1, "Settings")
hdr(ge, 4, 2, "Value")
for k, lab, v, fm, fl, t in (("TS", "Ground temperature at surface (degF)", 80, "0", FILL_ASSUME, "Assumed. Earth temperature rises from here to Wells!TRES. Small effect at these rates (about 1 psi per degF)."),
                             ("U", "Heat transfer of the completion (Btu/hr/ft2/F)", 8, "0", FILL_ASSUME, "Assumed. Small effect at normal rates: the gas warms by compression, not by the earth."),
                             ("DZ", "Composition uncertainty (mol%)", 5, "0", FILL_ASSUME, "Assumed. Used in table 4: how far BHP moves when H2S or the light ends change by this much."),
                             ("SENS", "SENSITIVE when 1 degF moves BHP by more than (psi)", 20, "0", FILL_ASSUME, "Assumed. Above it a normal thermometer error already spoils the calculated BHP."),
                             ("TOL", "PROSPER agrees when its BHP is within (psi)", 75, "0", FILL_ASSUME, "Assumed. PROSPER and this sheet at the same rate and IWHP."),
                             ("SHOW", "Well shown in the depth profile", gas_wells[0], None, FILL_IN, "Pick a gas well.")):
    r = E_SET[k]
    put(ge, r, 1, lab, F_CALC)
    put(ge, r, 2, v, F_IN, fm, fl).alignment = CTR
    note(ge, f"D{r}", t)
d_ = DataValidation(type="list", formula1=f"=Wells!$B${GW0}:$B${GWN}")
ge.add_data_validation(d_)
d_.add(f"B{E_SET['SHOW']}")
heading(ge, E_DO - 1, "1.  Test point", 1, 12)
own = lambda k, n: ei(k, n, True)
for n, w in enumerate(gas_wells):
    r = E_DO + n
    put(ge, r, 1, f"={gwel('WELL', n)}", F_LINK)
    o = lambda k: own(k, n)
    top_ = f'IF(ISNUMBER({o("TOP")}),FIXED({o("TOP")},0,TRUE)&" psig","the two-phase range")'
    c = put(ge, r, 2, f'=IF({o("STATUS")}="NO DATA","No calculation: no OK days in the calibration window, or pressures, temperatures, depths or tubing ID missing on Wells",IF({o("STATUS")}="CHECK COMPOSITION","Composition: "&{o("COMP")},'
                  f'IF({o("STATUS")}="TWO PHASES","Gas and liquid together at the wellhead: the BHP is not reliable. Raise the IWHP above "&{top_},'
                  f'IF({o("STATUS")}="NO INJECTIVITY","The calculated BHP is below Wells!PRES: check wellhead temperature, tubing ID and Pres",'
                  f'IF({o("STATUS")}="SENSITIVE","1 degF at the wellhead moves the BHP by "&FIXED({o("SENS")},0)&" psi: use a calibrated thermometer, or trust the BHP only at higher IWHP (table 2)","BHP and II can be used")))))', F_B, border=NOB)
    ge.row_dimensions[r].height = 18
hdr(ge, E0 - 1, 1, "Item")
for n, w in enumerate(gas_wells):
    hdr(ge, E0 - 1, 2 + n, f"={gwel('WELL', n)}")
mw = lambda i: f"$G${E_CP + 2 + i}"
for n, w in enumerate(gas_wells):
    o = lambda k: own(k, n)
    T_ = R_TEST[n]
    rest = f"(100-{o('CO2')}-{o('H2S')})"
    mr = f"((28.9647*100*{gwel('GAS_SG', n)}-{o('CO2')}*{mw(0)}-{o('H2S')}*{mw(1)})/{rest})"
    sg = f"(({o('CO2')}*{mw(0)}+{o('H2S')}*{mw(1)}+{o('C1')}*{mw(2)}+{o('C2')}*{mw(3)})/2896.47)"
    m0, m1, (f0, f1) = R_MAP[n, 0, 0], R_MAP[n, NMP - 1, NMT - 1], R_FN[n]
    F = {"STATUS": f'=IF({o("CO2")}+{o("H2S")}>100,"CHECK COMPOSITION",IF(NOT(AND(ISNUMBER({o("Q")}),ISNUMBER({o("H")}),ISNUMBER({o("BHP")}))),"NO DATA",IF({o("PHASE")}="TWO PHASES","TWO PHASES",IF(N({o("DP")})<=0,"NO INJECTIVITY",'
                   f'IF(N({o("SENS")})>{es("SENS")},"SENSITIVE",IF({o("COMP")}<>"fits","CHECK COMPOSITION","OK"))))))',
         "Q": "=" + test_q(n), "H": "=" + test_h(n), "T": "=" + gwel("WHT", n), "PRES": "=" + gwel("PRES", n), "CO2": "=N(" + gwel("CO2", n) + ")", "H2S": "=N(" + gwel("H2S", n) + ")",
         "C1": f"=IF({rest}>0,{rest}-{o('C2')},0)", "C2": f"=IF({rest}>0,{rest}*MAX(0,MIN(1,({mr}-{mw(2)})/({mw(3)}-{mw(2)}))),0)",
         "COMP": f'=IF({o("CO2")}+{o("H2S")}>100,"CO2 + H2S above 100 %",IF(ABS({sg}-{gwel("GAS_SG", n)})<0.01,"fits","gives gravity "&FIXED({sg},2)))',
         "PHASE": f'=IF(ISNUMBER(AG_Calc!$F${R_PH[n]}),IF(AG_Calc!$F${R_PH[n]}=1,"TWO PHASES","one phase"),"")',
         "TOP": f'=IF(SUM(AG_Calc!$F${m0}:$F${m1})=0,"none seen",MAX(SUMPRODUCT(MAX((AG_Calc!$F${m0}:$F${m1}=1)*AG_Calc!$D${m0}:$D${m1})),SUMPRODUCT(MAX((AG_Calc!$F${f0}:$F${f1}=1)*AG_Calc!$D${f0}:$D${f1})))+75)',
         "RHO0": f"=AG_Calc!${sc(0, 'RHO')}${T_}", "RHO1": "=" + qx("BHP", R_BOT[n]), "BHT": "=" + qx("BHT", T_), "HEAD": "=" + qx("HEAD", T_), "FRIC": "=" + qx("FRIC", T_), "BHP": "=" + qx("BHP", T_),
         "DP": f'=IF(ISNUMBER({o("BHP")}),{o("BHP")}-{o("PRES")},"")',
         "II": f'=IF(AND(ISNUMBER({o("DP")}),N({o("DP")})>0),{o("Q")}/({psi_of(n, o("BHP"))}-{RES[n]}),"")',
         "VEL": f'=IF(ISNUMBER({o("RHO0")}),{o("Q")}*1000000/379.482*AG_Calc!${CL(3 + 5 * n)}${mxr["M"]}/86400/(PI()/4*({gwel("TBG_ID", n)}/12)^2)/{o("RHO0")},"")',
         "VLIM": f'=IF(ISNUMBER({o("RHO0")}),Operating_Limits!$C$8/SQRT({o("RHO0")}),"")',
         "SENS": f'=IF(AND(ISNUMBER({qx("BHP", R_DT[n, -10])}),ISNUMBER({qx("BHP", R_DT[n, 10])})),({qx("BHP", R_DT[n, -10])}-{qx("BHP", R_DT[n, 10])})/20,"")',
         "PQ": f"=Calibration!${CL(CK['PR_RATE'])}${GW0 + n}", "PB": f"=Calibration!${CL(CK['PR_BHP'])}${GW0 + n}", "EB": "=" + qx("BHP", R_PRO[n]),
         "DB": f'=IF(Calibration!${CL(CK["D_RATE"])}${GW0 + n}="outdated","",IF(AND(ISNUMBER({o("PB")}),ISNUMBER({o("EB")})),{o("PB")}-{o("EB")},""))',
         "PV": f'=IF(ISNUMBER({o("DB")}),IF(ABS({o("DB")})<={es("TOL")},"AGREES","CHECK PVT"),IF(Calibration!${CL(CK["D_RATE"])}${GW0 + n}="outdated","outdated","not run"))'}
    for k, (lab, fm, t) in {
            "STATUS": ("Status", None, "OK, SENSITIVE (near the critical point), TWO PHASES, NO INJECTIVITY (BHP below reservoir pressure) or CHECK COMPOSITION."),
            "Q": ("Rate (MMscf/d)", "0.00", "Average of the OK days in the calibration window. The unit MMscf/d is assumed."), "H": ("IWHP (psig)", "#,##0", None), "T": ("Wellhead temperature (degF)", "0", "From Wells!WHT. This is the most important input on this sheet."),
            "PRES": ("Reservoir pressure (psig)", "#,##0", "From Wells!PRES."), "CO2": ("CO2 (mol%)", "0.0", None), "H2S": ("H2S (mol%)", "0.0", None),
            "C1": ("CH4 (mol%), from the balance", "0.0", "The rest of the gas is split into CH4 and C2H6 so that the gas gravity on Wells is met."), "C2": ("C2H6 (mol%), from the balance", "0.0", None),
            "COMP": ("Gas gravity against composition", None, "'fits' = CO2, H2S, CH4 and C2H6 can give the gas gravity you typed."),
            "PHASE": ("Phase at the wellhead", None, "Stability test of the equation of state at today's IWHP and wellhead temperature."),
            "TOP": ("One phase at any temperature above (psig)", "#,##0", "Highest pressure with two phases at any wellhead temperature (finer scan than table 6), plus 75 psi for the steps of the scan and the model. Keep the IWHP above it, also at low rates."),
            "RHO0": ("Density at the wellhead (lb/ft3)", "0.0", "Water is about 64 lb/ft3."), "RHO1": ("Density at mid-perf (lb/ft3)", "0.0", None), "BHT": ("Bottomhole temperature (degF)", "0", "The gas warms by compression on the way down. PROSPER needs its 'Enthalpy Balance' temperature model to see this."),
            "HEAD": ("Head of the gas column (psi)", "#,##0", None), "FRIC": ("Friction (psi)", "#,##0", "With Wells!TBG_ROUGH and FRIC_MULT."), "BHP": ("BHP (psig)", "#,##0", "IWHP + head - friction."), "DP": ("BHP above reservoir pressure (psi)", "#,##0", None),
            "II": ("II (MMscf/d per psi)", "0.0000", "Rate / pressure difference, with the change of density and viscosity in the reservoir taken into account (value at reservoir pressure)."),
            "VEL": ("Velocity at the wellhead (ft/s)", "0.0", None), "VLIM": ("Erosional velocity (ft/s)", "0.0", "C / square root of density, C from Operating_Limits. For information: it does not limit the gas wells there."),
            "SENS": ("1 degF warmer at the wellhead lowers BHP by (psi)", "0", "Average over \u00b110 degF at the same rate and IWHP."),
            "PQ": ("PROSPER rate at the same IWHP (MMscf/d)", "0.00", "From 'Run at test IWHP'. Empty until PROSPER has been run."), "PB": ("PROSPER BHP (psig)", "#,##0", None), "EB": ("BHP of this sheet at PROSPER's rate (psig)", "#,##0", "Same rate, same IWHP: only the fluid, friction and temperature models can differ."),
            "DB": ("PROSPER minus this sheet (psi)", "+#,##0;-#,##0;0", None), "PV": ("Verdict", None, "CHECK PVT: set PROSPER to an equation of state with the components of table 7, and to 'Enthalpy Balance'. outdated: the inputs changed since the run.")}.items():
        r = E0 + E_ITEMS.index(k)
        if n == 0:
            put(ge, r, 1, lab, F_B if k in ("STATUS", "BHP", "II") else F_CALC)
            if t:
                note(ge, f"D{r}", t)
        c = put(ge, r, 2 + n, F[k], F_B if k in ("STATUS", "BHP", "II") else F_LINK if k in ("Q", "H", "T", "PRES", "CO2", "H2S", "PQ", "PB") else F_CALC, fm)
        c.alignment = Alignment(horizontal="right", vertical="center") if k not in ("STATUS", "PV", "PHASE", "COMP") else CTR
_st = E0 + E_ITEMS.index("STATUS")
for v_, stl in (("OK", GOOD), ("SENSITIVE", SERIOUS), ("TWO PHASES", BAD), ("NO INJECTIVITY", BAD), ("CHECK COMPOSITION", WARN), ("NO DATA", NEUTRAL)):
    chip(ge, f"B{_st}:{G2[-1]}{_st}", v_, stl)
_r = E0 + E_ITEMS.index("PHASE")
chip(ge, f"B{_r}:{G2[-1]}{_r}", "TWO PHASES", BAD)
_r = E0 + E_ITEMS.index("PV")
for v_, stl in (("AGREES", GOOD), ("CHECK PVT", SERIOUS), ("outdated", WARN), ("not run", NEUTRAL)):
    chip(ge, f"B{_r}:{G2[-1]}{_r}", v_, stl)


def two_heads(r, first, groups):
    """Header over pairs of columns, one column per gas well."""
    hdr(ge, r - 1, 1, first)
    hdr(ge, r - 2, 1, "", dark=True)
    ge.row_dimensions[r - 2].height = 28
    for g_, t in enumerate(groups):
        group(ge, r - 2, 2 + NG * g_, 1 + NG * (g_ + 1), t)
        for n, w in enumerate(gas_wells):
            hdr(ge, r - 1, 2 + NG * g_ + n, f"={gwel('WELL', n)}")


heading(ge, E_IW - 3, "2.  Rate at each IWHP, at today's wellhead temperature and II", 1, 12)
two_heads(E_IW, "IWHP (psig), type your own", ("Rate (MMscf/d)", "BHP (psig)", "Against today (MMscf/d)", "1 degF moves BHP by (psi)"))
for i, h_ in enumerate(IW_):
    r = E_IW + i
    put(ge, r, 1, h_, F_IN, "#,##0", FILL_IN).alignment = CTR
    for n, w in enumerate(gas_wells):
        q_ = f"${CL(2 + n)}{r}"
        put(ge, r, 2 + n, "=" + solved(R_IW[n, i]), F_B, "0.0")
        put(ge, r, 2 + NG + n, f'=IF(ISNUMBER({q_}),{line_p(n, q_)},"")', F_CALC, "#,##0")
        put(ge, r, 2 + 2 * NG + n, f'=IF(AND(ISNUMBER({q_}),ISNUMBER({own("Q", n)})),{q_}-{own("Q", n)},"")', F_CALC, "+0.0;-0.0;0.0")
        put(ge, r, 2 + 3 * NG + n, f'=IF(AND(ISNUMBER({q_}),ISNUMBER({qx("BHP", R_IS[n, i])})),{qx("BHP", R_IW[n, i])}-{qx("BHP", R_IS[n, i])},"")', F_CALC, "0")
        chip_if(ge, f"{CL(2 + n)}{r}", f"AND(ISNUMBER({CL(2 + n)}{r}),$A{r}<N({own('TOP', n)}))", SERIOUS)
        chip_if(ge, f"{CL(2 + 3 * NG + n)}{r}", f"N({CL(2 + 3 * NG + n)}{r})>$B${E_SET['SENS']}", SERIOUS)
note(ge, f"A{E_IW + len(IW_)}", "Orange rate = two phases are possible at that IWHP. Orange psi = SENSITIVE. The maximum IWHP is on Operating_Limits; this table does not look at limits.")
heading(ge, E_DT - 3, "3.  Effect of the wellhead temperature (summer, winter, thermometer error)", 1, 12)
two_heads(E_DT, "Wellhead temperature against Wells!WHT (degF)", ("BHP at today's rate (psig)", "Rate at today's IWHP (MMscf/d)", "Rate against today (MMscf/d)"))
for i, d in enumerate(DT_):
    r = E_DT + i
    put(ge, r, 1, d, F_CALC, "+0;-0;0").alignment = CTR
    for n, w in enumerate(gas_wells):
        put(ge, r, 2 + n, "=" + qx("BHP", R_DT[n, d]), F_CALC, "#,##0")
        q_ = f"${CL(2 + NG + n)}{r}"
        put(ge, r, 2 + NG + n, f'=IF(ISNUMBER({own("II", n)}),{own("Q", n)},"")' if d == 0 else "=" + solved(R_QT[n, d]), F_B, "0.0")
        put(ge, r, 2 + 2 * NG + n, f'=IF(AND(ISNUMBER({q_}),ISNUMBER({own("Q", n)})),{q_}-{own("Q", n)},"")', F_CALC, "+0.0;-0.0;0.0")
heading(ge, E_CO - 3, "4.  Effect of the composition, at today's rate and IWHP", 1, 12)
two_heads(E_CO, "Change (CO2 takes up the difference)", ("BHP (psig)", "Against today (psi)"))
for v, t in ((1, "H2S higher"), (2, "H2S lower"), (3, "Light ends higher"), (4, "Light ends lower")):
    r = E_CO + v - 1
    put(ge, r, 1, f'="{t} by "&{es("DZ")}&" mol%"', F_CALC)
    for n, w in enumerate(gas_wells):
        put(ge, r, 2 + n, "=" + qx("BHP", R_CO[n, v]), F_CALC, "#,##0")
        put(ge, r, 2 + NG + n, f'=IF(AND(ISNUMBER({CL(2 + n)}{r}),ISNUMBER({own("BHP", n)})),{CL(2 + n)}{r}-{own("BHP", n)},"")', F_CALC, "+#,##0;-#,##0;0")
heading(ge, E_PR - 3, "5.  From wellhead to mid-perf, selected well", 1, 12)
put(ge, E_PR - 2, 1, f'={es("SHOW")}&" at the test point"', F_B, border=NOB)
for j, h in enumerate(("Depth, TVD (ft)", "Pressure (psig)", "Gas temperature (degF)", "Density (lb/ft3)", "Earth temperature (degF)"), 1):
    hdr(ge, E_PR - 1, j, h)
ge.row_dimensions[E_PR - 1].height = 30
for i in range(NPR):
    r = E_PR + i
    put(ge, r, 1, f"={i}/{NPR - 1}*{_ps('Wells', 'TVD_PERF')}", F_CALC, "#,##0").alignment = CTR
    put(ge, r, 2, "=" + (_ps("Calibration", "TEST_WHP") if i == 0 else qx("BHP", R_PF[i - 1])), F_CALC, "#,##0")
    put(ge, r, 3, "=" + (_ps("Wells", "WHT") if i == 0 else qx("BHT", R_PF[i - 1])), F_CALC, "0.0")
    put(ge, r, 4, "=" + qx("BHP", R_PD[i]), F_CALC, "0.0")
    put(ge, r, 5, f"={es('TS')}+{i}/{NPR - 1}*({_ps('Wells', 'TRES')}-{es('TS')})", F_CALC, "0.0")
heading(ge, E_MAP - 3, "6.  Phase check: where gas and liquid can stand together", 1, 12)
note(ge, f"A{E_MAP - 2}", "Dark frame = nearest to today's test point. Between the two-phase cells and high pressure lies the dense phase: heavy like a liquid, but one phase. Never let the wellhead fall into the two-phase cells.")
note(ge, f"A{E_MAP - 1}", "At the warm tip of the range a cell can still say 'one' within 2 degF of the edge. The pressure in row 'One phase at any temperature above' of table 1 covers this: keep the IWHP above it.")
for n, w in enumerate(gas_wells):
    mt = map_top(n)
    ge.row_dimensions[mt].height = 28
    hdr(ge, mt, 1, f'={gwel("WELL", n)}&": IWHP (psig) down, wellhead temperature (degF) across"')
    for j in range(NMT):
        c = put(ge, mt, 2 + j, 70 + 10 * j if n == 0 else f"={CL(2 + j)}{map_top(0)}", F_IN if n == 0 else F_CALC, "0", FILL_IN if n == 0 else FILL_H)
        c.alignment = CTR
    for i in range(NMP):
        r = mt + 1 + i
        put(ge, r, 1, 850 + 50 * i if n == 0 else f"=A{map_top(0) + 1 + i}", F_IN if n == 0 else F_CALC, "#,##0", FILL_IN if n == 0 else None).alignment = CTR
        for j in range(NMT):
            m_ = f"AG_Calc!$F${R_MAP[n, i, j]}"
            put(ge, r, 2 + j, f'=IF(ISNUMBER({m_}),IF({m_}=1,"two phases","one"),"")', F_N).alignment = CTR
    rg = f"B{mt + 1}:{CL(1 + NMT)}{mt + NMP}"
    near_ = (f"AND(ABS(B${mt}-{own('T', n)})<=(${CL(1 + NMT)}${mt}-$B${mt})/{2 * (NMT - 1)},ABS($A{mt + 1}-{own('H', n)})<=($A${mt + NMP}-$A${mt + 1})/{2 * (NMP - 1)})")
    _k = Side(style="thin", color=INK)
    ge.conditional_formatting.add(rg, FormulaRule(formula=[near_], border=Border(left=_k, right=_k, top=_k, bottom=_k)))
    chip(ge, rg, "two phases", SERIOUS)
heading(ge, E_CP, "7.  Components: use the same in PROSPER's equation-of-state input (Peng-Robinson)", 1, 13)
for j, h in enumerate(["Component"] + [f"{w} (mol%)" for w in gas_wells] + ["Tc (degF)", "Pc (psia)", "Acentric factor", "Molecular weight", "Vc (ft3/lbmol)", "Volume constant c1", "kij with CO2", "kij with H2S", "kij with CH4", "kij with C2H6"], 1):
    hdr(ge, E_CP + 1, j, h)
ge.row_dimensions[E_CP + 1].height = 30
KIJ_ = [[0, .0974, .105, .130], [.0974, 0, .080, .0833], [.105, .080, 0, .003], [.130, .0833, .003, 0]]
for i, (nm, tc, pc, w_, mw_, vc, c1_) in enumerate((("CO2", 87.91, 1069.99, .22394, 44.0095, 1.5071, .0070), ("H2S", 212.45, 1305.3, .1005, 34.0809, 1.5726, .0112), ("CH4", -116.66, 667.06, .01142, 16.0428, 1.5778, .0116), ("C2H6", 89.91, 706.65, .0995, 30.069, 2.3336, .0100))):
    r = E_CP + 2 + i
    put(ge, r, 1, nm, F_B)
    for n in range(NG):
        put(ge, r, 2 + n, "=" + own(("CO2", "H2S", "C1", "C2")[i], n), F_CALC, "0.00")
    for j, (v, fm) in enumerate(((tc, "0.0"), (pc, "#,##0.0"), (w_, "0.0000"), (mw_, "0.000"), (vc, "0.000"), (c1_, "0.0000"))):
        put(ge, r, 4 + j, v, F_IN, fm)
    for j in range(4):
        put(ge, r, 10 + j, KIJ_[i][j] if j > i else f"={CL(10 + i)}{E_CP + 2 + j}" if j < i else 0, F_IN if j > i else F_CALC, "0.0000")
note(ge, f"A{E_CP + 6}", "c1 belongs to the volume correction used here (Abudour et al.), fitted to pure-component reference densities. It is NOT PROSPER's volume shift: there, use PROSPER's own shift and compare the BHP in table 1.")
note(ge, f"A{E_CP + 7}", "Not covered: water and hydrates (keep the gas dry), corrosion, air or nitrogen in the gas, and choke loss below the IWHP gauge.")

# charts: working columns far right, #N/A = no point on purpose
XC = 30
xcol = lambda j: CL(XC + j)
for j, h in enumerate(["IWHP"] + [f"{w}" for w in gas_wells] + ["Today, IWHP"] + [f"{w} today" for w in gas_wells] + ["Wellhead temp"] + [f"{w}  " for w in gas_wells]):
    hdr(ge, 4, XC + j, h, 12)
for i in range(len(IW_)):
    put(ge, 5 + i, XC, f"=$A${E_IW + i}", F_N, "0", border=NOB)
    for n in range(NG):
        put(ge, 5 + i, XC + 1 + n, f"=IF(ISNUMBER(${CL(2 + n)}${E_IW + i}),${CL(2 + n)}${E_IW + i},NA())", F_N, "0.0", border=NOB)
for m in range(NG):
    put(ge, 5 + m, XC + 1 + NG, f'=IF(ISNUMBER({own("H", m)}),{own("H", m)},0)', F_N, "0", border=NOB)
    for n in range(NG):
        put(ge, 5 + m, XC + 2 + NG + n, f'=IF(ISNUMBER({own("Q", n)}),{own("Q", n)},NA())' if m == n else "=NA()", F_N, "0.0", border=NOB)
for i in range(len(DT_)):
    put(ge, 5 + i, XC + 2 + 2 * NG, f"={own('T', 0)}+$A${E_DT + i}", F_N, "0", border=NOB)
    for n in range(NG):
        put(ge, 5 + i, XC + 3 + 2 * NG + n, f"=IF(ISNUMBER(${CL(2 + NG + n)}${E_DT + i}),${CL(2 + NG + n)}${E_DT + i},NA())", F_N, "0.0", border=NOB)
ge.conditional_formatting.add(f"{xcol(0)}5:{xcol(3 + 3 * NG)}14", FormulaRule(formula=[f"ISNA({xcol(0)}5)"], font=Font(name=FONT, color="E3E8EF")))
GCOL = ["257DE0", "F47230"]


def xy_chart(ws, title, x_cm, row, series, xt, yt, w=16, h=9, y0=None, yrev=False, fmx="#,##0", fmy="#,##0"):
    """series = (x column, y column, first row, last row, kind line/marker, colour); the title comes from the header row above."""
    c = ScatterChart()
    c.title, c.x_axis.title, c.y_axis.title = title, xt, yt
    for xc, yc, r1, r2, kind, colr, hd in series:
        s_ = Series(Reference(ws, min_col=yc, min_row=r1, max_row=r2), Reference(ws, min_col=xc, min_row=r1, max_row=r2), title=hd)
        if any(w in hd for w in gas_wells):            # a renamed well keeps its name in the chart
            s_.tx = SeriesLabel(strRef=StrRef(f"'{ws.title}'!${CL(yc)}${r1 - 1}"))
        style_series(s_, kind, colr, 2 if kind == "line" else 9)
        c.series.append(s_)
    c.height, c.width = h, w
    chart_style(c)
    c.x_axis.number_format, c.y_axis.number_format = fmx, fmy
    if y0 is not None:
        c.y_axis.scaling.min = y0
    if yrev:
        c.y_axis.scaling.orientation = "maxMin"
    c.roundedCorners = False
    c.title.overlay = c.x_axis.title.overlay = c.y_axis.title.overlay = c.legend.overlay = False
    c.x_axis.delete = c.y_axis.delete = False
    if len(series) == 1:
        c.legend = None
    ws.add_chart(c, at_cm(ws, x_cm, row, w, h))
    return c


def col_cm(ws, c):                                    # left edge of a column, cm
    return sum(int((ws.column_dimensions[CL(i)].width or 8.43) * 7 + 5) for i in range(1, c)) / 96 * 2.54


_x0 = col_cm(ge, 11)
xy_chart(ge, "Rate against IWHP", _x0, E_IW - 3, [(XC, XC + 1 + n, 5, 4 + len(IW_), "line", GCOL[n], w) for n, w in enumerate(gas_wells)] +
         [(XC + 1 + NG, XC + 2 + NG + n, 5, 4 + NG, "marker", GCOL[n], f"{w} today") for n, w in enumerate(gas_wells)], "IWHP (psig)", "Rate (MMscf/d)", y0=0, fmy="0").x_axis.scaling.min = 1000
xy_chart(ge, "Rate at today's IWHP against wellhead temperature", _x0 + 16.6, E_IW - 3, [(XC + 2 + 2 * NG, XC + 3 + 2 * NG + n, 5, 4 + len(DT_), "line", GCOL[n], w) for n, w in enumerate(gas_wells)], "Wellhead temperature (degF)", "Rate (MMscf/d)", y0=0, fmy="0")
xy_chart(ge, "Pressure against depth, selected well", _x0, E_CO, [(2, 1, E_PR, E_PR + NPR - 1, "line", GCOL[0], "Pressure")], "Pressure (psig)", "Depth, TVD (ft)", h=10, y0=0, yrev=True)
xy_chart(ge, "Temperature against depth, selected well", _x0 + 16.6, E_CO, [(3, 1, E_PR, E_PR + NPR - 1, "line", GCOL[0], "Gas"), (5, 1, E_PR, E_PR + NPR - 1, "line", MUTED, "Earth")], "Temperature (degF)", "Depth, TVD (ft)", h=10, y0=0, yrev=True)
ge.freeze_panes = "B4"
finish(ge, 90)

# ---------------------------------------------------------------- AG_SRIT_Data
band(gd, "Acid-gas SRIT data  \u00b7  one row per approved step", len(GDC))
note(gd, "A2", "Type or paste into columns A to H only. Rate in MMscf/d, surface readings only: the BHP comes from the equation of state on Acid_Gas_EOS. The wellhead temperature is required for every step. Steps of one well that are at most 7 days apart form one test (SRIT_Analysis!B10).")
note(gd, "A3", "The rows marked EXAMPLE are not RLIC data: clear them (A to H) before you enter real tests.")
for c1, c2, t in ((9, 16, "Calculated"), (17, 24, "Working columns")):
    group(gd, 3, c1, c2, t)
for j, (k, h, w, f_) in enumerate(GDC, 1):
    hdr(gd, 4, j, h, w)
    c = gd.cell(5, j, k)
    c.font, c.fill, c.alignment = F_KEY, FILL_KEY, Alignment(horizontal="center")
gd.row_dimensions[4].height = 58
G_BY = 11                                             # by-well table on AG_SRIT: first row
G_T0 = G_BY + NG + 25                                 # test table: first row
GTC = [("AT_WELL", "Well", None), ("AT_DATE", "Test date", "dd-mmm-yyyy"), ("AT_NO", "Test no.", "0"), ("AT_RESULT", "Result", None), ("AT_N", "Steps used", "0"), ("AT_II", "II (MMscf/d per psi)", "0.0000"), ("AT_PM", "\u00b1 (95 %)", "0.0000"),
       ("AT_PRES", "Reservoir pressure (psig)", "#,##0"), ("AT_PRPM", "\u00b1 (95 %)", "0"), ("AT_II2", "II if the wellhead were warmer", "0.0000"), ("AT_PRES2", "Reservoir pressure if warmer (psig)", "#,##0"),
       ("AT_HMIN", "Lowest IWHP (psig)", "#,##0"), ("AT_TOP", "One phase above (psig)", "#,##0"), ("AT_QMAX", "Highest rate (MMscf/d)", "0.0"), ("AT_DATA", "Data", None), ("AT_USE", "Usable?", None),
       ("AT_WN", "Gas well no.", "0"), ("AT_SX", "Sum q", "0.00"), ("AT_SXX", "Sum q2", "0.00"), ("AT_SY", "Sum y", "0.0"), ("AT_SXY", "Sum q y", "0.0"), ("AT_SYY", "Sum y2", "0"), ("AT_SY2", "Sum y, warmer", "0.0"), ("AT_SXY2", "Sum q y, warmer", "0.0"),
       ("AT_B", "Slope", "0.000"), ("AT_B2", "Slope, warmer", "0.000"), ("AT_SE", "Scatter (psi)", "0.0"), ("AT_OKD", "Date if usable", "0")]
GT = {k: CL(i) for i, (k, *_r) in enumerate(GTC, 1)}
gtr = lambda k: f"AG_SRIT!${GT[k]}${G_T0}:${GT[k]}${G_T0 + NGT - 1}"
GEX = [(gas_wells[0], dt.date(2026, 4, 14), i + 1, *x, "EXAMPLE - made up: low IWHP, near the critical point") for i, x in enumerate(((12, 1066, 96), (15, 1084, 97), (18, 1109, 98), (21, 1145, 99), (24, 1199, 100)))] + \
      [(gas_wells[0], dt.date(2026, 10, 20), i + 1, *x, "EXAMPLE - made up: higher IWHP, dense phase") for i, x in enumerate(((28, 1283, 100), (30, 1336, 100), (32, 1401, 100), (34, 1470, 100), (36.5, 1571, 100)))]
for i in range(NGS):
    r = GD0 + i
    V = {k: f"${a}{r}" for k, a in GC.items()}
    ex = GEX[i] if i < len(GEX) else None
    vals = dict(zip(("AS_WELL", "AS_DATE", "AS_STEP", "AS_RATE", "AS_WHP", "AS_WHT"), ex[:6]), AS_USE="Y", AS_NOTE=ex[6]) if ex else {}
    for j, (k, h, w, f_) in enumerate(GDC[:8], 1):
        c = put(gd, r, j, vals.get(k), F_IN, f_, border=ROWLINE)
        if k in ("AS_WELL", "AS_DATE", "AS_STEP", "AS_USE"):
            c.alignment = Alignment(horizontal="center")
    a, b, up = R_SR + 2 * i, R_SR + 2 * i + 1, r - 1
    Tc_ = GC["AS_TEST"]
    prev = f'LOOKUP(2,1/(($A$5:$A{up}={V["AS_WELL"]})*ISNUMBER(${Tc_}$5:${Tc_}{up})*(ABS(INT($B$5:$B{up})-INT({V["AS_DATE"]}))<=N(SRIT_Analysis!$B$10))),${Tc_}$5:${Tc_}{up})'
    shut = f'AND(ISNUMBER({V["AS_RATE"]}),N({V["AS_RATE"]})=0)'
    good = f"{V['AS_OK']}=1"
    per_well = lambda f_: f"IF({V['AS_WN']}=1,{f_(0)},{f_(1)})" if NG == 2 else f_(0)
    tt = f"INDEX({gtr('AT_B')},{V['AS_TEST']})"
    mean = lambda k: f"INDEX({gtr(k)},{V['AS_TEST']})/INDEX({gtr('AT_N')},{V['AS_TEST']})"
    F = {"AS_TEST": f'=IF(AND({V["AS_WELL"]}<>"",ISNUMBER({V["AS_DATE"]}),NOT({shut})),IFERROR({prev},MAX(${Tc_}$5:${Tc_}{up})+1),"")',
         "AS_WN": f'=IF({V["AS_WELL"]}="","",IFERROR(MATCH({V["AS_WELL"]},Wells!$B${GW0}:$B${GWN},0),""))',
         "AS_FRIC": f"={qx('FRIC', a)}", "AS_BHT": f"={qx('BHT', a)}", "AS_BHP": f"={qx('BHP', a)}", "AS_BHP2": f"={qx('BHP', b)}",
         "AS_OK": f'=IF(AND(ISNUMBER({V["AS_TEST"]}),ISNUMBER({V["AS_BHP"]}),ISNUMBER({V["AS_BHP2"]})),IF(AND(UPPER({V["AS_USE"]})<>"N",{V["AS_TEST"]}<={NGT}),1,0),0)',
         "AS_Y": f'=IF({good},{per_well(lambda n: psi_of(n, V["AS_BHP"]))},"")', "AS_Y2": f'=IF({good},{per_well(lambda n: psi_of(n, V["AS_BHP2"]))},"")',
         "AS_QQ": f'=IF({good},{V["AS_RATE"]}^2,"")', "AS_QY": f'=IF({good},{V["AS_RATE"]}*{V["AS_Y"]},"")', "AS_YY": f'=IF({good},{V["AS_Y"]}^2,"")', "AS_QY2": f'=IF({good},{V["AS_RATE"]}*{V["AS_Y2"]},"")',
         "AS_LINE": f'=IF({good},IF(ISNUMBER({tt}),{per_well(lambda n: p_of(n, f"({mean("AT_SY")}+{tt}*({V["AS_RATE"]}-{mean("AT_SX")}))"))},""),"")',
         "AS_MISS": f'=IF(ISNUMBER({V["AS_LINE"]}),{V["AS_BHP"]}-{V["AS_LINE"]},"")',
         "AS_STATUS": f'=IF(COUNTA($A{r}:$F{r})=0,"",IF({shut},"shut-in",IF(AND(ISNUMBER({V["AS_RATE"]}),ISNUMBER({V["AS_WHP"]}),NOT(ISNUMBER({V["AS_WHT"]}))),"TEMPERATURE?",IF(NOT(AND(ISNUMBER({V["AS_TEST"]}),ISNUMBER({V["AS_BHP"]}))),"CHECK ROW",IF({V["AS_OK"]}=0,"not used",'
                      f'IF({V["AS_WHP"]}<N({per_well(lambda n: ei("TOP", n))}),"2 PHASES POSSIBLE","used"))))))'}
    for j, (k, h, w, f_) in enumerate(GDC, 1):
        if j > 8:
            c = put(gd, r, j, F[k], F_LINK if k in ("AS_FRIC", "AS_BHT", "AS_BHP", "AS_BHP2") else F_N if j > 16 else F_CALC, f_, border=ROWLINE)
            if k in ("AS_TEST", "AS_STATUS"):
                c.alignment = Alignment(horizontal="center")
for col_, lst in (("A", f"=Wells!$B${GW0}:$B${GWN}"), ("G", '"Y,N"')):
    d_ = DataValidation(type="list", formula1=lst, allow_blank=True)
    gd.add_data_validation(d_)
    d_.add(f"{col_}{GD0}:{col_}{GD1}")
for v_, st__ in (("used", GOOD), ("2 PHASES POSSIBLE", SERIOUS), ("not used", NEUTRAL), ("shut-in", NEUTRAL), ("CHECK ROW", BAD), ("TEMPERATURE?", BAD)):
    chip(gd, f"{GC['AS_STATUS']}{GD0}:{GC['AS_STATUS']}{GD1}", v_, st__)
chip_if(gd, f"H{GD0}:H{GD1}", f'LEFT(H{GD0},7)="EXAMPLE"', WARN)
gd.freeze_panes = f"D{GD0}"
finish(gd, 90)

# ---------------------------------------------------------------- AG_SRIT
band(gs, "Acid-gas SRIT analysis  \u00b7  II, reservoir pressure, and whether the test can be trusted", 16)
note(gs, "A2", "Each test: a straight line through BHP and rate gives reservoir pressure and II, as for the water wells. The BHP is calculated from surface readings, so the wellhead temperature decides how good the test is.")
note(gs, "A3", "Every test is therefore calculated twice: as typed, and with the wellhead warmer by the error in B5. When II or reservoir pressure moves too far, the test is marked TEMPERATURE-SENSITIVE and not used.")
for c_ in range(1, len(GTC) + 1):
    gs.column_dimensions[CL(c_)].width = 13
gs.column_dimensions["A"].width = 44
gs.column_dimensions["D"].width = 26
hdr(gs, 4, 1, "Settings")
hdr(gs, 4, 2, "Value")
for r, lab, v, fm, t in ((5, "Error of the wellhead thermometer (degF)", 1, "0.0", "Assumed. A calibrated transmitter in a thermowell can hold 1 degF; a strap-on sensor often cannot."),
                         (6, "Reservoir pressure may move by at most (psi)", 100, "0", "Assumed. II may move by at most 25 %.")):
    put(gs, r, 1, lab, F_CALC)
    put(gs, r, 2, v, F_IN, fm, FILL_ASSUME).alignment = CTR
    note(gs, f"D{r}", t)
note(gs, "A7", "The \u00b1 covers scatter only. Against the CoolProp reference equations the model itself makes II 10 to 12 % too low (60 % CO2, 30 % H2S, 90 to 100 F): compare one test with the next.")
heading(gs, G_BY - 3, "1.  By well: latest test that can be used", 1, 16)
for c1, c2, t in ((1, 3, ""), (4, 9, "Latest usable test"), (10, 13, "Model today"), (14, 16, "")):
    group(gs, G_BY - 2, c1, c2, t)
for j, h in enumerate(("Well", "Tests", "Usable tests", "What to do", "Test date", "II (MMscf/d per psi)", "\u00b1 (95 %)", "Reservoir pressure (psig)", "\u00b1 (95 %)", "Wells!PRES (psig)", "SRIT minus Wells!PRES (psi)", "II today", "SRIT II against today", "Data", "", "Test no."), 1):
    hdr(gs, G_BY - 1, j, h)
gs.row_dimensions[G_BY - 1].height = 44
gtl = lambda k: gtr(k).replace("AG_SRIT!", "")
for n, w in enumerate(gas_wells):
    r = G_BY + n
    at = lambda k: f"INDEX({gtl(k)},$P{r})"
    has = f"N($P{r})>0"
    put(gs, r, 1, f"={gwel('WELL', n)}", F_LINK)
    put(gs, r, 2, f"=COUNTIF({gtl('AT_WELL')},$A{r})", F_CALC, "0").alignment = CTR
    put(gs, r, 3, f"=SUMPRODUCT(({gtl('AT_WELL')}=$A{r})*({gtl('AT_OKD')}>0))", F_CALC, "0").alignment = CTR
    put(gs, r, 16, f"=SUMPRODUCT(MAX(({gtl('AT_WELL')}=$A{r})*({gtl('AT_OKD')}>0)*({gtl('AT_OKD')}=SUMPRODUCT(MAX(({gtl('AT_WELL')}=$A{r})*{gtl('AT_OKD')})))*{gtl('AT_NO')}))", F_N, "0")
    for c_, k, fm in ((5, "AT_DATE", "dd-mmm-yyyy"), (6, "AT_II", "0.0000"), (7, "AT_PM", "0.0000"), (8, "AT_PRES", "#,##0"), (9, "AT_PRPM", "0"), (14, "AT_DATA", None)):
        put(gs, r, c_, f'=IF({has},{at(k)},"")', F_CALC, fm).alignment = CTR if c_ in (5, 14) else Alignment(horizontal="right", vertical="center")
    put(gs, r, 10, f"={gwel('PRES', n)}", F_LINK, "#,##0")
    put(gs, r, 11, f'=IF(ISNUMBER(H{r}),H{r}-J{r},"")', F_CALC, "+#,##0;-#,##0;0")
    put(gs, r, 12, f"={ei('II', n)}", F_LINK, "0.0000")
    put(gs, r, 13, f'=IF(AND(ISNUMBER(F{r}),ISNUMBER(L{r})),F{r}/L{r}-1,"")', F_CALC, "+0.0%;-0.0%;0.0%")
    put(gs, r, 15, None)
    put(gs, r, 4, f'=IF(B{r}=0,"Enter tests",IF(C{r}=0,"No usable test: see note",IF(N{r}="EXAMPLE","EXAMPLE data",IF(ABS(K{r})<=$B$6,"Pres agrees","Set Wells!PRES to "&FIXED(H{r},0)))))', F_B)
    for c_ in (1, 4, 10, 11, 12, 13, 16):
        gs.cell(r, c_).alignment = Alignment(horizontal="left" if c_ in (1, 4) else "right", vertical="center")
    gs.row_dimensions[r].height = 18
_nt = G_BY + NG
note(gs, f"A{_nt}", "No usable test? Repeat it with all steps at higher IWHP, on a cool day, and with a calibrated wellhead thermometer; table 2 on Acid_Gas_EOS shows from which IWHP 1 degF stops mattering. A downhole gauge would end the question.")
heading(gs, G_T0 - 4, "2.  All tests", 1, 16)
for c1, c2, t in ((1, 5, "Test"), (6, 9, "Straight line, as typed"), (10, 11, "With the thermometer error"), (12, 13, "Phase"), (14, 16, ""), (17, 28, "Working columns")):
    group(gs, G_T0 - 3, c1, c2, t)
for j, (k, h, f_) in enumerate(GTC, 1):
    hdr(gs, G_T0 - 2, j, h)
    c = gs.cell(G_T0 - 1, j, k)
    c.font, c.fill, c.alignment = F_KEY, FILL_KEY, Alignment(horizontal="center")
gs.row_dimensions[G_T0 - 2].height = 44
for i in range(NGT):
    r = G_T0 + i
    V = {k: f"${a}{r}" for k, a in GT.items()}
    k_, on = V["AT_NO"], f'{V["AT_WELL"]}=""'
    sm_ = lambda k: f'=IF({on},"",SUMIFS({gdr(k)},{gdr("AS_TEST")},{k_},{gdr("AS_OK")},1))'
    N_, den = V["AT_N"], f"({V['AT_N']}*{V['AT_SXX']}-{V['AT_SX']}^2)"
    pw = lambda e: f"IF({V['AT_WN']}=1,{p_of(0, e)},{p_of(1, e)})" if NG == 2 else p_of(0, e)
    F = {"AT_WELL": f'=IFERROR(INDEX({gdr("AS_WELL")},MATCH({k_},{gdr("AS_TEST")},0)),"")', "AT_DATE": f'=IFERROR(INT(INDEX({gdr("AS_DATE")},MATCH({k_},{gdr("AS_TEST")},0))),"")', "AT_NO": i + 1,
         "AT_WN": f'=IF({on},"",IFERROR(MATCH({V["AT_WELL"]},Wells!$B${GW0}:$B${GWN},0),""))', "AT_N": f'=IF({on},"",COUNTIFS({gdr("AS_TEST")},{k_},{gdr("AS_OK")},1))',
         "AT_SX": sm_("AS_RATE"), "AT_SXX": sm_("AS_QQ"), "AT_SY": sm_("AS_Y"), "AT_SXY": sm_("AS_QY"), "AT_SYY": sm_("AS_YY"), "AT_SY2": sm_("AS_Y2"), "AT_SXY2": sm_("AS_QY2"),
         "AT_B": f'=IF({on},"",IF({N_}>=2,IF({den}>0,({N_}*{V["AT_SXY"]}-{V["AT_SX"]}*{V["AT_SY"]})/{den},""),""))', "AT_B2": f'=IF({on},"",IF({N_}>=2,IF({den}>0,({N_}*{V["AT_SXY2"]}-{V["AT_SX"]}*{V["AT_SY2"]})/{den},""),""))',
         "AT_SE": f'=IF(ISNUMBER({V["AT_B"]}),IF({N_}>=3,SQRT(MAX(0,{V["AT_SYY"]}-({V["AT_SY"]}-{V["AT_B"]}*{V["AT_SX"]})/{N_}*{V["AT_SY"]}-{V["AT_B"]}*{V["AT_SXY"]})/({N_}-2)),""),"")',
         "AT_II": f'=IF(AND(ISNUMBER({V["AT_B"]}),N({N_})>=3),IF({V["AT_B"]}>0,1/{V["AT_B"]},""),"")', "AT_II2": f'=IF(AND(ISNUMBER({V["AT_B2"]}),N({N_})>=3),IF({V["AT_B2"]}>0,1/{V["AT_B2"]},"negative"),"")',
         "AT_PM": f'=IF(ISNUMBER({V["AT_II"]}),TINV(0.05,{N_}-2)*{V["AT_SE"]}*SQRT({N_}/{den})*{V["AT_II"]}^2,"")', "AT_PRPM": f'=IF(ISNUMBER({V["AT_II"]}),TINV(0.05,{N_}-2)*{V["AT_SE"]}*SQRT({V["AT_SXX"]}/{den}),"")',
         "AT_PRES": f'=IF(AND(ISNUMBER({V["AT_II"]}),N({V["AT_SY"]})-N({V["AT_B"]})*N({V["AT_SX"]})>0),{pw("((" + V["AT_SY"] + "-" + V["AT_B"] + "*" + V["AT_SX"] + ")/" + N_ + ")")},"")',
         "AT_PRES2": f'=IF(AND(ISNUMBER({V["AT_II2"]}),N({V["AT_SY2"]})-N({V["AT_B2"]})*N({V["AT_SX"]})>0),{pw("((" + V["AT_SY2"] + "-" + V["AT_B2"] + "*" + V["AT_SX"] + ")/" + N_ + ")")},"")',
         "AT_HMIN": f'=IF(N({N_})>0,MIN(IF(({gdr("AS_TEST")}={k_})*({gdr("AS_OK")}=1),{gdr("AS_WHP")})),"")',
         "AT_TOP": f'=IF({on},"",IF(ISNUMBER({V["AT_WN"]}),IF({V["AT_WN"]}=1,{ei("TOP", 0)},{ei("TOP", NG - 1)}),""))',
         "AT_QMAX": f'=IF(N({N_})>0,MAX(IF(({gdr("AS_TEST")}={k_})*({gdr("AS_OK")}=1),{gdr("AS_RATE")})),"")',
         "AT_DATA": f'=IF({on},"",IF(COUNTIFS({gdr("AS_TEST")},{k_},{gdr("AS_NOTE")},"EXAMPLE*")>0,"EXAMPLE","real"))',
         "AT_RESULT": f'=IF({on},"",IF({N_}<3,"TOO FEW STEPS",IF(N({V["AT_HMIN"]})<N({V["AT_TOP"]}),"2 PHASES POSSIBLE",IF(NOT(ISNUMBER({V["AT_PRES"]})),"NOT POSSIBLE",IF(NOT(ISNUMBER({V["AT_PRES2"]})),"TEMPERATURE-SENSITIVE",'
                      f'IF(OR(ABS({V["AT_PRES2"]}-{V["AT_PRES"]})>$B$6,ABS({V["AT_II2"]}/{V["AT_II"]}-1)>0.25),"TEMPERATURE-SENSITIVE",IF(OR({V["AT_PRPM"]}>$B$6,{V["AT_PM"]}>0.5*{V["AT_II"]}),"WEAK","GOOD")))))))',
         "AT_USE": f'=IF({on},"",IF({V["AT_RESULT"]}="GOOD","YES","no"))', "AT_OKD": f'=IF({V["AT_RESULT"]}="GOOD",IF(AND({V["AT_DATA"]}="EXAMPLE",COUNTIFS({gtl("AT_WELL")},{V["AT_WELL"]},{gtl("AT_DATA")},"real")>0),0,{V["AT_DATE"]}),0)'}
    for j, (k, h, f_) in enumerate(GTC, 1):
        c = put(gs, r, j, F[k], F_N if j > 16 else F_B if k in ("AT_II", "AT_PRES") else F_CALC, f_, border=ROWLINE)
        if k in ("AT_HMIN", "AT_QMAX"):
            array(gs, r, j, F[k])
        c.alignment = CTR if k in ("AT_DATE", "AT_NO", "AT_RESULT", "AT_N", "AT_DATA", "AT_USE") else Alignment(horizontal="left", indent=1) if k == "AT_WELL" else Alignment(horizontal="right")
_rs = f"{GT['AT_RESULT']}{G_T0}:{GT['AT_RESULT']}{G_T0 + NGT - 1}"
for v_, stl in (("GOOD", GOOD), ("WEAK", WARN), ("TOO FEW STEPS", WARN), ("TEMPERATURE-SENSITIVE", SERIOUS), ("2 PHASES POSSIBLE", SERIOUS), ("NOT POSSIBLE", BAD)):
    chip(gs, _rs, v_, stl)
chip(gs, f"{GT['AT_USE']}{G_T0}:{GT['AT_USE']}{G_T0 + NGT - 1}", "YES", GOOD)
chip(gs, f"{GT['AT_DATA']}{G_T0}:{GT['AT_DATA']}{G_T0 + NGT - 1}", "EXAMPLE", ("E8EFFD", "1D4ED8"))
XS = 34                                               # chart columns
SER = [(f"{w}, usable", f'AND({{w}}=$A${G_BY + n},{{u}}="YES")') for n, w in enumerate(gas_wells)] + [("not usable", '{u}="no"')]
hdr(gs, 4, XS, "Year", 12)
for m, k in enumerate(("AT_II", "AT_PRES")):
    for s_i, (h, cond) in enumerate(SER):
        hdr(gs, 4, XS + 1 + m * len(SER) + s_i, h, 12)
for i in range(NGT):
    r, t = 5 + i, G_T0 + i
    w_, u_ = f"${GT['AT_WELL']}${t}", f"${GT['AT_USE']}${t}"
    d0 = f"IF(ISNUMBER(${GT['AT_DATE']}${t}),${GT['AT_DATE']}${t},IF(COUNT({gtl('AT_DATE')})>0,MAX({gtl('AT_DATE')}),Daily_Monitor!$A${R0}))"
    put(gs, r, XS, "=" + decimal_year(d0), F_N, "0.00", border=NOB)
    for m, k in enumerate(("AT_II", "AT_PRES")):
        v_ = f"${GT[k]}${t}"
        for s_i, (h, cond) in enumerate(SER):
            put(gs, r, XS + 1 + m * len(SER) + s_i, f"=IF(AND({cond.format(w=w_, u=u_)},ISNUMBER({v_})),{v_},NA())", F_N, "0.0000" if m == 0 else "0", border=NOB)
gs.conditional_formatting.add(f"{CL(XS)}5:{CL(XS + 2 * len(SER))}{4 + NGT}", FormulaRule(formula=[f"ISNA({CL(XS)}5)"], font=Font(name=FONT, color="E3E8EF")))
for m, (t, yt) in enumerate((("II of each acid-gas SRIT", "II (MMscf/d per psi)"), ("Reservoir pressure of each acid-gas SRIT", "Reservoir pressure (psig)"))):
    c_ = xy_chart(gs, t, 0.3 + 19 * m, G_BY + NG + 2, [(XS, XS + 1 + m * len(SER) + s_i, 5, 4 + NGT, "marker", (GCOL + ["B8C1CE"])[s_i], h) for s_i, (h, _c) in enumerate(SER)], "Year", yt, w=18.4, h=9.4, y0=0, fmx="0", fmy="0.00" if m == 0 else "#,##0")
    c_.x_axis.majorUnit = 1
gs.freeze_panes = "B4"
finish(gs, 90)

# ---------------------------------------------------------------- Operating_Limits
OW = 26
band(ol, "Operating limits  \u00b7  the highest rate and IWHP each well may use", OW)
note(ol, "A2", "Type your limits in the blue fields. C5 and C6 apply to water injectors, C9 to the CO2 wells. The fracture gradient is never assumed: until it is known a well shows LIMITS MISSING and gets no allowed rate.")
hdr(ol, 4, 1, "Settings")
hdr(ol, 4, 2, None)
hdr(ol, 4, 3, "Value")
setting(ol, 5, "Fracture gradient (psi/ft)", None, "0.000", FILL_IN, "Used for every water injector left blank below. Fracture pressure / mid-perf TVD, absolute pressure. From your minifrac, leak-off or step-rate tests.")
setting(ol, 6, "Maximum IWHP, water (psig)", 600, "#,##0", FILL_IN, "Your value: maximum allowable IWHP for any water injector. Used for every water injector left blank below.")
setting(ol, 7, "Margin below fracture (psi)", 100, "0", FILL_ASSUME, "Assumed: replace with your own rule. Allowed BHP = fracture pressure minus this margin.")
setting(ol, 8, "Erosional constant C", 100, "0", FILL_ASSUME, "Assumed: API RP 14E velocity limit C / square root of density. 100 is the usual value for continuous service without solids.")
setting(ol, 9, "Maximum IWHP, CO2 wells (psig)", 1600, "#,##0", FILL_IN, "Your value: maximum allowable IWHP for the CO2 wells. Type their fracture gradients in the table below.")
limit_check(ol, f"C5 C{O0}:C{O2}", 0.4, 1.5, "Fracture gradient (psi/ft)")
limit_check(ol, f"C6 C9 D{O0}:D{O2}", 1, 15000, "Maximum IWHP (psig)")
limit_check(ol, f"E{O0}:E{O2}", 0, 1000000, "Maximum rate")
limit_check(ol, "C7", 0, 2000, "Margin (psi)")
limit_check(ol, "C8", 50, 500, "Erosional constant C")
for c1, c2, t in ((1, 2, ""), (3, 5, "Your limits, per well"), (6, 6, ""), (7, 10, "Limits used"), (11, 14, "Today (test point)"), (15, 17, "Rate at each limit"), (18, 21, "Allowed operation"),
                  (22, 23, "Room left"), (24, 26, "History, all days with injection"), (27, 34, "PROSPER (macro 'Limits in PROSPER')"), (35, 43, "Working columns")):
    group(ol, OK_ - 2, c1, c2, t)
put_table(ol, OLC, OK_ - 1, OK_, 44)
for w in ALL_W:
    r, cr, wr, gas = OROW[w], CROW[w], WROW[w], w in gas_wells
    V = {k: f"${a}{r}" for k, a in OC.items()}
    II, PH, PR, KF, QT, HT = (cref(k, cr) for k in ("II_CAL", "PH", "PRES", "KFRIC", "TEST_RATE", "TEST_WHP"))
    rate_, whp_ = drng(w, "Rate"), drng(w, "IWHP")
    num = lambda *k: "AND(" + ",".join(f"ISNUMBER({V[x]})" for x in k) + ")"
    over = lambda x, lim, tol="": f"AND(ISNUMBER({V[lim]}),N({V[x]})>N({V[lim]}){tol})"
    fg = f"IF(ISNUMBER({V['OL_FG']}),{V['OL_FG']},{'0' if gas else '$C$5'})"
    typed = f"{fg}*{wref('TVD_PERF', wr)}-14.7"
    F = {
        "OL_WELL": f"={wref('WELL', wr)}",
        # latest real SRIT in which a fracture opened: BHP of its highest step still on the line
        "OL_SD": f'=SUMPRODUCT(MAX(({tr("ST_WELL")}={V["OL_WELL"]})*({tr("ST_DATA")}="real")*ISNUMBER({tr("ST_FLO")})*{tr("ST_OKD")}))',
        "OL_SP": f'=IF({V["OL_SD"]}>0,SUMIFS({tr("ST_FLO")},{tr("ST_WELL")},{V["OL_WELL"]},{tr("ST_OKD")},{V["OL_SD"]}),"")',
        "OL_FP": f'=IF(N({fg})>0,IF(ISNUMBER({V["OL_SP"]}),MIN({typed},{V["OL_SP"]}),{typed}),{V["OL_SP"]})',
        "OL_SRC": f'=IF(ISNUMBER({V["OL_FP"]}),IF(N({fg})>0,IF({V["OL_FP"]}<{typed},"SRIT "&YEAR({V["OL_SD"]}),"gradient"),"SRIT "&YEAR({V["OL_SD"]})),"missing")',
        "OL_GLIM": f'=IF(ISNUMBER({V["OL_FP"]}),{V["OL_FP"]}-$C$7,"")',
        "OL_HLIM": f'=IF(ISNUMBER({V["OL_HMAX"]}),{V["OL_HMAX"]},IF(ISNUMBER({"$C$9" if gas else "$C$6"}),{"$C$9" if gas else "$C$6"},""))',
        "OL_Q": f"={QT}", "OL_H": f"={HT}",
        "OL_NH": f'=IF(ISNUMBER({V["OL_HLIM"]}),COUNTIFS({whp_},">"&{V["OL_HLIM"]},{rate_},">0"),"")',
        "OL_STATE": f'=IF({V["OL_RUN"]}="","NOT RUN",IF({V["OL_SIG"]}<>{V["OL_SIGNOW"]},"STALE",IF(LEFT({V["OL_RUN"]},7)="Stopped","FAILED","OK")))',
        "OL_SIGNOW": f'={cref("CAL_SIG_NOW", cr)}&"|PI="&{cref("PI_PUSH", cr)}&"|"&{cref("PI_STATE", cr)}&"|G="&{V["OL_GLIM"]}&"|H="&{V["OL_HLIM"]}&"|Q="&{V["OL_QLIM"]}',
    }
    past = lambda cond: f"({rate_}>0)*({cond})"
    if not gas:
        a_ = f"({V['OL_HLIM']}+{PH}-{PR})"
        bhp_ = f"{whp_}+{PH}-{friction_k(cr, wr, f'(ABS({rate_})+({rate_}=0))')}*{rate_}^2"      # + (rate = 0): no division by zero on days without rate
        F.update({
            "OL_G": f"={cref('PWF_TEST', cr)}",
            "OL_GR": f'=IF(ISNUMBER({V["OL_G"]}),({V["OL_G"]}+14.7)/{wref("TVD_PERF", wr)},"")',
            "OL_QF": f'=IF(AND(ISNUMBER({II}),ISNUMBER({V["OL_GLIM"]})),{II}*MAX(0,{V["OL_GLIM"]}-{PR}),"")',
            "OL_W1": f'=IF(AND(ISNUMBER({II}),ISNUMBER({V["OL_HLIM"]})),{working_rate(II, cr, wr, a_)},"")',
            "OL_W2": f'=IF(ISNUMBER({V["OL_W1"]}),IF({V["OL_W1"]}>0,{friction_k(cr, wr, V["OL_W1"])},{KF}),"")',
            "OL_QH": f'=IF(ISNUMBER({V["OL_W2"]}),{model_rate(II, V["OL_W2"], a_)},"")',
            "OL_QV": f'=IF(ISNUMBER({cref("RHO", cr)}),$C$8/SQRT({cref("RHO", cr)})*PI()/4*({wref("TBG_ID", wr)}/12)^2*86400/5.615,"")',
            "OL_QLIM": f'=IF(ISNUMBER({V["OL_QV"]}),MIN({V["OL_QV"]},{V["OL_QMAX"]}),"")',
            "OL_QA": f'=IF({num("OL_QF", "OL_QH")},MIN({V["OL_QF"]},{V["OL_QH"]},{V["OL_QLIM"]}),"")',
            "OL_BY": f'=IF(ISNUMBER({V["OL_QA"]}),IF({V["OL_QA"]}={V["OL_QF"]},"fracture",IF({V["OL_QA"]}={V["OL_QH"]},"maximum IWHP",IF({V["OL_QA"]}={V["OL_QV"]},"velocity","maximum rate"))),"")',
            "OL_HA": f'=IF(ISNUMBER({V["OL_QA"]}),IF({V["OL_BY"]}="maximum IWHP",{V["OL_HLIM"]},{iwhp_at(cr, wr, II, V["OL_QA"])}),"")',
            "OL_GA": f'=IF(ISNUMBER({V["OL_QA"]}),{PR}+{V["OL_QA"]}/{II},"")',
            "OL_GN": f'=IF(AND(ISNUMBER({V["OL_QH"]}),ISNUMBER({II})),({PR}+{V["OL_QH"]}/{II}+$C$7+14.7)/{wref("TVD_PERF", wr)},"")',
            "OL_HF": f'=IF(ISNUMBER({V["OL_QF"]}),{iwhp_at(cr, wr, II, V["OL_QF"])},"")',
            "OL_NG": f'=IF(AND(ISNUMBER({V["OL_GLIM"]}),ISNUMBER({KF})),IFERROR(SUMPRODUCT({past(f"{bhp_}>{V["OL_GLIM"]}")}),"check data"),"")',
            "OL_LAST": f'=IF(N({V["OL_NH"]})+N({V["OL_NG"]})>0,IFERROR(MAX(SUMPRODUCT(MAX({past(f"{whp_}>IF(ISNUMBER({V["OL_HLIM"]}),{V["OL_HLIM"]},1000000)")}*{DATES})),'
                       f'IF(AND(ISNUMBER({V["OL_GLIM"]}),ISNUMBER({KF})),SUMPRODUCT(MAX({past(f"{bhp_}>{V["OL_GLIM"]}")}*{DATES})),0)),""),"")',
            "OL_PD": f'=IF(AND({V["OL_STATE"]}="OK",ISNUMBER({V["OL_PQ"]}),N({V["OL_QA"]})>0),{V["OL_PQ"]}/{V["OL_QA"]}-1,"")',
            "OL_STATUS": f'=IF(NOT(ISNUMBER({II})),"NO MODEL",IF(AND(ISNUMBER({V["OL_GLIM"]}),N({V["OL_GLIM"]})<={PR}),"CHECK LIMITS",'
                         f'IF(OR({over("OL_G", "OL_GLIM")},{over("OL_H", "OL_HLIM")},{over("OL_Q", "OL_QLIM")}),"ABOVE LIMIT",IF(NOT(ISNUMBER({V["OL_QA"]})),"LIMITS MISSING",IF({V["OL_QA"]}<=0,"CHECK LIMITS","OK")))))',
            "OL_DO": f'=IF({V["OL_STATUS"]}="NO MODEL","No calibrated II: check the test point and Pres on Calibration",'
                     f'IF({V["OL_STATUS"]}="CHECK LIMITS","The well could not inject within these limits: check them and Wells!PRES",'
                     f'IF({V["OL_STATUS"]}="ABOVE LIMIT",IF({over("OL_G", "OL_GLIM")},"BHP is "&FIXED({V["OL_G"]}-{V["OL_GLIM"]},0)&" psi above the allowed BHP",'
                     f'IF({over("OL_H", "OL_HLIM")},"IWHP is "&FIXED({V["OL_H"]}-{V["OL_HLIM"]},0)&" psi above the maximum",IF({over("OL_Q", "OL_QMAX")},"Rate is above the maximum rate","Velocity is above the erosional limit")))'
                     f'&IF(ISNUMBER({V["OL_HA"]}),": reduce IWHP to "&FIXED({V["OL_HA"]},0),""),'
                     f'IF({V["OL_STATUS"]}="LIMITS MISSING","Type the "&IF(ISNUMBER({V["OL_GLIM"]}),"",IF(ISNUMBER({V["OL_HLIM"]}),"fracture gradient","fracture gradient and the "))&IF(ISNUMBER({V["OL_HLIM"]}),"","maximum IWHP")&IF(AND(ISNUMBER({V["OL_GN"]}),NOT(ISNUMBER({V["OL_GLIM"]}))),": "&FIXED({V["OL_HLIM"]},0)&" psig is safe from "&FIXED(ROUNDUP({V["OL_GN"]},3),3)&" psi/ft up",""),'
                     f'IF({V["OL_DH"]}<1,"At its limit ("&{V["OL_BY"]}&")","IWHP can go to "&FIXED({V["OL_HA"]},0)&" (+"&FIXED({V["OL_DQ"]},0)&" bbl/d), then "&{V["OL_BY"]}&" limits")))))',
        })
    else:                                              # acid gas: same logic, with the equation-of-state model of Acid_Gas_EOS
        n_ = gas_wells.index(w)
        J_, r0_ = ei("II", n_), RES[n_]
        F.update({
            "OL_G": f"={ei('BHP', n_)}",
            "OL_GR": f'=IF(ISNUMBER({V["OL_G"]}),({V["OL_G"]}+14.7)/{wref("TVD_PERF", wr)},"")',
            "OL_QF": f'=IF(AND(ISNUMBER({J_}),ISNUMBER({V["OL_GLIM"]})),{J_}*MAX(0,{psi_of(n_, V["OL_GLIM"])}-{r0_}),"")',
            "OL_QH": "=" + solved(R_HM[n_]),
            "OL_QLIM": f'=IF(ISNUMBER({V["OL_QMAX"]}),{V["OL_QMAX"]},"")',
            "OL_QA": f'=IF({num("OL_QF", "OL_QH")},MIN({V["OL_QF"]},{V["OL_QH"]},{V["OL_QLIM"]}),"")',
            "OL_BY": f'=IF(ISNUMBER({V["OL_QA"]}),IF({V["OL_QA"]}={V["OL_QF"]},"fracture",IF({V["OL_QA"]}={V["OL_QH"]},"maximum IWHP","maximum rate")),"")',
            "OL_GA": f'=IF(ISNUMBER({V["OL_QA"]}),{line_p(n_, V["OL_QA"])},"")',
            "OL_HA": f'=IF(ISNUMBER({V["OL_QA"]}),IF({V["OL_BY"]}="maximum IWHP",{V["OL_HLIM"]},{solved(R_HA[n_], "H")}),"")',
            "OL_GN": f'=IF(AND(ISNUMBER({V["OL_QH"]}),ISNUMBER({J_})),({line_p(n_, V["OL_QH"])}+$C$7+14.7)/{wref("TVD_PERF", wr)},"")',
            "OL_NG": "n/a",
            "OL_LAST": f'=IF(N({V["OL_NH"]})>0,IFERROR(SUMPRODUCT(MAX({past(f"{whp_}>{V["OL_HLIM"]}")}*{DATES})),""),"")',
            "OL_PD": f'=IF(AND({V["OL_STATE"]}="OK",ISNUMBER({V["OL_PQ"]}),N({V["OL_QA"]})>0),{V["OL_PQ"]}/{V["OL_QA"]}-1,"")',
            "OL_STATUS": f'=IF(NOT(ISNUMBER({J_})),"NO MODEL",IF(AND(ISNUMBER({V["OL_GLIM"]}),N({V["OL_GLIM"]})<={PR}),"CHECK LIMITS",'
                         f'IF(OR({over("OL_G", "OL_GLIM")},{over("OL_H", "OL_HLIM")},{over("OL_Q", "OL_QLIM")}),"ABOVE LIMIT",IF(NOT(ISNUMBER({V["OL_QA"]})),"LIMITS MISSING",IF({V["OL_QA"]}<=0,"CHECK LIMITS","OK")))))',
            "OL_DO": f'=IF({V["OL_STATUS"]}="NO MODEL","No II: see the status of this well on Acid_Gas_EOS",'
                     f'IF({V["OL_STATUS"]}="CHECK LIMITS","The well could not inject within these limits: check them and Wells!PRES",'
                     f'IF({V["OL_STATUS"]}="ABOVE LIMIT",IF({over("OL_G", "OL_GLIM")},"BHP is "&FIXED({V["OL_G"]}-{V["OL_GLIM"]},0)&" psi above the allowed BHP",'
                     f'IF({over("OL_H", "OL_HLIM")},"IWHP is "&FIXED({V["OL_H"]}-{V["OL_HLIM"]},0)&" psi above the maximum","Rate is above the maximum rate"))'
                     f'&IF(ISNUMBER({V["OL_HA"]}),": reduce IWHP to "&FIXED({V["OL_HA"]},0),""),'
                     f'IF({V["OL_STATUS"]}="LIMITS MISSING",IF(AND(ISNUMBER({V["OL_GLIM"]}),ISNUMBER({V["OL_HLIM"]})),"No rate found at the maximum IWHP: see Acid_Gas_EOS","Type the "&IF(ISNUMBER({V["OL_GLIM"]}),"",IF(ISNUMBER({V["OL_HLIM"]}),"fracture gradient","fracture gradient and the "))'
                     f'&IF(ISNUMBER({V["OL_HLIM"]}),"","maximum IWHP")&IF(AND(ISNUMBER({V["OL_GN"]}),NOT(ISNUMBER({V["OL_GLIM"]}))),": "&FIXED({V["OL_HLIM"]},0)&" psig is safe from "&FIXED(ROUNDUP({V["OL_GN"]},3),3)&" psi/ft up","")),'
                     f'IF(N({V["OL_DH"]})<1,"At its limit ("&{V["OL_BY"]}&")","IWHP can go to "&FIXED({V["OL_HA"]},0)&" (+"&FIXED({V["OL_DQ"]},1)&" MMscf/d), then "&{V["OL_BY"]}&" limits")))))',
        })
    F["OL_DQ"] = f'=IF({num("OL_QA", "OL_Q")},{V["OL_QA"]}-{V["OL_Q"]},"")'
    F["OL_DH"] = f'=IF({num("OL_HA", "OL_H")},{V["OL_HA"]}-{V["OL_H"]},"")'
    for j, (k, h, w_, f_) in enumerate(OLC, 1):
        typed_in = k in ("OL_FG", "OL_HMAX", "OL_QMAX")
        if gas and k in ("OL_Q", "OL_QF", "OL_QH", "OL_QA", "OL_PQ", "OL_DQ", "OL_QMAX", "OL_QLIM"):
            f_ = "+0.0;-0.0;0.0" if k == "OL_DQ" else "0.0"
        c = put(ol, r, j, F.get(k), F_IN if typed_in else F_LINK if k in ("OL_WELL", "OL_Q", "OL_H", "OL_G") or k not in F else F_N if j > 34 else F_CALC, f_, FILL_IN if typed_in else None)
        if k in ("OL_STATUS", "OL_SRC", "OL_BY", "OL_PBY", "OL_STATE") or typed_in:
            c.alignment = CTR
        elif k == "OL_DO":
            c.alignment = Alignment(horizontal="left", indent=1, vertical="center")
        elif k in ("OL_SIG", "OL_SIGNOW"):
            c.alignment = Alignment(horizontal="fill")
    ol.row_dimensions[r].height = 18
rt = O2 + 1
_kq = f"{OC['OL_Q']}{O0}:{OC['OL_Q']}{O1}"
put(ol, rt, 1, total_label(_kq, NW), F_B)
for j, (k, *_r) in enumerate(OLC[:OW], 1):
    if k in ("OL_Q", "OL_QA", "OL_DQ"):
        # allowed rate and rate left only when they cover the same wells as today's rate
        put(ol, rt, j, f'=IF(AND(COUNT({_kq})>0,COUNT({CL(j)}{O0}:{CL(j)}{O1})=COUNT({_kq})),SUM({CL(j)}{O0}:{CL(j)}{O1}),"")', F_B, OLC[j - 1][3])
    ol.cell(rt, j).fill, ol.cell(rt, j).border = FILL_CARD, Border(top=Side(style="thin", color=NAVY))
note(ol, f"A{rt + 1}", "Allowed rates use today's II and reservoir pressure, so they hold only while the injectivity stays as calibrated. CO2 wells: rates in MMscf/d, model on Acid_Gas_EOS. "
                       "The history includes outlier days: check those for a gauge error first.")
note(ol, f"A{rt + 2}", "'SRIT yyyy' = a step-rate test saw a fracture open below your gradient: the highest BHP that still held in that test is used instead. EXAMPLE tests are ignored.")
for v_, stl in (("OK", GOOD), ("ABOVE LIMIT", BAD), ("CHECK LIMITS", BAD), ("NO MODEL", BAD), ("LIMITS MISSING", WARN)):
    chip(ol, f"B{O0}:B{O2}", v_, stl)
for v_, stl in STATE_CHIPS:
    chip(ol, f"{OC['OL_STATE']}{O0}:{OC['OL_STATE']}{O2}", v_, stl)
for w in gas_wells:
    ol[f"{OC['OL_NG']}{OROW[w]}"].alignment = Alignment(horizontal="right", vertical="center")
for k in ("OL_NH", "OL_NG"):
    chip_if(ol, f"{OC[k]}{O0}:{OC[k]}{O2}", f"N({OC[k]}{O0})>0", SERIOUS)

# ---- charts: today against allowed, and the envelope of one well
OCH = rt + 5
heading(ol, OCH - 1, "Today against allowed, and the operating envelope of one well", 1, OW)
bar_chart(ol, "Water injectors: rate today and highest allowed rate", f"A{OCH + 2}", Reference(ol, min_col=1, min_row=O0, max_row=O1),
          [(Reference(ol, min_col=46, min_row=OK_, max_row=O1), INK), (Reference(ol, min_col=47, min_row=OK_, max_row=O1), "257DE0")], "Rate (bbl/d)", "#,##0", w=21, h=9.5, zero=True)
hdr(ol, OK_, 46, "Rate today", 12)
hdr(ol, OK_, 47, "Highest allowed rate", 12)
for w in water_wells:
    put(ol, OROW[w], 46, f"=N({OC['OL_Q']}{OROW[w]})", F_N, "0", border=NOB)
    put(ol, OROW[w], 47, f"=N({OC['OL_QA']}{OROW[w]})", F_N, "0", border=NOB)
put(ol, OCH, 7, "Well", F_B)
ol.merge_cells(start_row=OCH, start_column=8, end_row=OCH, end_column=9)
put(ol, OCH, 8, "=Control!$C$18", F_LINK, None, FILL_IN).alignment = CTR
ol.cell(OCH, 9).border = FIELD
d_ = DataValidation(type="list", formula1=f"=Wells!$B$6:$B${5 + NW}")
ol.add_data_validation(d_)
d_.add(f"H{OCH}")
note(ol, f"J{OCH}", "Follows Control!C18; pick another water injector here if you like.")
_sel = f"MATCH($H${OCH},$A${O0}:$A${O1},0)"
_o = lambda key: f"INDEX(${OC[key]}${O0}:${OC[key]}${O1},{_sel})"
_cal = lambda key: f"INDEX(Calibration!${CL(CK[key])}$6:${CL(CK[key])}${LASTC},MATCH($H${OCH},Calibration!$A$6:$A${LASTC},0))"
_wel = lambda key: f"INDEX(Wells!${CL(WK[key])}$6:${CL(WK[key])}${LASTW},MATCH($H${OCH},Wells!$B$6:$B${LASTW},0))"
EP = O2 + 6                                           # small table of the selected well, then the points of the lines (far right, #N/A = no point)
ENV = {k: f"$AU${EP + i}" for i, k in enumerate(("II", "Pres", "Head", "Friction k", "Re per bbl/d", "f at test", "Roughness", "First rate", "Last rate"))}
for (k, ref), f_ in zip(ENV.items(), (_cal("II_CAL"), _cal("PRES"), _cal("PH"), _cal("KFRIC"), f"{_cal('RE_NO')}/{_cal('TEST_RATE')}", _cal("FDARCY"), f"{_wel('TBG_ROUGH')}/(3.7*{_wel('TBG_ID')})",
                                      None, f"1.15*MAX({_o('OL_QF')},{_o('OL_QH')},{_o('OL_Q')})")):
    rr = int(ref.split("$")[2])
    put(ol, rr, 46, k, F_N, border=NOB)
    if k == "First rate":                              # rate at IWHP = 0 (or no rate at all)
        f_ = model_rate(ENV["II"], ENV["Friction k"], f"({ENV['Head']}-{ENV['Pres']})")
    put(ol, rr, 47, f'=IFERROR({f_},"")', F_N, border=NOB)
for j, h in enumerate(("IWHP", "Model", "IWHP ", "Allowed BHP (fracture less margin)", "IWHP  ", "Maximum IWHP", "IWHP   ", "Today", "IWHP    ", "Allowed"), 49):
    hdr(ol, EP - 1, j, h, 11)
for i in range(21):
    r = EP + i
    put(ol, r, 50, f'=IF(AND(ISNUMBER({ENV["II"]}),ISNUMBER({ENV["Last rate"]})),{ENV["First rate"]}+{i}/20*({ENV["Last rate"]}-{ENV["First rate"]}),NA())', F_N, "0", border=NOB)
    q = f"$AX{r}"
    put(ol, r, 49, f'=IF(ISNUMBER({q}),{ENV["Pres"]}+{q}/{ENV["II"]}-{ENV["Head"]}+IF({q}>0,{ENV["Friction k"]}*0.25/LOG10({ENV["Roughness"]}+5.74/({ENV["Re per bbl/d"]}*{q})^0.9)^2/{ENV["f at test"]}*{q}^2,0),NA())', F_N, "0.0", border=NOB)
for i, y in enumerate(("0", ENV["Last rate"])):
    for c_, key in ((51, "OL_HF"), (53, "OL_HLIM")):
        put(ol, EP + i, c_, f"=IFERROR(IF(ISNUMBER({_o(key)}),{_o(key)},NA()),NA())", F_N, "0", border=NOB)
        put(ol, EP + i, c_ + 1, f"=IF(ISNUMBER({CL(c_)}{EP + i}),{y},NA())", F_N, "0", border=NOB)
for c_, kx, ky in ((55, "OL_H", "OL_Q"), (57, "OL_HA", "OL_QA")):
    for d, key in ((0, kx), (1, ky)):
        put(ol, EP, c_ + d, f"=IFERROR(IF(ISNUMBER({_o(key)}),{_o(key)},NA()),NA())", F_N, "0", border=NOB)
ol.conditional_formatting.add(f"AW{EP}:BF{EP + 20}", FormulaRule(formula=[f"ISNA(AW{EP})"], font=Font(name=FONT, color="E3E8EF")))
ec = ScatterChart()
ec.title, ec.x_axis.title, ec.y_axis.title = "Selected well: rate against IWHP, with its limits", "IWHP (psig)", "Rate (bbl/d)"
for xc, n_, kind, colr, sz in ((49, 21, "line", "257DE0", 2.25), (51, 2, "line", "B42318", 1.75), (53, 2, "line", "F47230", 1.75), (55, 1, "marker", INK, 10), (57, 1, "marker", "00B894", 10)):
    s_ = Series(Reference(ol, min_col=xc + 1, min_row=EP - 1, max_row=EP + n_ - 1), Reference(ol, min_col=xc, min_row=EP, max_row=EP + n_ - 1), title_from_data=True)
    style_series(s_, kind, colr, sz)
    ec.series.append(s_)
ec.x_axis.scaling.min = ec.y_axis.scaling.min = 0
ec.height, ec.width = 9.5, 21
chart_style(ec)
ec.x_axis.number_format = ec.y_axis.number_format = "#,##0"
ec.roundedCorners = False
ec.title.overlay = ec.x_axis.title.overlay = ec.y_axis.title.overlay = ec.legend.overlay = False
ec.x_axis.delete = ec.y_axis.delete = False
ol.add_chart(ec, f"G{OCH + 2}")
ol.freeze_panes = f"C{O0}"
finish(ol, 90)

# What_If gets the ceiling it was missing: cases above the allowed IWHP turn orange
group(wi, 8, 12, 12, "")
hdr(wi, 9, 12, "Highest allowed IWHP")
for n, w in enumerate(water_wells):
    put(wi, G0 + n, 12, f'=IF(ISNUMBER({oref("OL_HA", w)}),{oref("OL_HA", w)},{oref("OL_HLIM", w)})', F_LINK, "0")
wi.cell(G1 + 1, 12).fill, wi.cell(G1 + 1, 12).border = FILL_CARD, Border(top=Side(style="thin", color=NAVY))
chip_if(wi, f"D{G0}:H{G1}", f"AND(ISNUMBER($L{G0}),D$9>N($L{G0}))", SERIOUS)
note(wi, "C6", "Orange = above the highest allowed IWHP of Operating_Limits. While the fracture gradient is missing there, only the maximum IWHP counts.")

# ---------------------------------------------------------------- Stimulation
SW_ = 26
band(sm, "Stimulation ranking  \u00b7  what a job adds within the limits", SW_)
note(sm, "A2", "Raising IWHP costs no job, so it is counted first. 'Job adds' = extra rate on top of that, with every limit of Operating_Limits still respected.")
hdr(sm, 4, 1, "Settings")
hdr(sm, 4, 2, None)
hdr(sm, 4, 3, "Value")
setting(sm, 5, "Skin after the job", 0, "0.0", FILL_ASSUME, "Assumed. Used only where neither your own value nor an SRIT loss exists. Rests on permeability and thickness on Wells.")
setting(sm, 6, "Smallest gain worth a job", 500, "#,##0", FILL_ASSUME, "Assumed, bbl/d. Smaller gains show NO GAIN.")
limit_check(sm, "C5", -6, 50, "Skin after the job")
limit_check(sm, "C6", 0, 100000, "Smallest gain (bbl/d)")
limit_check(sm, f"C{S0}:C{S1}", 0.5, 10, "II after / II today")
smr = lambda key: f"${MC[key]}${S0}:${MC[key]}${S1}"
heading(sm, 8, "1.  Ranked", 1, SW_)
RL = [("Well", None, None), ("Decision", "SM_DEC", None), ("Rank", None, "0"), ("Evidence", "SM_EV", None), ("Job adds (bbl/d)", "SM_GS", "+#,##0;-#,##0;0"), ("What to do", None, None),
      ("Adding up (bbl/d)", None, "+#,##0;-#,##0;0"), ("Rate today", "SM_Q0", "#,##0"), ("Pressure alone adds", "SM_GP", "+#,##0;-#,##0;0"), ("Rate after pressure and job", "SM_QB", "#,##0"),
      ("IWHP after job (psig)", "SM_HB", "0"), ("Limited by", "SM_BY", None), ("II today", "SM_II", "0.0"), ("II after", "SM_IA", "0.0"), ("Gain at today's IWHP, limits ignored", "SM_G0", "+#,##0;-#,##0;0")]
for j, (h, *_r) in enumerate(RL, 1):
    hdr(sm, 10, j, h)
sm.row_dimensions[10].height = 44
hdr(sm, 10, 46, "Rate today", 12)
hdr(sm, 10, 47, "Pressure alone adds", 12)
hdr(sm, 10, 48, "Job adds on top", 12)
for i in range(NW):
    r = SR0 + i
    put(sm, r, 45, f"=MATCH(LARGE({smr('SM_ORD')},{i + 1}),{smr('SM_ORD')},0)", F_N, "0", border=NOB)
    pos = f"$AS{r}"
    ha = f"INDEX(Operating_Limits!${OC['OL_HA']}${O0}:${OC['OL_HA']}${O1},{pos})"
    stt = f"INDEX(Operating_Limits!${OC['OL_STATUS']}${O0}:${OC['OL_STATUS']}${O1},{pos})"
    todo = (f'=IF(C{r}<>"",IF({stt}="ABOVE LIMIT","Above its limit today: first reduce IWHP to "&FIXED({ha},0),IF(N(I{r})>=$C$6,"First raise IWHP to "&FIXED({ha},0)&" (+"&FIXED(I{r},0)&" bbl/d, no job)","Little left from pressure: the job is what adds rate"))'
            f'&IF(B{r}="POSSIBLE","; confirm skin with a fall-off test",""),'
            f'IF(B{r}="NO GAIN","The job adds only "&FIXED(E{r},0)&" bbl/d: "&L{r}&" limits",IF(B{r}="LIMITS MISSING","Fill in Operating_Limits first",IF(B{r}="NO DAMAGE SEEN","Nothing to remove: no job",IF(B{r}="NOT KNOWN","No skin (k, h, re or rw missing on Wells) and no two SRITs to compare",IF(B{r}="CHECK LIMITS","See Operating_Limits","No calibrated II"))))))')
    for j, (h, key, f_) in enumerate(RL, 1):
        v = f"=INDEX({smr('SM_WELL')},{pos})" if j == 1 else f'=IF(OR(B{r}="CANDIDATE",B{r}="POSSIBLE"),{i + 1},"")' if h == "Rank" else todo if h == "What to do" else \
            f'=IF(C{r}<>"",SUM(E${SR0}:E{r}),"")' if j == 7 else f"=INDEX({smr(key)},{pos})"
        c = put(sm, r, j, v, F_B if j in (3, 5) else F_CALC, f_)
        if j in (2, 3, 4, 12):
            c.alignment = CTR
        elif j == 6:
            c.alignment = Alignment(horizontal="left", indent=1, vertical="center")
    sm.row_dimensions[r].height = 18
    put(sm, r, 46, f'=IF(ISNUMBER(I{r}),MIN(H{r},H{r}+I{r}),N(H{r}))', F_N, "0", border=NOB)
    put(sm, r, 47, f"=MAX(0,N(I{r}))", F_N, "0", border=NOB)
    put(sm, r, 48, f"=IF(ISNUMBER(I{r}),MAX(0,N(E{r})),0)", F_N, "0", border=NOB)
note(sm, f"A{SR1 + 1}", "CANDIDATE = measured SRIT loss or your own value; these come first. POSSIBLE = the damage is only calculated from k and h. 'Adding up' assumes the wells do not affect each other and that there is enough water. Ranking is by rate only: cost and risk of the job are yours to add.")
sb = bar_chart(sm, "Rate today, what pressure adds, and what a job adds on top", f"A{SR1 + 3}", Reference(sm, min_col=1, min_row=SR0, max_row=SR1),
               [(Reference(sm, min_col=46, min_row=10, max_row=SR1), "1F2937"), (Reference(sm, min_col=47, min_row=10, max_row=SR1), "9EC5F4"), (Reference(sm, min_col=48, min_row=10, max_row=SR1), "257DE0")],
               "Rate (bbl/d)", "#,##0", w=27, h=9.8, zero=True)
sb.grouping, sb.overlap = "stacked", 100

heading(sm, SK - 3, "2.  By well: evidence, and rates with and without a job", 1, SW_)
for c1, c2, t in ((1, 6, ""), (7, 13, "Step-rate tests (SRIT_Trend)"), (14, 15, "Skin from k and h"), (16, 17, "II (bbl/d/psi)"), (18, 20, "At today's IWHP, limits ignored (bbl/d)"), (21, 26, "Within the limits (bbl/d)"),
                  (27, 32, "PROSPER (macro 'Limits in PROSPER')"), (33, 41, "Working columns")):
    group(sm, SK - 2, c1, c2, t)
put_table(sm, SMC, SK - 1, SK, 44)
for n, w in enumerate(water_wells):
    r, cr, wr = S0 + n, CROW[w], WROW[w]
    V = {k: f"${a}{r}" for k, a in MC.items()}
    II, PH, PR, KF, QT, HT = (cref(k, cr) for k in ("II_CAL", "PH", "PRES", "KFRIC", "TEST_RATE", "TEST_WHP"))
    ti, tp, td = (f"SRIT_Trend!{mat(k, n)}" for k in ("II", "PM", "DATE"))
    best = f"MATCH({V['SM_IB']},{ti},0)"
    cnt = V["SM_N"]
    flow = f"(LN({wref('RE', wr)}/{wref('RW', wr)})-0.75)"
    IA = V["SM_IA"]
    a0, a1 = f"({HT}+{PH}-{PR})", f"({oref('OL_HLIM', w)}+{PH}-{PR})"
    lim = f"ISNUMBER({oref('OL_QA', w)})"
    F = {
        "SM_WELL": f"={wref('WELL', wr)}",
        "SM_N": f'=IF(COUNTIFS({tr("ST_WELL")},{V["SM_WELL"]},{tr("ST_DATA")},"EXAMPLE",{tr("ST_OKD")},">0")>0,0,COUNT({ti}))',
        # reference = highest II; from six tests on the second highest, because the highest of many tests is partly luck
        "SM_IB": f'=IF({cnt}>=2,LARGE({ti},IF({cnt}>5,2,1)),"")',
        "SM_DB": f'=IF({cnt}>=2,INDEX({td},{best}),"")',
        "SM_IL": f'=IF({cnt}>=1,INDEX({ti},{cnt}),"")',
        "SM_DL": f'=IF({cnt}>=1,INDEX({td},{cnt}),"")',
        "SM_LOSS": f'=IF({cnt}>=2,{V["SM_IL"]}/{V["SM_IB"]}-1,"")',
        "SM_CLEAR": f'=IF({cnt}>=2,IF({V["SM_IB"]}-{V["SM_IL"]}>SQRT(INDEX({tp},{best})^2+INDEX({tp},{cnt})^2),"YES","no"),"")',
        "SM_S": f"={cref('SKIN_IMPL', cr)}",
        "SM_SX": f'=IF(ISNUMBER({V["SM_S"]}),IF({flow}+$C$5>0,({flow}+{V["SM_S"]})/({flow}+$C$5),""),"")',
        "SM_EV": f'=IF(ISNUMBER({V["SM_X"]}),"YOUR VALUE",IF({V["SM_CLEAR"]}="YES","SRIT LOSS",IF(N({V["SM_SX"]})>1,"SKIN ONLY","NONE")))',
        "SM_R": f'=IF({V["SM_EV"]}="YOUR VALUE",{V["SM_X"]},IF({V["SM_EV"]}="SRIT LOSS",{V["SM_IB"]}/{V["SM_IL"]},IF({V["SM_EV"]}="SKIN ONLY",{V["SM_SX"]},1)))',
        "SM_WHY": f'=IF({V["SM_EV"]}="YOUR VALUE","Your own estimate",IF({V["SM_EV"]}="SRIT LOSS","SRIT "&YEAR({V["SM_DB"]})&": II "&FIXED({V["SM_IB"]},1)&"; SRIT "&YEAR({V["SM_DL"]})&": II "&FIXED({V["SM_IL"]},1)&". Job assumed to bring it back",'
                  f'IF(COUNTIFS({tr("ST_WELL")},{V["SM_WELL"]},{tr("ST_DATA")},"EXAMPLE")>0,"EXAMPLE tests ignored; ",IF({cnt}>=2,"SRITs show no clear loss; ","No two SRITs to compare; "))'
                  f'&IF(ISNUMBER({V["SM_S"]}),"skin "&FIXED({V["SM_S"]},1)&" from k and h on Wells","no skin")))',
        "SM_II": f"={II}",
        "SM_IA": f'=IF(ISNUMBER({V["SM_II"]}),{V["SM_II"]}*{V["SM_R"]},"")',
        "SM_Q0": f"={QT}",
        "SM_W1": f'=IF(ISNUMBER({IA}),{working_rate(IA, cr, wr, a0)},"")',
        "SM_W2": f'=IF(ISNUMBER({V["SM_W1"]}),IF({V["SM_W1"]}>0,{friction_k(cr, wr, V["SM_W1"])},{KF}),"")',
        "SM_Q1": f'=IF(ISNUMBER({V["SM_W2"]}),{model_rate(IA, V["SM_W2"], a0)},"")',
        "SM_G0": f'=IF(ISNUMBER({V["SM_Q1"]}),{V["SM_Q1"]}-{V["SM_Q0"]},"")',
        "SM_QA": f'=IF({lim},{oref("OL_QA", w)},"")',
        "SM_W3": f'=IF(AND({lim},ISNUMBER({IA})),{working_rate(IA, cr, wr, a1)},"")',
        "SM_W4": f'=IF(ISNUMBER({V["SM_W3"]}),IF({V["SM_W3"]}>0,{friction_k(cr, wr, V["SM_W3"])},{KF}),"")',
        "SM_W5": f'=IF(ISNUMBER({V["SM_W4"]}),{model_rate(IA, V["SM_W4"], a1)},"")',
        "SM_W6": f'=IF(ISNUMBER({V["SM_W4"]}),{IA}*MAX(0,{oref("OL_GLIM", w)}-{PR}),"")',
        "SM_QB": f'=IF(ISNUMBER({V["SM_W5"]}),MIN({V["SM_W5"]},{V["SM_W6"]},{oref("OL_QLIM", w)}),"")',
        "SM_BY": f'=IF(ISNUMBER({V["SM_QB"]}),IF({V["SM_QB"]}={V["SM_W6"]},"fracture",IF({V["SM_QB"]}={V["SM_W5"]},"maximum IWHP",IF({V["SM_QB"]}={oref("OL_QV", w)},"velocity","maximum rate"))),"")',
        "SM_HB": f'=IF(ISNUMBER({V["SM_QB"]}),IF({V["SM_BY"]}="maximum IWHP",{oref("OL_HLIM", w)},{iwhp_at(cr, wr, IA, V["SM_QB"])}),"")',
        "SM_GP": f'=IF(ISNUMBER({V["SM_QA"]}),{V["SM_QA"]}-{V["SM_Q0"]},"")',
        "SM_GS": f'=IF(ISNUMBER({V["SM_QB"]}),{V["SM_QB"]}-{V["SM_QA"]},"")',
        "SM_DEC": f'=IF(NOT(ISNUMBER({V["SM_II"]})),"NO MODEL",IF({V["SM_R"]}<=1,IF(AND({V["SM_EV"]}="NONE",{cnt}<2,NOT(ISNUMBER({V["SM_SX"]}))),"NOT KNOWN","NO DAMAGE SEEN"),IF({oref("OL_STATUS", w)}="CHECK LIMITS","CHECK LIMITS",IF(NOT(ISNUMBER({V["SM_GS"]})),"LIMITS MISSING",IF({V["SM_GS"]}>=$C$6,IF({V["SM_EV"]}="SKIN ONLY","POSSIBLE","CANDIDATE"),"NO GAIN")))))',
        # measured or own-value candidates by gain, then skin-only ones by gain, then the others
        "SM_ORD": f'=IF({V["SM_DEC"]}="CANDIDATE",{V["SM_GS"]},IF({V["SM_DEC"]}="POSSIBLE",{V["SM_GS"]}-1000000,IF({V["SM_DEC"]}="NO GAIN",N({V["SM_GS"]})-2000000,IF({V["SM_DEC"]}="LIMITS MISSING",N({V["SM_G0"]})-3000000,-4000000))))-ROW()/1000',
        "SM_PG": f'=IF(AND({V["SM_STATE"]}="OK",{oref("OL_STATE", w)}="OK",ISNUMBER({V["SM_PQ"]}),ISNUMBER({oref("OL_PQ", w)})),{V["SM_PQ"]}-{oref("OL_PQ", w)},"")',
        "SM_STATE": f'=IF({V["SM_RUN"]}="","NOT RUN",IF({V["SM_SIG"]}<>{V["SM_SIGNOW"]},"STALE",IF(LEFT({V["SM_RUN"]},7)="Stopped","FAILED","OK")))',
        "SM_SIGNOW": f'={oref("OL_SIGNOW", w)}&"|R="&{V["SM_R"]}',
    }
    for j, (k, h, w_, f_) in enumerate(SMC, 1):
        c = put(sm, r, j, F.get(k), F_IN if k == "SM_X" else F_LINK if k in ("SM_WELL", "SM_S", "SM_II", "SM_Q0", "SM_QA") or k not in F else F_N if j > 32 else F_CALC, f_, FILL_IN if k == "SM_X" else None)
        if k in ("SM_DEC", "SM_X", "SM_EV", "SM_CLEAR", "SM_BY", "SM_STATE", "SM_N"):
            c.alignment = CTR
        elif k == "SM_WHY":
            c.alignment = Alignment(horizontal="left", indent=1, vertical="center")
        elif k in ("SM_SIG", "SM_SIGNOW"):
            c.alignment = Alignment(horizontal="fill")
    sm.row_dimensions[r].height = 18
note(sm, f"A{S1 + 1}", "'Clear loss' = the II lost since the reference test is larger than the 95 % uncertainty of both tests together. Reference = highest II of the well; with more than five tests the second highest, so that one lucky test does not decide.")
note(sm, f"A{S1 + 2}", "Evidence used, in this order: your own value (blue field), a clear SRIT loss, skin. Good sources for your own value: the II before and after earlier jobs on SRIT_Trend.")
for rg in (f"B{SR0}:B{SR1}", f"B{S0}:B{S1}"):
    for v_, stl in (("CANDIDATE", GOOD), ("POSSIBLE", WARN), ("NO GAIN", NEUTRAL), ("NO DAMAGE SEEN", NEUTRAL), ("NOT KNOWN", WARN), ("LIMITS MISSING", WARN), ("CHECK LIMITS", BAD), ("NO MODEL", BAD)):
        chip(sm, rg, v_, stl)
for rg in (f"D{SR0}:D{SR1}", f"D{S0}:D{S1}"):
    for v_, stl in (("SRIT LOSS", GOOD), ("YOUR VALUE", ("E8EFFD", "1D4ED8")), ("SKIN ONLY", WARN), ("NONE", NEUTRAL)):
        chip(sm, rg, v_, stl)
chip(sm, f"{MC['SM_CLEAR']}{S0}:{MC['SM_CLEAR']}{S1}", "YES", SERIOUS)
for v_, stl in STATE_CHIPS:
    chip(sm, f"{MC['SM_STATE']}{S0}:{MC['SM_STATE']}{S1}", v_, stl)
sm.freeze_panes = "C4"
for ws_, blocks in ((ol, ((O0, rt, len(OLC)),)), (sm, ((SR0, SR1, len(RL)), (S0, S1, len(SMC))))):
    for r0_, r1_, nc in blocks:
        for row in ws_.iter_rows(min_row=r0_, max_row=r1_, max_col=nc):
            for c in row:
                al = copy(c.alignment)
                al.vertical = "center"
                c.alignment = al
finish(sm, 90)

# ================================================================ Early_Warning
# 30-day medians of the daily II against each well's own history. Uses every day with a VALID pressure, not only QC = OK:
# the QC drops days more than 25 % away from the median rate, so a badly damaged well would disappear from the OK days.
ew = wb.create_sheet("Early_Warning")
NBK = 40                                              # points (blocks) per well, newest first
EWC = [("EW_WELL", "Well", 12, None), ("EW_STATUS", "Status", 19, None), ("EW_PT", "Reservoir pressure change, your value (psi/year)", 13, "0"), ("EW_DAYS", "Valid days in latest point", 11, "0"),
       ("EW_CH", "II change", 11, "+0.0%;-0.0%;0.0%"), ("EW_DO", "What it means", 114, None),
       ("EW_II", "Latest II", 10, "0.0"), ("EW_REF", "Reference II", 10, "0.0"), ("EW_LIM", "Change that counts", 10, '"\u00b1 "0.0%'), ("EW_CH1", "II change, point before", 11, "+0.0%;-0.0%;0.0%"),
       ("EW_DQ", "Rate change", 10, "+0.0%;-0.0%;0.0%"), ("EW_DP", "IWHP change (psi)", 10, "+0;-0;0"),
       ("EW_TR", "II per year", 10, "+0.0%;-0.0%;0.0%"), ("EW_TRC", "Clear?", 9, None), ("EW_MON", "Months until the limit (slow declines)", 11, "0"), ("EW_BYL", "Limited by", 15, None),
       ("EW_CAL", "Latest II against calibrated", 11, "+0.0%;-0.0%;0.0%"), ("EW_PU", "Pressure change used (psi/year)", 11, "+0;-0;0"), ("EW_PS", "Taken from", 11, None),
       ("EW_K", "Friction coefficient", 10, "0.00E+00"), ("EW_N", "Reference points", 9, "0"), ("EW_SE", "Scatter", 9, "0.00"), ("EW_SL", "II per day", 10, "0.00000"),
       ("EW_Q", "Latest rate", 10, "#,##0"), ("EW_H", "Latest IWHP", 9, "0"), ("EW_QR", "Reference rate", 10, "#,##0"), ("EW_HR", "Reference IWHP", 9, "0"), ("EW_PN", "Reservoir pressure now", 10, "#,##0"), ("EW_RT", "Reference already falling?", 10, None)]
EC = {k: CL(i) for i, (k, *_r) in enumerate(EWC, 1)}
EWW = 19
band(ew, "Early warning  \u00b7  injectivity losing ground before the rate does", EWW)
note(ew, "A2", "Each point = median II of 30 days, with every valid day in it. Latest point against the 12 points that ended three points earlier. WATCH = one point beyond the change that counts, ALARM = two in a row.")
EK = 14                                               # key row
E0, E1 = EK + 1, EK + NW
E_S = E1 + 5                                          # charts of the selected well
E_M = E_S + 23                                        # one small chart per well
E_T = E_M + 2 + 13 * ((NW + 3) // 4) + 2              # working tables
EM = {k: E_T + 3 + i * (NW + 3) for i, k in enumerate(("DAYS", "II", "RATE", "IWHP", "MID", "X", "Y"))}
EMT = {"DAYS": ("Valid days", "0"), "II": ("Median II (bbl/d/psi)", "0.00"), "RATE": ("Median rate (bbl/d)", "#,##0"), "IWHP": ("Median IWHP (psig)", "0.0"), "MID": ("Middle of the point (blank = no II)", "0"),
       "X": ("Chart: year", "0.00"), "Y": ("Chart: II, reference = 100 (kept within 50 to 130)", "0")}


def em(key, n, a=0, b=NBK - 1):
    """Working-table cells of well n, points a to b (0 = latest)."""
    r = EM[key] + 1 + n
    return f"${CL(2 + a)}${r}" if a == b else f"${CL(2 + a)}${r}:${CL(2 + b)}${r}"


hdr(ew, 4, 1, "Settings")
hdr(ew, 4, 2, None)
hdr(ew, 4, 3, "Value")
setting(ew, 5, "Last day of the latest point", f"=MAX(Well_Summary!$Q$5:$Q${4 + NW})", "dd-mmm-yyyy", FILL_IN, "Last day with injection. Type an older date to see what this sheet would have said then.")
setting(ew, 6, "Days per point", 30, "0", FILL_ASSUME, "Assumed. Fewer days = faster but more scatter.")
setting(ew, 7, "Fewest valid days per point", 10, "0", FILL_ASSUME, "Assumed. Points with fewer days stay empty.")
setting(ew, 8, "Smallest change that counts", 0.05, "0%", FILL_ASSUME, "Assumed, for II change and for the slow trend per year. A well with more scatter gets a wider limit of its own (99 %).")
limit_check(ew, "C6", 7, 365, "Days per point")
limit_check(ew, "C7", 3, 365, "Fewest valid days")
limit_check(ew, "C8", 0.01, 0.5, "Smallest change")
ew["C5"].font = F_LINK
for c1, c2, t in ((1, 6, ""), (7, 12, "Latest point against the reference"), (13, 14, "Trend, 15 points"), (15, 16, "At this trend"), (17, 17, ""), (18, 19, "Reservoir pressure"), (20, 29, "Working columns")):
    group(ew, EK - 2, c1, c2, t)
put_table(ew, EWC, EK - 1, EK, 58)

heading(ew, E_T, "Working tables, newest point first (read by the table and charts above)", 1, EWW)
put(ew, E_T + 1, 1, "Last day", F_N, border=NOB)
for k in range(NBK):
    put(ew, E_T + 1, 2 + k, f"=$C$5-{k}*$C$6", F_N, "dd-mmm-yy", border=NOB)
for key, r0 in EM.items():
    hdr(ew, r0, 1, EMT[key][0])
    for k in range(NBK):
        hdr(ew, r0, 2 + k, k + 1)
for n, w in enumerate(water_wells):
    r, cr, wr = E0 + n, CROW[w], WROW[w]
    V = {k: f"${a}{r}" for k, a in EC.items()}
    VA = {k: f"${a}${r}" for k, a in EC.items()}
    q_, p_, ok_ = drng(w, "Rate"), drng(w, "IWHP"), f'({drng(w, "Pressure")}="VALID")'
    PH, PR = cref("PH", cr), cref("PRES", cr)
    t_end = wref("CAL_END", wr)
    tp, td = (f"SRIT_Trend!{mat(k, n)}" for k in ("PRES", "DATE"))
    exa = f'COUNTIFS({tr("ST_WELL")},{V["EW_WELL"]},{tr("ST_DATA")},"EXAMPLE",{tr("ST_OKD")},">0")'
    clear_p = f"ABS(SLOPE({tp},{td}))>TINV(0.05,COUNT({tp})-2)*STEYX({tp},{td})/SQRT(DEVSQ({td}))"
    MQ = cref("MED_RATE", cr)
    ID, MU, RHO = wref("TBG_ID", wr), wref("MU_W", wr), cref("RHO", cr)
    vel = lambda q: f"({q}*5.615/86400/(PI()/4*({ID}/12)^2))"
    # tubing friction (psi) at rate q; does not depend on a calibration window that may be empty after a loss
    dpf = lambda q: (f'{wref("FRIC_MULT", wr)}*0.25/LOG10({wref("TBG_ROUGH", wr)}/(3.7*{ID})+5.74/(1488*{RHO}*{vel(q)}*({ID}/12)/{MU})^0.9)^2*({wref("MD_PERF", wr)}/({ID}/12))'
                     f'*{RHO}*{vel(q)}^2/(2*32.174)/144')
    for key, r0 in EM.items():
        put(ew, r0 + 1 + n, 1, f"={wref('WELL', wr)}", F_LINK, border=NOB)
    for k in range(NBK):
        c_, end = 2 + k, f"{CL(2 + k)}${E_T + 1}"
        cell_ = lambda key: f"{CL(c_)}{EM[key] + 1 + n}"
        put(ew, EM["DAYS"] + 1 + n, c_, f'=COUNTIFS({DATES},">"&({end}-$C$6),{DATES},"<="&{end},{drng(w, "Pressure")},"VALID")', F_N, "0", border=NOB)
        inside = f"({DATES}>{end}-$C$6)*({DATES}<={end})*{ok_}"
        for key, x in (("II", f"{q_}/({p_}+{PH}-{dpf(q_)}-{PR}-{VA['EW_PU']}/365.25*({DATES}-{t_end}))"), ("RATE", q_), ("IWHP", p_)):
            array(ew, EM[key] + 1 + n, c_, f'=IF({cell_("DAYS")}>=$C$7,IFERROR(MEDIAN(IF({inside},{x})),""),"")')
            put(ew, EM[key] + 1 + n, c_, ew.cell(EM[key] + 1 + n, c_).value, F_N, EMT[key][1], border=NOB)
        put(ew, EM["MID"] + 1 + n, c_, f'=IF(ISNUMBER({cell_("II")}),{end}-$C$6/2,"")', F_N, "0", border=NOB)
        put(ew, EM["X"] + 1 + n, c_, "=" + decimal_year(f"({end}-$C$6/2)"), F_N, "0.00", border=NOB)
        put(ew, EM["Y"] + 1 + n, c_, f'=IF(AND(ISNUMBER({cell_("II")}),N({VA["EW_REF"]})>0),MAX(50,MIN(130,100*{cell_("II")}/{VA["EW_REF"]})),NA())', F_N, "0", border=NOB)
    ref, midr, t15, m15 = em("II", n, 3, 14), em("MID", n, 3, 14), em("II", n, 0, 14), em("MID", n, 0, 14)
    HL, GL = oref("OL_HLIM", w), oref("OL_GLIM", w)
    room_h, room_g = f"IF(ISNUMBER({HL}),{HL}+{PH}-{V['EW_K']}*{V['EW_Q']}^2-{V['EW_PN']},1000000)", f"IF(ISNUMBER({GL}),{GL}-{V['EW_PN']},1000000)"
    known = f"AND(N({V['EW_II']})>0,N({V['EW_REF']})>0)"
    # constant rate Q: (II + EW_SL * t) * (room - pressure change * t) = Q, solved for t in days
    c_mon = f"({V['EW_II']}*MIN({room_h},{room_g})-{V['EW_Q']})"
    b_mon = f"({V['EW_II']}*{V['EW_PU']}/365.25-{V['EW_SL']}*MIN({room_h},{room_g}))"
    pct = lambda x: f"FIXED(ABS({x})*100,0)"
    F = {
        "EW_WELL": f"={wref('WELL', wr)}",
        "EW_PU": f'=IF(ISNUMBER({V["EW_PT"]}),{V["EW_PT"]},IF({V["EW_PS"]}="SRITs",SLOPE({tp},{td})*365.25,0))',
        "EW_PS": f'=IF(ISNUMBER({V["EW_PT"]}),"your value",IF(AND({exa}=0,COUNT({tp})>=4),IFERROR(IF({clear_p},"SRITs","constant"),"constant"),"constant"))',
        # at the rate of the latest point; without one, at the median rate of the whole history
        "EW_K": f'=IF(AND(ISNUMBER({RHO}),ISNUMBER({PR}),ISNUMBER({MQ})),IF(N({V["EW_Q"]})>0,{dpf(V["EW_Q"])}/N({V["EW_Q"]})^2,{dpf(MQ)}/{MQ}^2),"")',
        "EW_DAYS": f"={em('DAYS', n, 0, 0)}",
        "EW_II": f"={em('II', n, 0, 0)}", "EW_Q": f"={em('RATE', n, 0, 0)}", "EW_H": f"={em('IWHP', n, 0, 0)}",
        "EW_N": f"=COUNT({ref})",
        "EW_REF": f'=IF({V["EW_N"]}>=6,AVERAGE({ref}),"")',
        "EW_QR": f'=IF({V["EW_N"]}>=6,AVERAGE({em("RATE", n, 3, 14)}),"")', "EW_HR": f'=IF({V["EW_N"]}>=6,AVERAGE({em("IWHP", n, 3, 14)}),"")',
        "EW_SE": f'=IF({V["EW_N"]}>=6,STEYX({ref},{midr}),"")',
        "EW_LIM": f'=IF(ISNUMBER({V["EW_SE"]}),MAX($C$8,TINV(0.01,{V["EW_N"]}-2)*{V["EW_SE"]}*SQRT(1+1/{V["EW_N"]})/ABS({V["EW_REF"]})),"")',
        "EW_CH": f'=IF({known},{V["EW_II"]}/{V["EW_REF"]}-1,"")',
        "EW_CH1": f'=IF(AND(ISNUMBER({em("II", n, 1, 1)}),ISNUMBER({V["EW_REF"]})),{em("II", n, 1, 1)}/{V["EW_REF"]}-1,"")',
        "EW_DQ": f'=IF({known},{V["EW_Q"]}/{V["EW_QR"]}-1,"")', "EW_DP": f'=IF({known},{V["EW_H"]}-{V["EW_HR"]},"")',
        "EW_SL": f'=IF(COUNT({t15})>=8,SLOPE({t15},{m15}),"")',
        "EW_TR": f'=IF(ISNUMBER({V["EW_SL"]}),{V["EW_SL"]}*365.25/AVERAGE({t15}),"")',
        "EW_TRC": f'=IF(ISNUMBER({V["EW_SL"]}),IF(AND(ABS({V["EW_SL"]})>TINV(0.01,COUNT({t15})-2)*STEYX({t15},{m15})/SQRT(DEVSQ({m15})),ABS({V["EW_TR"]})>=$C$8),"YES","no"),"")',
        "EW_RT": f'=IF(ISNUMBER({V["EW_SE"]}),IF(-SLOPE({ref},{midr})>TINV(0.01,{V["EW_N"]}-2)*{V["EW_SE"]}/SQRT(DEVSQ({midr})),"YES","no"),"")',
        "EW_PN": f'=IF(ISNUMBER({PR}),{PR}+{V["EW_PU"]}/365.25*($C$5-$C$6/2-{t_end}),"")',
        # II at which today's rate needs the highest allowed pressure
        "EW_MON": f'=IF(AND({V["EW_TRC"]}="YES",N({V["EW_TR"]})<0,ISNUMBER({V["EW_II"]}),OR({V["EW_RT"]}="YES",N({V["EW_CH"]})>=-N({V["EW_LIM"]})),OR(ISNUMBER({HL}),ISNUMBER({GL}))),'
                  f'IF(MIN({room_h},{room_g})<=0,0,IF({c_mon}<=0,0,2*{c_mon}/({b_mon}+SQRT({b_mon}^2+4*{V["EW_SL"]}*{V["EW_PU"]}/365.25*{c_mon}))/30.4375)),"")',
        "EW_BYL": f'=IF(ISNUMBER({V["EW_MON"]}),IF({room_h}<={room_g},"maximum IWHP","fracture"),"")',
        "EW_CAL": f'=IF(AND(ISNUMBER({V["EW_II"]}),ISNUMBER({cref("II_CAL", cr)})),{V["EW_II"]}/{cref("II_CAL", cr)}-1,"")',
        "EW_STATUS": f'=IF(NOT(ISNUMBER({MQ})),"NO RECENT DATA",IF(NOT(ISNUMBER({V["EW_K"]})),"NO MODEL",IF({V["EW_DAYS"]}<$C$7,"NO RECENT DATA",IF({V["EW_N"]}<6,"TOO LITTLE HISTORY",IF(OR(N({V["EW_II"]})<=0,N({V["EW_REF"]})<=0),"NO MODEL",'
                     f'IF({V["EW_CH"]}<-{V["EW_LIM"]},IF(AND(ISNUMBER({V["EW_CH1"]}),N({V["EW_CH1"]})<-{V["EW_LIM"]}),"ALARM","WATCH"),IF(AND({V["EW_TRC"]}="YES",N({V["EW_TR"]})<0),"DECLINING",IF({V["EW_CH"]}>{V["EW_LIM"]},"II UP","STABLE"))))))))',
        "EW_DO": f'=IF({V["EW_STATUS"]}="NO MODEL",IF(ISNUMBER({V["EW_K"]}),"BHP is not above Pres: check Pres and the tubing data on Wells","Missing on Wells: "&{wref("MISSING", wr)}),IF({V["EW_STATUS"]}="NO RECENT DATA",IF(ISNUMBER({MQ}),"Shut in, or data missing: only "&{V["EW_DAYS"]}&" valid days in the latest point","No valid injection day in the whole history"),'
                 f'IF({V["EW_STATUS"]}="TOO LITTLE HISTORY","Needs at least 6 of the 12 reference points",'
                 f'IF(OR({V["EW_STATUS"]}="ALARM",{V["EW_STATUS"]}="WATCH"),"II down "&{pct(V["EW_CH"])}&" %, "&IF({V["EW_DQ"]}>{V["EW_CH"]}/2,"hidden in the rate ("&IF(ABS({V["EW_DQ"]})<0.005,"no change",IF({V["EW_DQ"]}<0,"-","+")&{pct(V["EW_DQ"])}&" %")&")"&IF({V["EW_DP"]}>5," because IWHP is up "&FIXED({V["EW_DP"]},0)&" psi",""),"rate down "&{pct(V["EW_DQ"])}&" %")&IF(AND({V["EW_RT"]}="YES",{V["EW_TRC"]}="YES"),", slow decline of "&{pct(V["EW_TR"])}&" % a year"&IF(ISNUMBER({V["EW_MON"]}),IF({V["EW_MON"]}<=60,", limit ("&{V["EW_BYL"]}&") in about "&FIXED({V["EW_MON"]},0)&" months",""),""),"")'
                 f'&IF({V["EW_STATUS"]}="WATCH",". Check the gauges; the next point confirms it",". Check the gauges, then run an SRIT"),'
                 f'IF({V["EW_STATUS"]}="DECLINING","II falls "&{pct(V["EW_TR"])}&" % a year"&IF(ISNUMBER({V["EW_MON"]}),IF({V["EW_MON"]}<=60,", limit ("&{V["EW_BYL"]}&") in about "&FIXED({V["EW_MON"]},0)&" months",""),"")&". Plan an SRIT",'
                 f'IF({V["EW_STATUS"]}="II UP","II up "&{pct(V["EW_CH"])}&" %: stimulated, a fracture open, or a meter fault?",'
                 f'IF(ABS(N({V["EW_CAL"]}))>$C$8,"Stable, but "&{pct(V["EW_CAL"])}&" % "&IF({V["EW_CAL"]}<0,"below","above")&" the calibrated II: recalibrate","Nothing to do")))))))',
    }
    for j, (k, h, w_, f_) in enumerate(EWC, 1):
        c = put(ew, r, j, F.get(k), F_IN if k == "EW_PT" else F_LINK if k == "EW_WELL" else F_N if j > EWW else F_B if k == "EW_CH" else F_CALC, f_, FILL_IN if k == "EW_PT" else None)
        c.alignment = Alignment(vertical="center", horizontal="center" if k in ("EW_STATUS", "EW_PT", "EW_DAYS", "EW_TRC", "EW_BYL", "EW_PS", "EW_RT") else "left" if k == "EW_DO" else None, indent=1 if k == "EW_DO" else 0)
    ew.row_dimensions[r].height = 18
limit_check(ew, f"C{E0}:C{E1}", -500, 500, "Reservoir pressure change (psi/year)")
note(ew, f"A{E1 + 1}", "II needs a reservoir pressure. If it rises and you leave it constant here, II seems to fall although nothing is damaged; an SRIT tells the two apart. Type its yearly change, or enter at least four real step-rate tests: a clear trend is then used by itself.")
note(ew, f"A{E1 + 2}", "Reference = points 4 to 15. After a job or a new pump, compare again once 6 points have passed. Months until the limit = at this trend, today\'s rate held, pressure change counted; empty after a sudden loss, whose trend would mean nothing.")
for v_, stl in (("ALARM", BAD), ("WATCH", SERIOUS), ("DECLINING", WARN), ("STABLE", GOOD), ("II UP", ("E8EFFD", "1D4ED8")), ("NO MODEL", BAD), ("NO RECENT DATA", NEUTRAL), ("TOO LITTLE HISTORY", NEUTRAL)):
    chip(ew, f"B{E0}:B{E1}", v_, stl)
# ---- selected well
heading(ew, E_S - 1, "One well", 1, EWW)
put(ew, E_S, 1, "Well", F_B)
put(ew, E_S, 2, "=Control!$C$18", F_LINK, None, FILL_IN).alignment = CTR
note(ew, f"C{E_S}", "Follows Control!C18; pick another water injector here if you like.")
d_ = DataValidation(type="list", formula1=f"=Wells!$B$6:$B${5 + NW}")
ew.add_data_validation(d_)
d_.add(f"B{E_S}")
_en = f"MATCH($B${E_S},$A${E0}:$A${E1},0)"
for j, h in enumerate(("Year", "II", "Year ", "Reference", "Change that counts", "Rate", "IWHP"), 46):
    hdr(ew, E_S + 1, j, h, 11)
for k in range(NBK):
    r = E_S + 2 + k
    pk = lambda key: f"INDEX(${CL(2 + k)}${EM[key] + 1}:${CL(2 + k)}${EM[key] + NW},{_en})"
    put(ew, r, 46, f"={pk('X')}", F_N, "0.00", border=NOB)
    for c_, key, f_ in ((47, "II", "0.0"), (51, "RATE", "0"), (52, "IWHP", "0")):
        put(ew, r, c_, f"=IF(ISNUMBER({pk(key)}),{pk(key)},NA())", F_N, f_, border=NOB)
for r, k in ((E_S + 2, 14), (E_S + 3, 0)):
    put(ew, r, 48, f"=$AT${E_S + 2 + k}", F_N, "0.00", border=NOB)
    _er = lambda key: f"INDEX(${EC[key]}${E0}:${EC[key]}${E1},{_en})"
    put(ew, r, 49, f"=IF(ISNUMBER({_er('EW_REF')}),{_er('EW_REF')},NA())", F_N, "0.0", border=NOB)
    put(ew, r, 50, f"=IF(ISNUMBER({_er('EW_LIM')}),{_er('EW_REF')}*(1-{_er('EW_LIM')}),NA())", F_N, "0.0", border=NOB)
_na = lambda ws_, rng: ws_.conditional_formatting.add(rng, FormulaRule(formula=[f"ISNA({rng.split(':')[0]})"], font=Font(name=FONT, color="E3E8EF")))
_na(ew, f"AT{E_S + 2}:AZ{E_S + 1 + NBK}")
_na(ew, f"B{EM['Y'] + 1}:{CL(1 + NBK)}{EM['Y'] + NW}")
_cr = lambda c_, a, b: Reference(ew, min_col=c_, min_row=a, max_row=b)
s0, s1 = E_S + 2, E_S + 1 + NBK
_c = date_chart("II of each point, against its reference", at_cm(ew, 0, E_S + 2, 21, 9.2), [(_cr(46, s0, s1), _cr(47, s0, s1), "257DE0", None, 6, False, "II"), (_cr(48, s0, s0 + 1), _cr(49, s0, s0 + 1), MUTED, None, 0, True, "Reference"),
                (_cr(48, s0, s0 + 1), _cr(50, s0, s0 + 1), "B42318", None, 0, True, "Change that counts")], "II (bbl/d/psi)", 21, 9.2, ws=ew)
_c.y_axis.scaling.min = None
date_chart("Rate", at_cm(ew, 21.4, E_S + 2, 15, 9.2), [(_cr(46, s0, s1), _cr(51, s0, s1), INK, None, 6, False, "Median rate")], "Rate (bbl/d)", 15, 9.2, ws=ew)
date_chart("IWHP", at_cm(ew, 36.8, E_S + 2, 15, 9.2), [(_cr(46, s0, s1), _cr(52, s0, s1), "F47230", None, 6, False, "Median IWHP")], "IWHP (psig)", 15, 9.2, ws=ew)
heading(ew, E_M, "All wells: II of each point, reference = 100", 1, EWW)
for n, w in enumerate(water_wells):
    row_ = lambda key: Reference(ew, min_col=2, max_col=1 + NBK, min_row=EM[key] + 1 + n)
    _c = date_chart(w, at_cm(ew, 13 * (n % 4), E_M + 2 + 13 * (n // 4), 12.6, 6.3), [(row_("X"), row_("Y"), "257DE0", None, 5, False, w)], "II", 12.6, 6.3, small=True, ws=ew)
    _c.y_axis.scaling.min, _c.y_axis.scaling.max, _c.x_axis.majorUnit = 50, 130, 1
ew.freeze_panes = f"C{E0}"
finish(ew, 90)

# ================================================================ Friction_Match
# Straight line through the gauge points of SRIT_Data: (IWHP + head - gauge) = own offset of the test + friction x calculated friction.
# Several rates separate friction (grows with the rate) from head, depth and gauge zero (do not). Macro RunFriction reads FM_* and SD_* keys.
fm = wb.create_sheet("Friction_Match")
FMC = [("FM_WELL", "Well", 12, None), ("FM_STATUS", "Status", 19, None), ("FM_FROM", "Use tests since, optional", 13, "dd-mmm-yyyy"), ("FM_F", "Measured / calculated friction", 11, "0.00"), ("FM_PM", "\u00b1 (95 %)", 11, "0.00"),
       ("FM_DO", "What to do", 118, None),
       ("FM_N", "Gauge points", 9, "0"), ("FM_G", "Tests", 9, "0"), ("FM_QMAX", "Highest rate (bbl/d)", 10, "#,##0"), ("FM_S", "Scatter (psi)", 9, "0.0"),
       ("FM_C", "Calculated minus gauge without flow (psi)", 13, "+0.0;-0.0;0.0"),
       ("FM_E0", "Roughness now (in)", 10, "0.00000"), ("FM_E1", "Roughness that fits (in)", 10, "0.00000"), ("FM_D1", "or tubing ID that fits (in)", 10, "0.000"),
       ("FM_P0", "Friction now (psi)", 10, "0.0"), ("FM_P1", "Friction matched (psi)", 10, "0.0"), ("FM_I0", "II now", 9, "0.0"), ("FM_I1", "II matched", 9, "0.0"), ("FM_DI", "II change", 9, "+0.0%;-0.0%;0.0%"),
       ("FM_R0", "Friction now / measured", 11, "0.00"), ("FM_R1", "With the roughness that fits / measured", 13, "0.00"), ("FM_STATE", "PROSPER run", 11, None), ("FM_RUN", "Run result", 34, None), ("FM_TIME", "Run time", 17, "dd-mmm-yyyy hh:mm"),
       ("FM_SIG", "Model at the run", 10, None), ("FM_SIGNOW", "Model now", 10, None),
       ("FM_SXX", "Sxx", 10, "0.00E+00"), ("FM_SXY", "Sxy", 10, "0.00E+00"), ("FM_SYY", "Syy", 10, "0.00E+00"), ("FM_RE", "Reynolds at highest rate", 10, "0.00E+00"), ("FM_F0", "Friction factor now", 10, "0.00000"), ("FM_F1", "Friction factor that fits", 10, "0.00000"),
       ("FM_W1", "ID, pass 1", 9, "0.000"), ("FM_W2", "ID, pass 2", 9, "0.000"), ("FM_W3", "ID, pass 3", 9, "0.000")]
FC = {k: CL(i) for i, (k, *_r) in enumerate(FMC, 1)}
FW = 24
band(fm, "Tubing friction match  \u00b7  calculated friction against downhole gauges", FW)
note(fm, "A2", "Uses every step on SRIT_Data that has a gauge BHP. Friction grows with the rate; head, gauge depth and gauge zero do not. At least three rates on one date can therefore separate them.")
hdr(fm, 4, 1, "Settings")
hdr(fm, 4, 2, None)
hdr(fm, 4, 3, "Value")
setting(fm, 5, "Good if known within \u00b1", 0.25, "0.00", FILL_ASSUME, "Assumed. 0.25 = the friction is known within 25 % of the calculated one; otherwise WEAK.")
setting(fm, 6, "Head difference to check (psi)", 15, "0", FILL_ASSUME, "Assumed. A larger difference without flow points at gauge depth, TVD, salinity or gauge zero, not at friction.")
setting(fm, 7, "Tests to run in PROSPER", "LATEST", None, FILL_IN, "LATEST = the latest test with a gauge, ALL = every test used here.")
limit_check(fm, "C5", 0.02, 2, "Good if known within")
limit_check(fm, "C6", 0, 500, "Head difference (psi)")
d_ = DataValidation(type="list", formula1='"LATEST,ALL"')
fm.add_data_validation(d_)
d_.add("C7")
FK = 12
F0, F1 = FK + 1, FK + NW
for c1, c2, t in ((1, 6, ""), (7, 11, "Gauge data"), (12, 14, "What would explain it"), (15, 19, "Effect at the test point"), (20, 24, "PROSPER (macro 'Friction in PROSPER')"), (25, 35, "Working columns")):
    group(fm, FK - 2, c1, c2, t)
put_table(fm, FMC, FK - 1, FK, 58)
for n, w in enumerate(water_wells):
    r, cr, wr = F0 + n, CROW[w], WROW[w]
    V = {k: f"${a}{r}" for k, a in FC.items()}
    mine = f"{sr('SD_WELL')},{V['FM_WELL']}"
    ID, E_ = wref("TBG_ID", wr), wref("TBG_ROUGH", wr)
    df = f"({V['FM_N']}-{V['FM_G']}-1)"
    fac = lambda d, re_: f"(0.25/LOG10({E_}/(3.7*{d})+5.74/({re_})^0.9)^2)"
    idp = lambda d: f'=IF(ISNUMBER({V["FM_F1"]}),{ID}*({fac(d, f"{V['FM_RE']}*{ID}/{d}")}/{V["FM_F1"]})^(1/5),"")'
    has = f"ISNUMBER({V['FM_F']})"
    q, dpf_, pwf = cref("TEST_RATE", cr), cref("DPF", cr), cref("PWF_TEST", cr)
    dp1 = f"({pwf}+{dpf_}*(1-{V['FM_F']})-{cref('PRES', cr)})"
    F = {
        "FM_WELL": f"={wref('WELL', wr)}",
        "FM_N": f'=COUNTIFS({mine},{sr("SD_FX")},">0")', "FM_G": f"=ROUND(SUMIFS({sr('SD_FN')},{mine}),0)",
        "FM_SXX": f"=SUMIFS({sr('SD_FXX')},{mine})", "FM_SXY": f"=SUMIFS({sr('SD_FXY')},{mine})", "FM_SYY": f"=SUMIFS({sr('SD_FYY')},{mine})",
        "FM_F": f'=IF(AND({df}>=1,{V["FM_SXX"]}>0.01),{V["FM_SXY"]}/{V["FM_SXX"]},"")',
        "FM_S": f'=IF({has},SQRT(MAX(0,{V["FM_SYY"]}-{V["FM_F"]}*{V["FM_SXY"]})/{df}),"")',
        "FM_PM": f'=IF({has},TINV(0.05,{df})*{V["FM_S"]}/SQRT({V["FM_SXX"]}),"")',
        "FM_C": f'=IF({has},(SUMIFS({sr("SD_FY")},{mine})-{V["FM_F"]}*SUMIFS({sr("SD_FX")},{mine}))/{V["FM_N"]},"")',
        "FM_RE": f'=IF({has},1488*{cref("RHO", cr)}*({V["FM_QMAX"]}*5.615/86400/(PI()/4*({ID}/12)^2))*({ID}/12)/{wref("MU_W", wr)},"")',
        "FM_F0": f'=IF({has},{fac(ID, V["FM_RE"])},"")',
        "FM_F1": f'=IF({has},IF({V["FM_F"]}>0,{V["FM_F0"]}*{wref("FRIC_MULT", wr)}*{V["FM_F"]},""),"")',
        "FM_E0": f"={E_}",
        "FM_E1": f'=IF(ISNUMBER({V["FM_F1"]}),IF(10^(-0.5/SQRT({V["FM_F1"]}))>5.74/{V["FM_RE"]}^0.9,3.7*{ID}*(10^(-0.5/SQRT({V["FM_F1"]}))-5.74/{V["FM_RE"]}^0.9),"none"),"")',
        "FM_W1": idp(ID), "FM_W2": idp(V["FM_W1"]), "FM_W3": idp(V["FM_W2"]), "FM_D1": idp(V["FM_W3"]),
        "FM_P0": f'=IF({has},{dpf_},"")', "FM_P1": f'=IF(AND({has},ISNUMBER({dpf_})),{dpf_}*{V["FM_F"]},"")',
        "FM_I0": f"={cref('II_CAL', cr)}",
        "FM_I1": f'=IF(AND({has},ISNUMBER({V["FM_I0"]})),IF({dp1}>0,{q}/{dp1},""),"")',
        "FM_DI": f'=IF(ISNUMBER({V["FM_I1"]}),{V["FM_I1"]}/{V["FM_I0"]}-1,"")',
        "FM_STATUS": f'=IF({V["FM_N"]}=0,"NO GAUGE DATA",IF(NOT({has}),"TOO FEW POINTS",IF({V["FM_PM"]}>$C$5,"WEAK",IF(ABS({V["FM_F"]}-1)<={V["FM_PM"]},"AGREES",IF(ISNUMBER({V["FM_E1"]}),"CHANGE","CHECK DATA")))))',
        "FM_DO": f'=IF({V["FM_STATUS"]}="NO GAUGE DATA","Needs downhole gauge pressures (SRIT_Data): surface-only SRITs cannot separate friction from II",IF({V["FM_STATUS"]}="TOO FEW POINTS","Needs at least three different rates on one date",'
                 f'IF({V["FM_STATUS"]}="WEAK","Not precise enough: add a test, if possible with a higher rate",IF({V["FM_STATUS"]}="AGREES","The calculated friction agrees with the gauges: nothing to change",'
                 f'IF({V["FM_STATUS"]}="CHECK DATA","Less friction than in a smooth pipe: check tubing ID, rate meter and gauges",'
                 f'"Set Wells!TBG_ROUGH to "&FIXED({V["FM_E1"]},5)&IF({wref("FRIC_MULT", wr)}<>1," and FRIC_MULT to 1","")&", then recalibrate"&IF({V["FM_F"]}>1,". If it is scale: ID "&FIXED({V["FM_D1"]},2)&" in","")))))'
                 f'&IF(ABS(N({V["FM_C"]}))>$C$6,". Head "&FIXED(ABS({V["FM_C"]}),0)&" psi too "&IF({V["FM_C"]}>0,"high","low")&": check gauge depth, TVD, salinity",""))',
        "FM_R0": f'=IF(AND({V["FM_STATE"]}="OK",N({V["FM_F"]})>0),IFERROR(SUMIFS({sr("SD_FP0")},{mine})/SUMIFS({sr("SD_FPX")},{mine})/{V["FM_F"]},""),"")',
        "FM_R1": f'=IF(AND({V["FM_STATE"]}="OK",N({V["FM_F"]})>0,COUNTIFS({mine},{sr("SD_FB1")},">0")>0),IFERROR(SUMIFS({sr("SD_FP1")},{mine})/SUMIFS({sr("SD_FPX")},{mine})/{V["FM_F"]},""),"")',
        "FM_STATE": f'=IF({V["FM_RUN"]}="","NOT RUN",IF({V["FM_SIG"]}<>{V["FM_SIGNOW"]},"STALE",IF(LEFT({V["FM_RUN"]},7)="Stopped","FAILED","OK")))',
        "FM_SIGNOW": f'={cref("CAL_SIG_NOW", cr)}&"|N="&{V["FM_N"]}&"|"&{V["FM_SXX"]}&"|"&{V["FM_SXY"]}&"|C="&{V["FM_C"]}&"|"&$C$7',
    }
    for j, (k, h, w_, f_) in enumerate(FMC, 1):
        c = put(fm, r, j, F.get(k), F_IN if k == "FM_FROM" else F_LINK if k in ("FM_WELL", "FM_E0", "FM_I0") or (k not in F and k != "FM_QMAX") else F_N if j > FW else F_B if k == "FM_F" else F_CALC, f_, FILL_IN if k == "FM_FROM" else None)
        c.alignment = Alignment(vertical="center", horizontal="center" if k in ("FM_STATUS", "FM_FROM", "FM_N", "FM_G", "FM_STATE") else "fill" if k in ("FM_SIG", "FM_SIGNOW") else "left" if k == "FM_DO" else "right" if k == "FM_E1" else None, indent=1 if k == "FM_DO" else 0)
    qm = fm.cell(r, 1 + [x[0] for x in FMC].index("FM_QMAX"))
    array(fm, r, qm.column, f'=IF({V["FM_N"]}>0,MAX(IF(({sr("SD_WELL")}={V["FM_WELL"]})*ISNUMBER({sr("SD_FX")}),{sr("SD_RATE")})),"")')
    fm.row_dimensions[r].height = 18
note(fm, f"A{F1 + 1}", "Roughness is used because the same input feeds both models: Wells!TBG_ROUGH is pushed to PROSPER. Scale narrows the tubing instead, and then grows from test to test: see the chart on the right. A caliper run decides.")
note(fm, f"A{F1 + 2}", "Each test has its own gauge offset, so a gauge zero that differs between tests does not disturb the friction. EXAMPLE rows are ignored.")
note(fm, f"A{F1 + 3}", "Surface readings only? Read the IWHP within seconds after a quick shut-in: last injecting IWHP minus that reading = friction in tubing and perforations at that rate. Compare it with column L of SRIT_Data.")
for v_, stl in (("CHANGE", WARN), ("AGREES", GOOD), ("WEAK", SERIOUS), ("CHECK DATA", BAD), ("NO GAUGE DATA", NEUTRAL), ("TOO FEW POINTS", NEUTRAL)):
    chip(fm, f"B{F0}:B{F1}", v_, stl)
for v_, stl in STATE_CHIPS:
    chip(fm, f"{FC['FM_STATE']}{F0}:{FC['FM_STATE']}{F1}", v_, stl)
for k_ in ("FM_R0", "FM_R1"):
    a_ = FC[k_]
    chip_if(fm, f"{a_}{F0}:{a_}{F1}", f'IF(ISNUMBER({a_}{F0}),ABS({a_}{F0}-1)>0.1,FALSE)', WARN)
# ---- selected well: points, lines, and friction test by test
F_S = F1 + 5
heading(fm, F_S - 1, "One well", 1, FW)
put(fm, F_S, 1, "Well", F_B)
put(fm, F_S, 2, "=Control!$C$18", F_LINK, None, FILL_IN).alignment = CTR
note(fm, f"C{F_S}", "Follows Control!C18; pick another water injector here if you like.")
d_ = DataValidation(type="list", formula1=f"=Wells!$B$6:$B${5 + NW}")
fm.add_data_validation(d_)
d_.add(f"B{F_S}")
_fn = f"MATCH($B${F_S},$A${F0}:$A${F1},0)"
_fs = lambda key: f"INDEX(${FC[key]}${F0}:${FC[key]}${F1},{_fn})"
_cw = lambda key: f"INDEX(Calibration!${CL(CK[key])}$6:${CL(CK[key])}${LASTC},MATCH($B${F_S},Calibration!$A$6:$A${LASTC},0))"
_ww = lambda key: f"INDEX(Wells!${CL(WK[key])}$6:${CL(WK[key])}${LASTW},MATCH($B${F_S},Wells!$B$6:$B${LASTW},0))"
NFP, NFL, PF = 60, 13, F_S + 2
for j, h in enumerate(("Rate", "Measured friction", "Rate ", "Calculated", "Matched", "Year", "Friction of each test", "\u00b1", "Test no."), 46):
    hdr(fm, PF - 1, j, h, 11)
for i in range(NFP):
    r = PF + i
    m_ = f"MATCH({_fn}*1000+{i + 1},{sr('SD_FO')},0)"
    g_ = lambda key: f"INDEX({sr(key)},{m_})"
    put(fm, r, 46, f"=IFERROR({g_('SD_RATE')},NA())", F_N, "0", border=NOB)
    # own offset of the test removed; scaled to mid-perf depth when the gauge hung higher
    put(fm, r, 47, f"=IFERROR(({g_('SD_FYC')}+{_fs('FM_F')}*({g_('SD_FX')}-{g_('SD_FXC')}))*{g_('SD_DPF')}/{g_('SD_FX')},NA())", F_N, "0.0", border=NOB)
for i in range(NFL):
    r = PF + i
    put(fm, r, 48, f"=IFERROR({i}/{NFL - 1}*1.1*{_fs('FM_QMAX')},NA())", F_N, "0", border=NOB)
    x = f"$AV{r}"
    v_ = f"({x}*5.615/86400/(PI()/4*({_ww('TBG_ID')}/12)^2))"
    put(fm, r, 49, f"=IFERROR(IF({x}=0,0,{_ww('FRIC_MULT')}*0.25/LOG10({_ww('TBG_ROUGH')}/(3.7*{_ww('TBG_ID')})+5.74/(1488*{_cw('RHO')}*{v_}*({_ww('TBG_ID')}/12)/{_ww('MU_W')})^0.9)^2*({_ww('MD_PERF')}/({_ww('TBG_ID')}/12))*{_cw('RHO')}*{v_}^2/(2*32.174)/144),NA())", F_N, "0.0", border=NOB)
    put(fm, r, 50, f"=IFERROR($AW{r}*{_fs('FM_F')},NA())", F_N, "0.0", border=NOB)
for i in range(NK):                                   # friction of each test on its own: scale shows as a rise over the years
    r = PF + i
    put(fm, r, 54, f'=IFERROR(INDEX(SRIT_Trend!${CL(2 + i)}${MAT["ROW"] + 1}:${CL(2 + i)}${MAT["ROW"] + NW},{_fn})+0,"")', F_N, "0", border=NOB)
    t_ = f"$BB{r}"
    s_x, s_y, s_yy = (f"SUMIFS({sr(k)},{sr('SD_TEST')},{t_})" for k in ("SD_FXX", "SD_FXY", "SD_FYY"))
    cnt = f"COUNTIFS({sr('SD_TEST')},{t_},{sr('SD_FXX')},\">=0\")"
    use = f"AND(ISNUMBER({t_}),IF(ISNUMBER({t_}),{cnt}>=3,FALSE))"
    dt_ = f"INDEX({tr('ST_DATE')},{t_})"
    put(fm, r, 51, f"=IF({use},{decimal_year(dt_)},NA())", F_N, "0.00", border=NOB)
    put(fm, r, 52, f"=IF({use},{s_y}/{s_x},NA())", F_N, "0.00", border=NOB)
    put(fm, r, 53, f"=IF({use},TINV(0.05,{cnt}-2)*SQRT(MAX(0,{s_yy}-{s_y}^2/{s_x})/({cnt}-2)/{s_x}),0)", F_N, "0.00", border=NOB)
_na(fm, f"AT{PF}:BA{PF + NFP - 1}")
fc_ = ScatterChart()
fc_.title, fc_.x_axis.title, fc_.y_axis.title = "Selected well: friction against rate", "Rate (bbl/d)", "Friction to mid-perf (psi)"
for xc, yc, n_, kind, colr, sz in ((48, 49, NFL, "line", MUTED, 1.75), (48, 50, NFL, "line", "257DE0", 2.25), (46, 47, NFP, "marker", INK, 7)):
    s_ = Series(Reference(fm, min_col=yc, min_row=PF - 1, max_row=PF + n_ - 1), Reference(fm, min_col=xc, min_row=PF, max_row=PF + n_ - 1), title_from_data=True)
    style_series(s_, kind, colr, sz)
    fc_.series.append(s_)
fc_.x_axis.scaling.min = fc_.y_axis.scaling.min = 0
fc_.height, fc_.width = 9.5, 21
chart_style(fc_)
fc_.x_axis.number_format = fc_.y_axis.number_format = "#,##0"
fc_.roundedCorners = False
fc_.title.overlay = fc_.x_axis.title.overlay = fc_.y_axis.title.overlay = fc_.legend.overlay = False
fc_.x_axis.delete = fc_.y_axis.delete = False
fm.add_chart(fc_, at_cm(fm, 0, F_S + 2, 21, 9.5))
_fr = lambda c_: Reference(fm, min_col=c_, min_row=PF, max_row=PF + NK - 1)
_c = date_chart("Selected well: friction of each test (1 = calculated)", at_cm(fm, 21.4, F_S + 2, 21, 9.5), [(_fr(51), _fr(52), "F47230", f"'Friction_Match'!$BA${PF}:$BA${PF + NK - 1}", 8, False, "Measured / calculated (\u00b1 95 %)")], "Measured / calculated", 21, 9.5, ws=fm)
_c.y_axis.number_format = "0.0"
fm.freeze_panes = f"C{F0}"
finish(fm, 90)

# ---------------------------------------------------------------- 4. Date_Check: PROSPER vs native vs measured at other dates
# Macro RunOtherDates finds its rows and columns by the grey keys (DC_* = one row per well, PT_* = one row per well and check).
NC = 6                                                # checks (date windows), shared by all wells
dc = wb.create_sheet("Date_Check")
DW = 24
band(dc, "Date check  \u00b7  PROSPER against measured and native rate at other dates", DW)
note(dc, "A2", "The calibrated PI is held fixed and PROSPER runs at the IWHP measured in each window. At the calibration point PROSPER matches by design, "
               "so only windows outside the calibration window count as a test. Run 'PROSPER at other dates'. Nothing is saved.")
for c_, w in enumerate((24, 17, 13, 13, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 20, 34, 18, 13, 13, 10, 10, 10), 1):
    dc.column_dimensions[CL(c_)].width = w
hdr(dc, 4, 1, "Windows to check")
_m0 = (days[0].replace(day=1) + dt.timedelta(32)).replace(day=1)                 # first full month
_m1 = (cal_start.replace(day=1) - dt.timedelta(1)).replace(day=1)                # last full month before the calibration window
_mn = (_m1.year - _m0.year) * 12 + _m1.month - _m0.month
for k in range(NC):
    a = _m0.year * 12 + _m0.month - 1 + round(k * _mn / (NC - 1))
    f_ = dt.date(a // 12, a % 12 + 1, 1)
    t_ = (f_ + dt.timedelta(32)).replace(day=1) - dt.timedelta(1)
    hdr(dc, 4, 2 + k, f"Check {k + 1}")
    for r, v in ((5, f_), (6, t_)):
        put(dc, r, 2 + k, v, F_IN, "dd-mmm-yyyy", FILL_IN).alignment = CTR
put(dc, 5, 1, "From", F_CALC)
put(dc, 6, 1, "To (same day = one day, e.g. an SRIT)", F_CALC)
put(dc, 7, 1, "Minimum OK days", F_CALC)
put(dc, 7, 2, 10, F_IN, "0", FILL_ASSUME).alignment = CTR
put(dc, 8, 1, "Limit for a match", F_CALC)
put(dc, 8, 2, 0.05, F_IN, "0%", FILL_ASSUME).alignment = CTR
note(dc, "C7", "Counts in full only when the window is at least that long.")
dc.column_dimensions["A"].width = 36
V_ = 22                                                # section 1
VK, V0 = V_ + 3, V_ + 4                                # key row, first well
Q_ = V0 + len(wells) + 3                               # section 2
QK, Q0 = Q_ + 3, Q_ + 4
heading(dc, V_, "1.  Result by well", 1, DW)
for c1, c2, t in ((1, 3, ""), (4, 10, "Windows outside the calibration window"), (11, 16, "PROSPER rate against measured, by check"), (17, 20, "Last run")):
    group(dc, V_ + 1, c1, c2, t)
DCOLS = [("DC_WELL", "Well"), ("DC_RESULT", "Result"), ("DC_CAL", "Calibrated PI used?"), ("DC_N", "Checks compared"), ("DC_AVG", "PROSPER typical error"),
         ("DC_MAX", "PROSPER largest error"), ("DC_NAT", "Native typical error"), ("DC_PN", "PROSPER against native"), ("DC_BHP", "BHP against native (psi)"),
         ("DC_RANGE", "IWHP range tested (psi)")] + [(f"DC_E{k + 1}", f"Check {k + 1}") for k in range(NC)] + \
        [("DC_PI", "PI used"), ("DC_NOTE", "Run result"), ("DC_TIME", "Run time"), ("DC_SIG", "Model at the run"), ("DC_SIGNOW", "Model now")]
PCOLS = [("PT_WELL", "Well"), ("PT_NO", "Check"), ("PT_FROM", "From"), ("PT_TO", "To"), ("PT_N", "OK days"), ("PT_RATE", "Measured rate"), ("PT_WHP", "Measured IWHP (psig)"),
         ("PT_INCAL", "In calibration window?"), ("PT_NATIVE", "Native rate"), ("PT_NPWF", "Native Pwf (psig)"), ("PT_PR_RATE", "PROSPER rate"),
         ("PT_PR_BHP", "PROSPER BHP (psig)"), ("PT_EPR", "PROSPER vs measured"), ("PT_ENAT", "Native vs measured"), ("PT_EPN", "PROSPER vs native"),
         ("PT_DBHP", "BHP difference (psi)"), ("PT_MEANS", "What it means"), ("PT_RUN", "Run"), ("PT_USED", "IWHP used"),
         ("PT_Q1", "Working: rate before last step"), ("PT_K", "Working: friction"), ("PT_A1", "Working"), ("PT_A2", "Working"), ("PT_A3", "Working")]
PC = {k: CL(i) for i, (k, _) in enumerate(PCOLS, 1)}
DC = {k: CL(i) for i, (k, _) in enumerate(DCOLS, 1)}
for cols, hr, kr in ((DCOLS, V_ + 2, VK), (PCOLS, Q_ + 2, QK)):
    for j, (k, h) in enumerate(cols, 1):
        hdr(dc, hr, j, h)
        c = dc.cell(kr, j, k)
        c.font, c.fill, c.alignment = F_KEY, FILL_KEY, Alignment(horizontal="center")
    dc.row_dimensions[hr].height = 44
heading(dc, Q_, "2.  Every well and check", 1, DW)
for c1, c2, t in ((1, 5, "Window"), (6, 8, "Measured (average of OK days)"), (9, 10, "Native model"), (11, 12, "PROSPER"), (13, 17, "Comparison"), (18, 24, "Macro and working columns")):
    group(dc, Q_ + 1, c1, c2, t)
PCT = "+0.0%;-0.0%;0.0%"
for n, w in enumerate(wells):
    cr, wr, gas, v = CROW[w], WROW[w], w in gas_wells, V0 + n
    p0, p1 = Q0 + n * NC, Q0 + n * NC + NC - 1
    rf = "#,##0.0" if gas else "#,##0"
    sg, now = f"${DC['DC_SIG']}${v}", f"${DC['DC_SIGNOW']}${v}"
    for k in range(NC):
        r, wc = p0 + k, CL(2 + k)
        P = {a: f"{b}{r}" for a, b in PC.items()}
        put(dc, r, 1, f"={wref('WELL', wr)}", F_LINK)
        put(dc, r, 2, k + 1, F_CALC, "0").alignment = CTR
        put(dc, r, 3, f"={wc}$5", F_CALC, "dd-mmm-yyyy")
        put(dc, r, 4, f"={wc}$6", F_CALC, "dd-mmm-yyyy")
        crit = period(w, P["PT_FROM"], P["PT_TO"])
        enough = f"{P['PT_N']}>=MAX(1,MIN($B$7,{P['PT_TO']}-{P['PT_FROM']}+1))"
        put(dc, r, 5, f"=COUNTIFS({crit})", F_CALC, "0")
        put(dc, r, 6, f'=IF({enough},AVERAGEIFS({drng(w, "Rate")},{crit}),"")', F_CALC, rf)
        put(dc, r, 7, f'=IF({enough},AVERAGEIFS({drng(w, "IWHP")},{crit}),"")', F_CALC, "#,##0.0")
        put(dc, r, 8, f'=IF(AND({P["PT_FROM"]}<={wref("CAL_END", wr)},{P["PT_TO"]}>={wref("CAL_START", wr)}),"YES","no")', F_CALC).alignment = CTR
        if gas:
            for c_ in (9, 10, 14, 15, 16, 20, 21):
                put(dc, r, c_, "n/a", F_N).alignment = CTR
        else:
            II, PH, PR, KF = cref("II_CAL", cr), cref("PH", cr), cref("PRES", cr), cref("KFRIC", cr)
            a_ = f"({P['PT_WHP']}+{PH}-{PR})"
            put(dc, r, 20, f'=IF(AND(ISNUMBER({P["PT_WHP"]}),ISNUMBER({II}),ISNUMBER({KF})),{working_rate(II, cr, wr, a_)},"")', F_N, "#,##0")
            q1 = P["PT_Q1"]
            put(dc, r, 21, f'=IF(ISNUMBER({q1}),IF({q1}>0,{KF}*0.25/LOG10({wref("TBG_ROUGH", wr)}/(3.7*{wref("TBG_ID", wr)})+5.74/({cref("RE_NO", cr)}*{q1}/{cref("TEST_RATE", cr)})^0.9)^2/{cref("FDARCY", cr)},{KF}),"")',
                F_N, "0.00E+00")
            put(dc, r, 9, f'=IF(ISNUMBER({P["PT_K"]}),{model_rate(II, P["PT_K"], a_)},"")', F_CALC, "#,##0")
            put(dc, r, 10, f'=IF(ISNUMBER({P["PT_NATIVE"]}),{P["PT_WHP"]}+{PH}-{P["PT_K"]}*{P["PT_NATIVE"]}^2,"")', F_CALC, "#,##0")
            put(dc, r, 14, f'=IF(AND(ISNUMBER({P["PT_RATE"]}),ISNUMBER({P["PT_NATIVE"]})),{P["PT_NATIVE"]}/{P["PT_RATE"]}-1,"")', F_CALC, PCT)
            put(dc, r, 15, f'=IF(AND(ISNUMBER({P["PT_EPR"]}),ISNUMBER({P["PT_NATIVE"]})),IF({P["PT_NATIVE"]}>0,{P["PT_PR_RATE"]}/{P["PT_NATIVE"]}-1,""),"")', F_CALC, PCT)
            put(dc, r, 16, f'=IF(AND(ISNUMBER({P["PT_EPR"]}),ISNUMBER({P["PT_NPWF"]}),ISNUMBER({P["PT_PR_BHP"]})),{P["PT_PR_BHP"]}-{P["PT_NPWF"]},"")', F_CALC, "+0;-0;0")
        for c_, fm in ((11, rf), (12, "#,##0"), (18, None), (19, "0.0")):
            put(dc, r, c_, None, F_LINK, fm)
        state = (f'IF(NOT(ISNUMBER({P["PT_RATE"]})),"NO DATA",IF({P["PT_RUN"]}="","NOT RUN",'
                 f'IF(OR({sg}<>{now},ABS(N({P["PT_USED"]})-N({P["PT_WHP"]}))>0.001),"STALE",IF({P["PT_RUN"]}<>"OK","FAILED",')
        good = f'AND(ISNUMBER({P["PT_RATE"]}),{P["PT_RUN"]}="OK",{sg}={now},ABS(N({P["PT_USED"]})-N({P["PT_WHP"]}))<=0.001,ISNUMBER({P["PT_PR_RATE"]}))'
        put(dc, r, 13, f'=IF({good},{P["PT_PR_RATE"]}/{P["PT_RATE"]}-1,"")', F_CALC, PCT)
        lim = "$B$8"
        e_, n_, x_ = (f"ABS(N({P[z]}))<={lim}" for z in ("PT_EPR", "PT_ENAT", "PT_EPN"))
        verdict = f'IF({e_},"MATCH","PROSPER OFF")' if gas else \
            f'IF(AND({e_},{n_}),"MATCH",IF({e_},"CHECK NATIVE",IF({n_},"CHECK PROSPER",IF({x_},"WELL CHANGED?","BOTH OFF"))))'
        put(dc, r, 17, f"={state}{verdict}))))", F_CALC).alignment = CTR
        # helpers for the well row: only windows outside the calibration window count
        ind = f'AND(ISNUMBER({P["PT_EPR"]}),{P["PT_INCAL"]}="no")'
        put(dc, r, 22, f'=IF({ind},ABS({P["PT_EPR"]}),"")', F_N, "0.0%")
        put(dc, r, 23, f'=IF({ind},IF(ISNUMBER({P["PT_ENAT"]}),ABS({P["PT_ENAT"]}),""),"")', F_N, "0.0%")
        put(dc, r, 24, f'=IF({ind},{P["PT_WHP"]},"")', F_N, "0.0")
        if k == NC - 1:
            for c_ in range(1, DW + 1):
                dc.cell(r, c_).border = Border(bottom=Side(style="thin", color="9FB0C6"))
    R_ = lambda key: f"{PC[key]}{p0}:{PC[key]}{p1}"
    D_ = {a: f"{b}{v}" for a, b in DC.items()}
    cnt = f"COUNT({R_('PT_A1')})"
    put(dc, v, 1, f"={wref('WELL', wr)}", F_LINK)
    put(dc, v, 2, f'=IF(COUNTIF({R_("PT_MEANS")},"STALE")>0,"STALE",IF({cnt}=0,IF(COUNTIF({R_("PT_MEANS")},"FAILED")>0,"FAILED",IF(COUNTIF({R_("PT_RUN")},"OK")>0,"NO TEST","NOT RUN")),'
                  f'IF(MAX({R_("PT_A1")})<=$B$8,"HOLDS",COUNTIF({R_("PT_A1")},">"&$B$8)&" OF "&{cnt}&" OFF")))', F_B).alignment = CTR
    put(dc, v, 3, "n/a" if gas else (f'=IF({D_["DC_PI"]}="","",IF(AND({cref("PI_STATE", cr)}="CURRENT",ISNUMBER({cref("CAL_PI", cr)})),'
                                     f'IF(ABS({D_["DC_PI"]}/{cref("CAL_PI", cr)}-1)<0.001,"YES","NO"),"NO"))'), F_N if gas else F_CALC).alignment = CTR
    put(dc, v, 4, f"={cnt}", F_CALC, "0").alignment = CTR
    put(dc, v, 5, f'=IF({cnt}>0,AVERAGE({R_("PT_A1")}),"")', F_CALC, "0.0%")
    put(dc, v, 6, f'=IF({cnt}>0,MAX({R_("PT_A1")}),"")', F_CALC, "0.0%")
    put(dc, v, 7, f'=IF(COUNT({R_("PT_A2")})>0,AVERAGE({R_("PT_A2")}),"")', F_CALC, "0.0%")
    put(dc, v, 8, f'=IFERROR(AVERAGEIFS({R_("PT_EPN")},{R_("PT_INCAL")},"no"),"")', F_CALC, PCT)
    put(dc, v, 9, f'=IFERROR(AVERAGEIFS({R_("PT_DBHP")},{R_("PT_INCAL")},"no"),"")', F_CALC, "+0;-0;0")
    put(dc, v, 10, f'=IF({cnt}>0,MAX({R_("PT_A3")})-MIN({R_("PT_A3")}),"")', F_CALC, "0")
    for k in range(NC):
        put(dc, v, 11 + k, f"={PC['PT_EPR']}{p0 + k}", F_CALC, PCT)
    put(dc, v, 17, None, F_LINK, "0.000")
    put(dc, v, 18, None, F_LINK).alignment = Alignment(horizontal="left", indent=1)
    put(dc, v, 19, None, F_LINK, "dd-mmm-yyyy hh:mm")
    put(dc, v, 20, None, F_N).alignment = Alignment(horizontal="fill")
    put(dc, v, 21, f'={cref("CAL_SIG_NOW", cr)}&"|PI="&{cref("PI_PUSH", cr)}&"|"&{cref("PI_STATE", cr)}', F_N).alignment = Alignment(horizontal="fill")
    dc.row_dimensions[v].height = 18
VL, QL = V0 + len(wells) - 1, Q0 + len(wells) * NC - 1
note(dc, f"A{VL + 1}", "HOLDS = PROSPER is within the limit in every window. An IWHP range of only a few psi tests the model over time, not over pressure: pick windows with different IWHP if you have them.")
note(dc, f"A{QL + 1}", "WELL CHANGED? = PROSPER and the native model agree with each other but not with the measurement, so injectivity or reservoir pressure was probably different then. "
                       "CHECK PROSPER / CHECK NATIVE = only that model is off.")
for v_, st_ in (("HOLDS", GOOD), ("STALE", SERIOUS), ("FAILED", BAD), ("NOT RUN", NEUTRAL), ("NO TEST", NEUTRAL)):
    chip(dc, f"B{V0}:B{VL}", v_, st_)
chip_if(dc, f"B{V0}:B{VL}", f'RIGHT(B{V0},3)="OFF"', WARN)
chip(dc, f"C{V0}:C{VL}", "YES", GOOD)
chip(dc, f"C{V0}:C{VL}", "NO", WARN)
for v_, st_ in (("MATCH", GOOD), ("WELL CHANGED?", ("E8EFFD", "1D4ED8")), ("CHECK PROSPER", WARN), ("CHECK NATIVE", WARN), ("PROSPER OFF", WARN), ("BOTH OFF", BAD),
                ("STALE", SERIOUS), ("FAILED", BAD), ("NOT RUN", NEUTRAL), ("NO DATA", NEUTRAL)):
    chip(dc, f"Q{Q0}:Q{QL}", v_, st_)
chip(dc, f"H{Q0}:H{QL}", "YES", WARN)
chip_if(dc, f"K{V0}:P{VL}", f"AND(ISNUMBER(K{V0}),ABS(N(K{V0}))>$B$8)", WARN)
# selected well: small table under the windows, with a chart
put(dc, 10, 1, '="Selected well (Control!C18): "&Control!$C$18', F_B)
for k in range(NC):
    hdr(dc, 10, 2 + k, f"={CL(2 + k)}5").number_format = "mmm-yyyy"
    for r, key in ((11, "PT_RATE"), (12, "PT_NATIVE"), (13, "PT_PR_RATE")):
        idx = f"INDEX(${PC[key]}${Q0}:${PC[key]}${QL},(MATCH(Control!$C$18,$A${V0}:$A${VL},0)-1)*{NC}+{k + 1})"
        show = f'INDEX(${PC["PT_EPR"]}${Q0}:${PC["PT_EPR"]}${QL},(MATCH(Control!$C$18,$A${V0}:$A${VL},0)-1)*{NC}+{k + 1})'
        put(dc, r, 2 + k, f'=IF(ISNUMBER({show if r == 13 else idx}),{idx},"")', F_CALC, "#,##0")
for r, t in ((11, "Measured"), (12, "Native"), (13, "PROSPER")):
    put(dc, r, 1, t, F_CALC)
_c = BarChart()
_c.type, _c.title, _c.y_axis.title = "col", "Selected well: rate in each window", "Rate (bbl/d)"
for r, colr in ((11, INK), (12, "F47230"), (13, "257DE0")):
    s_ = Series(Reference(dc, min_col=2, max_col=1 + NC, min_row=r), title=dc.cell(r, 1).value)
    s_.graphicalProperties.solidFill = colr
    s_.graphicalProperties.line.noFill = True
    _c.series.append(s_)
_c.set_categories(Reference(dc, min_col=2, max_col=1 + NC, min_row=4))   # "Check 1" ...: text, not dates
_c.gapWidth, _c.height, _c.width = 70, 8.2, 20
chart_style(_c)
_c.y_axis.number_format = "#,##0"
_c.y_axis.scaling.min = 0                              # bars must start at zero
_c.roundedCorners = False
_c.title.overlay = _c.y_axis.title.overlay = _c.legend.overlay = False
_c.x_axis.delete = _c.y_axis.delete = False
dc.add_chart(_c, "I4")
for r in range(V0, VL + 1):
    for c_ in range(1, DW + 1):
        al = dc.cell(r, c_).alignment
        dc.cell(r, c_).alignment = Alignment(horizontal=al.horizontal, vertical="center", indent=al.indent)
dc.freeze_panes = "B4"
finish(dc, 90)

# ================================================================ Prosper_Map
pm = wb.create_sheet("Prosper_Map")
band(pm, "Prosper_Map  ·  Excel field ↔ PROSPER OpenServer tag", 10)
pm["A2"] = ("Tags in yellow are PLACEHOLDERS written from common OpenServer conventions - confirm each in PROSPER (Ctrl + right-click a field "
            "shows its OpenServer string) and paste your own. Set Active = N to skip a row.")
pm["A2"].font = F_N
pm["A3"] = ("Direction: PUSH = Excel -> PROSPER before calc;  PULL = PROSPER -> Prosper_Readback;  RESULT = read after each calc;  "
            "RUN = set before each calc (value from Calibration / sensitivity loop).  Applies to: WATER, GAS or ALL.")
pm["A3"].font = F_N
pm["A4"] = ("Paste OpenServer strings in column G only. Required = Y: a failed / blank row stops that well (no calculation, no save). "
            "Required = N: failure is logged as a warning.")
pm["A4"].font = F_N
mh = [("Active", 7), ("Direction", 10), ("Applies to", 9), ("Key", 12), ("Excel sheet", 16), ("Excel field key", 14),
      ("OpenServer tag", 52), ("Units (PROSPER)", 12), ("Description", 88), ("Required (Y/N)", 10)]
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
    *[("Y", "PULL", a, k, "Wells", f, t, u, "Read back for the input check on Prosper_Readback" + x) for a, k, f, t, u, x in (
        ("WATER", "WC", "WC", "PROSPER.SIN.IPR.Single.Wc", "%", ""),
        ("WATER", "SAL", "SAL_PPM", "PROSPER.PVT.Input.WatSal", "ppm", ""),
        ("GAS", "GAS_SG", "GAS_SG", "PROSPER.PVT.Input.GasGrav", "sp.gr.", ""),
        ("GAS", "H2S", "H2S", "PROSPER.PVT.Input.H2S", "mol%", ""),
        ("GAS", "CO2", "CO2", "PROSPER.PVT.Input.CO2", "mol%", ""),
        ("ALL", "DEV_MD", "MD_PERF", "PROSPER.SIN.EQP.Devn.Data[1].Md", "ft", ""),
        ("ALL", "TBG_MD", "TBG_MD", "PROSPER.SIN.EQP.Down.Data[1].Depth", "ft", ""),
        ("ALL", "TBG_ROUGH", "TBG_ROUGH", "PROSPER.SIN.EQP.Down.Data[1].TIR", "in", ""),
        ("ALL", "GEO_T0", "WHT", "PROSPER.SIN.EQP.Geo.Data[0].Tmp", "degF", " (never copied to Wells)"),
        ("ALL", "GEO_MD1", "MD_PERF", "PROSPER.SIN.EQP.Geo.Data[1].Md", "ft", " (never copied to Wells)"),
        ("ALL", "GEO_T1", "TRES", "PROSPER.SIN.EQP.Geo.Data[1].Tmp", "degF", " (never copied to Wells)"))],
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
for a in ("A2", "A3", "A4"):
    pm[a].alignment = Alignment(vertical="center", indent=1)
_lr = 5 + len(maprows)
chip_if(pm, f"A6:J{_lr}", '$A6="N"', NEUTRAL)                       # inactive rows greyed
for v_, st_ in {"PUSH": ("E8EFFD", "1D4ED8"), "RUN": ("F1EAFE", "6D28D9"), "RESULT": GOOD, "PULL": ("EEF2F6", "475569")}.items():
    chip(pm, f"B6:B{_lr}", v_, st_)
chip(pm, f"J6:J{_lr}", "Y", ("E8EEF6", NAVY))
for r in range(6, _lr + 1):
    pm.row_dimensions[r].height = 18
    for c_ in (1, 2, 3, 10):
        pm.cell(r, c_).alignment = Alignment(horizontal="center")
    pm.cell(r, 7).font = Font(name="Consolas", size=9, color=BLUE_IN)
finish(pm)
pm.cell(6 + len(maprows) + 1, 1, "Add rows freely (up to row 200). Indexed tags such as Data[1] address table rows (0-based) in PROSPER.").font = F_N

# ================================================================ Prosper_Results
pr = wb.create_sheet("Prosper_Results")
band(pr, "Prosper_Results  ·  written by the macros (one row per well, last run)", 18)
pr["A2"] = "Columns A-F, M, N, Q and R are read by Calibration via INDEX/MATCH. Do not move them."
pr["A2"].font = F_N
rh = [("WELL", "Well", 9), ("RUN_TIME", "Run time", 17), ("ACTION", "Last action", 16), ("PR_PI", "PROSPER PI (last run / matched)", 11),
      ("PR_RATE", "PROSPER rate at test IWHP", 12), ("PR_BHP", "PROSPER BHP (psig)", 11), ("ITER", "Iterations", 9),
      ("ERR", "Final rate error", 10), ("STATUS", "Status / message", 50),
      ("PI_FILE", "PI found in .Out when opened", 11), ("RESULT_TIME", "Time of rate / BHP results", 17),
      ("CAL_TIME", "Last converged calibration", 17), ("CAL_PI", "Calibrated PI", 11),
      ("CAL_SIG", "Input signature at calibration", 40), ("LAST_BACKUP", "Last backup before save", 50),
      ("CAL_MODEL", "Model identity at calibration (.Out file | file time | Prosper_Map fingerprint)", 50),
      ("CAL_CHECK", "Model check at the last macro (OK / INVALID: why)", 45),
      ("RES_SIG", "Input signature of the rate / BHP results", 40)]
for j, (k, h, w) in enumerate(rh, 1):
    hdr(pr, 3, j, h, w)
    c = pr.cell(4, j, k)
    c.font = F_KEY
    c.fill = FILL_KEY
for i, w in enumerate(wells):
    r = 5 + i
    put(pr, r, 1, f"=Wells!$B${6 + i}", F_LINK)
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
pr["A2"].alignment = Alignment(vertical="center", indent=1)
pr.row_dimensions[3].height = 44
_I, _Q = "I5:I19", "Q5:Q19"
for f_, st_ in (('OR(LEFT(I5,10)="Not pushed",LEFT(I5,7)="Skipped")', NEUTRAL),
                ('OR(ISNUMBER(SEARCH("NOT SAVED",I5)),ISNUMBER(SEARCH("SAVE FAILED",I5)),ISNUMBER(SEARCH("WARNING",I5)))', WARN),
                ('OR(LEFT(I5,14)="System calc OK",LEFT(I5,10)="Calibrated",LEFT(I5,13)="Inputs pushed",LEFT(I5,11)="Inputs read")', GOOD),
                ('I5<>""', BAD)):
    pr.conditional_formatting.add(_I, FormulaRule(formula=[f_], stopIfTrue=True, fill=fill(st_[0]) if st_[0] else None,
                                                  font=Font(name=FONT, color=st_[1], bold=st_[0] is not None)))
chip(pr, _Q, "OK", GOOD)
chip_if(pr, _Q, 'LEFT(Q5,7)="INVALID"', BAD)
for r in range(5, 20):
    pr.row_dimensions[r].height = 18
    for c_ in (14, 16):
        pr.cell(r, c_).font = Font(name="Consolas", size=8, color=MUTED)
finish(pr)

# ================================================================ Calibration_History
# One row is added at the bottom of the list for every calibration that was started. The macros never change or delete a row.
ch_ = wb.create_sheet("Calibration_History")
HCOLS = [("H_TIME", "Time", 19, "dd-mmm-yyyy hh:mm"), ("H_WELL", "Well", 11, None), ("H_MACRO", "Macro", 17, None), ("H_RESULT", "Result", 17, None),
         ("H_PI", "PI (accepted or best trial)", 12, "0.000"), ("H_CHANGE", "Against previous accepted", 12, "+0.0%;-0.0%;0.0%"),
         ("H_INPUTS", "Model inputs changed since the previous accepted calibration", 58, None), ("H_BEFORE", "PI before", 12, "0.000"),
         ("H_NATIVE", "Native II", 12, "0.000"), ("H_FROM", "Test window from", 14, "dd-mmm-yyyy"), ("H_TO", "Test window to", 19, "dd-mmm-yyyy"),
         ("H_RATE", "Test rate", 11, "#,##0.0"), ("H_WHP", "Test IWHP (psig)", 11, "#,##0.0"), ("H_PRES", "Pres (psig)", 11, "#,##0"),
         ("H_PR_RATE", "PROSPER rate", 11, "#,##0.0"), ("H_PR_BHP", "PROSPER BHP (psig)", 11, "#,##0"), ("H_ERR", "Rate error", 10, "0.00%"),
         ("H_ITER", "PROSPER runs", 11, "0"), ("H_SRC", "Inputs from", 10, None), ("H_SAVED", "Saved to .Out?", 10, None),
         ("H_NOTE", "Message", 60, None), ("H_SIG", "Input signature", 14, None), ("H_MODEL", "Model identity", 14, None)]
HC = {k: CL(i) for i, (k, *_r) in enumerate(HCOLS, 1)}
band(ch_, "Calibration history  \u00b7  every calibration, never overwritten", len(HCOLS))
note(ch_, "A2", "The macros add one row per calibration they start. A PI that changed while 'inputs changed' says none is a change of the well or of its test point; otherwise the inputs explain part of it.")
for j, (k, h, w, f_) in enumerate(HCOLS, 1):
    ch_.column_dimensions[CL(j)].width = w
HS0, HS1 = 6, 5 + len(wells)
HL_ = HS1 + 4                                          # list: heading, header, key row, data
HK, HD, HE = HL_ + 2, HL_ + 3, 5000
heading(ch_, 4, "1.  By well", 1, 11)
for j, h in enumerate(("Well", "Accepted", "Not accepted", "Latest accepted on", "Latest PI", "Against previous", "Inputs changed at the latest calibration", "First PI",
                       "Latest against first", "First accepted on", "PI status now"), 1):
    hdr(ch_, 5, j, h)
ch_.row_dimensions[5].height = 32


def hr(key):
    return f"${HC[key]}${HD}:${HC[key]}${HE}"


for n, w in enumerate(wells):
    r = HS0 + n
    acc = f'({hr("H_WELL")}=$A{r})*({hr("H_RESULT")}="ACCEPTED")'
    last = f"SUMPRODUCT(MAX({acc}*ROW({hr('H_WELL')})))"
    first = f"SUMPRODUCT(LARGE({acc}*ROW({hr('H_WELL')}),$B{r}))"
    pick = lambda key, row: f"=IF($B{r}>0,INDEX(${HC[key]}:${HC[key]},{row}),\"\")"
    put(ch_, r, 1, f"={wref('WELL', WROW[w])}", F_LINK)
    put(ch_, r, 2, f'=COUNTIFS({hr("H_WELL")},$A{r},{hr("H_RESULT")},"ACCEPTED")', F_CALC, "0").alignment = CTR
    put(ch_, r, 3, f'=COUNTIF({hr("H_WELL")},$A{r})-B{r}', F_CALC, "0").alignment = CTR
    put(ch_, r, 4, pick("H_TIME", last), F_CALC, "dd-mmm-yyyy hh:mm")
    put(ch_, r, 5, pick("H_PI", last), F_B, "0.000")
    put(ch_, r, 6, f'=IF($B{r}>1,INDEX(${HC["H_CHANGE"]}:${HC["H_CHANGE"]},{last}),"")', F_CALC, "+0.0%;-0.0%;0.0%")
    put(ch_, r, 7, pick("H_INPUTS", last), F_CALC).alignment = Alignment(horizontal="left", indent=1)
    put(ch_, r, 8, pick("H_PI", first), F_CALC, "0.000")
    put(ch_, r, 9, f'=IF($B{r}>1,E{r}/H{r}-1,"")', F_CALC, "+0.0%;-0.0%;0.0%")
    put(ch_, r, 10, pick("H_TIME", first), F_CALC, "dd-mmm-yyyy")
    put(ch_, r, 11, f"={cref('PI_STATE', CROW[w])}", F_LINK).alignment = CTR
for v_, st_ in (("CURRENT", GOOD), ("OUTDATED", WARN), ("NOT CALIBRATED", NEUTRAL)):
    chip(ch_, f"K{HS0}:K{HS1}", v_, st_)
# selected well: its latest accepted calibrations in time order, for the chart
NS = 12
put(ch_, 5, 13, None)
heading(ch_, 4, '="Selected well: "&Control!$C$18&" (latest 12)"', 13, 18)
for j, h in enumerate(("Accepted on", "PI", "Test rate", "Test IWHP", "Pres", "Calibration"), 13):
    hdr(ch_, 5, j, h)
_sel = f'({hr("H_WELL")}=Control!$C$18)*({hr("H_RESULT")}="ACCEPTED")'
_cnt = f'COUNTIFS({hr("H_WELL")},Control!$C$18,{hr("H_RESULT")},"ACCEPTED")'
for k in range(NS):
    r = HS0 + k
    row_ = f"SUMPRODUCT(LARGE({_sel}*ROW({hr('H_WELL')}),MIN({_cnt},{NS})-{k}))"
    for j, (key, fm) in enumerate((("H_TIME", "dd-mmm-yyyy"), ("H_PI", "0.000"), ("H_RATE", "#,##0"), ("H_WHP", "0"), ("H_PRES", "#,##0")), 13):
        put(ch_, r, j, f'=IF({_cnt}>{k},INDEX(${HC[key]}:${HC[key]},{row_}),"")', F_CALC, fm)
    put(ch_, r, 18, f'=IF({_cnt}>{k},"No. "&(MAX(0,{_cnt}-{NS})+{k + 1}),"")', F_CALC).alignment = CTR
bar_chart(ch_, "Accepted PI of the selected well", "T4", Reference(ch_, min_col=18, min_row=HS0, max_row=HS0 + NS - 1),
          [(Reference(ch_, min_col=14, min_row=5, max_row=HS0 + NS - 1), "257DE0")], "PI (STB/d/psi)", "0", w=18, h=8, zero=True)
heading(ch_, HL_, "2.  All calibrations (newest at the bottom)", 1, len(HCOLS))
for j, (k, h, w, f_) in enumerate(HCOLS, 1):
    hdr(ch_, HL_ + 1, j, h)
    c = ch_.cell(HK, j, k)
    c.font, c.fill, c.alignment = F_KEY, FILL_KEY, Alignment(horizontal="center")
    for r in range(HD, HD + 400):                      # formats ready for the macro; it copies them further down when needed
        c = ch_.cell(r, j)
        c.font = F_N if k in ("H_NOTE", "H_SIG", "H_MODEL") else F_CALC
        if f_:
            c.number_format = f_
        c.alignment = Alignment(horizontal="fill" if k in ("H_NOTE", "H_SIG", "H_MODEL") else "center" if k in ("H_WELL", "H_RESULT", "H_SRC", "H_SAVED", "H_ITER") else "left" if k == "H_INPUTS" else None,
                                indent=1 if k == "H_INPUTS" else 0)
ch_.row_dimensions[HL_ + 1].height = 44
# names of the parts of Calibration!CAL_SIG_NOW, in the same order; "-" = not a model input (test point, shown in its own columns)
_nm = {"PRES": "Reservoir pressure", "TRES": "Reservoir temperature", "WHT": "Injection temperature", "WC": "Water cut", "MD_PERF": "Mid-perf MD", "TVD_PERF": "Mid-perf TVD",
       "TBG_MD": "Tubing depth", "TBG_ID": "Tubing ID", "TBG_ROUGH": "Roughness", "SAL_PPM": "Salinity", "GAS_SG": "Gas gravity", "H2S": "H2S", "CO2": "CO2"}
ch_.cell(HL_, 21, "Parts of the input signature (read by the macro)").font = F_N
c = ch_.cell(HL_, 22, "|".join([_nm.get(k, "-") for k in SIG_KEYS] + ["-", "-", ".Out file", "Input source"]))
c.font, c.alignment = F_N, Alignment(horizontal="fill")
_rng = f"D{HD}:D{HE}"
for v_, st_ in (("ACCEPTED", GOOD), ("NOT CONVERGED", WARN), ("NOT ACCEPTED", WARN), ("FAILED", BAD)):
    chip(ch_, _rng, v_, st_)
chip(ch_, f"T{HD}:T{HE}", "YES", GOOD)
finish(ch_, 90)

# ================================================================ Prosper_Readback
rb = wb.create_sheet("Prosper_Readback")
CHK = [("PRES", "Reservoir pressure", "ALL"), ("TRES", "Reservoir temp", "ALL"), ("WC", "Water cut", "WATER"), ("SAL", "Salinity", "WATER"),
       ("GAS_SG", "Gas gravity", "GAS"), ("H2S", "H2S", "GAS"), ("CO2", "CO2", "GAS"), ("DEV_MD", "Survey MD", "ALL"), ("DEV_TVD", "Survey TVD", "ALL"),
       ("TBG_MD", "Tubing depth", "ALL"), ("TBG_ID", "Tubing ID", "ALL"), ("TBG_ROUGH", "Roughness", "ALL"), ("GEO_T0", "Geotherm surface temp", "ALL"),
       ("GEO_MD1", "Geotherm MD", "ALL"), ("GEO_T1", "Geotherm bottom temp", "ALL"), ("PI", "PI (for information)", "WATER")]
X0 = 9                                                 # input check starts in column I
band(rb, "Prosper_Readback  ·  value in PROSPER vs value in Excel", X0 + 1 + len(CHK))
for j, (h, w) in enumerate([("Well", 9), ("Key", 12), ("OpenServer tag", 50), ("PROSPER value", 14), ("Excel value", 14),
                            ("Difference", 12), ("Read time", 17)], 1):
    hdr(rb, 3, j, h, w)
# Input check: one row per well, one column per input the macros push. Reads the list in A:G, written by 'Pull inputs'.
rb.column_dimensions["H"].width = 3
note(rb, "A2", "List written by 'Pull inputs' (reads the .Out file, changes nothing).")
put(rb, 2, X0, "Same if within", F_N, border=NOB).alignment = Alignment(horizontal="right", vertical="center")
put(rb, 2, X0 + 1, 0.001, F_IN, "0.0%", FILL_IN).alignment = Alignment(horizontal="center")
note(rb, f"{CL(X0 + 2)}2", "Input check before you set APPROVED = Y: DIFFERENT = pushing would change that value in the .Out file (see the two values in the list on the left).")
rb.row_dimensions[2].height = 20
rb.row_dimensions[3].height = 44
hdr(rb, 3, X0, "Well", 14)
hdr(rb, 3, X0 + 1, "Result", 16)
for j, (k_, lab, ap) in enumerate(CHK):
    hdr(rb, 3, X0 + 2 + j, lab, 12)
_tol = f"${CL(X0 + 1)}$2"
for n, w in enumerate(wells):
    r, typ = 4 + n, "GAS" if w in gas_wells else "WATER"
    wl = f"${CL(X0)}{r}"
    put(rb, r, X0, f"={wref('WELL', WROW[w])}", F_LINK)
    for j, (k_, lab, ap) in enumerate(CHK):
        crit = f'$A$4:$A$2000,{wl},$B$4:$B$2000,"{k_}"'
        xl = f"SUMIFS($E$4:$E$2000,{crit})"
        v = "–" if ap not in ("ALL", typ) else (
            f'=IF(COUNTIFS({crit})=0,"not read",IF(COUNTIFS({crit},$D$4:$D$2000,"GET FAILED")>0,"FAILED",'
            f'IF(COUNTIFS({crit},$F$4:$F$2000,"<>")=0,"no Excel value",'
            f'IF(ABS(SUMIFS($F$4:$F$2000,{crit}))<={_tol}*ABS({xl})+0.000000001,"same","DIFFERENT"))))')
        c = put(rb, r, X0 + 2 + j, v, F_N if v == "–" else F_CALC)
        c.alignment = Alignment(horizontal="center")
    rg = f"{CL(X0 + 2)}{r}:{CL(X0 + len(CHK))}{r}"     # PI is left out: it is expected to change
    cnt_ = lambda t: f'COUNTIF({rg},"{t}")'
    put(rb, r, X0 + 1, f'=IF({cnt_("same")}+{cnt_("DIFFERENT")}+{cnt_("FAILED")}+{cnt_("no Excel value")}=0,"NOT READ",'
                       f'IF({cnt_("DIFFERENT")}>0,{cnt_("DIFFERENT")}&" DIFFERENT",'
                       f'IF({cnt_("FAILED")}+{cnt_("no Excel value")}+{cnt_("not read")}>0,"INCOMPLETE","ALL SAME")))', F_B).alignment = Alignment(horizontal="center")
_m = f"{CL(X0 + 2)}4:{CL(X0 + 1 + len(CHK))}{3 + len(wells)}"
for v_, st_ in (("same", GOOD), ("DIFFERENT", SERIOUS), ("FAILED", BAD), ("no Excel value", WARN), ("not read", NEUTRAL)):
    chip(rb, _m, v_, st_)
_rc = CL(X0 + 1)
chip(rb, f"{_rc}4:{_rc}{3 + len(wells)}", "ALL SAME", GOOD)
chip(rb, f"{_rc}4:{_rc}{3 + len(wells)}", "INCOMPLETE", WARN)
chip(rb, f"{_rc}4:{_rc}{3 + len(wells)}", "NOT READ", NEUTRAL)
chip_if(rb, f"{_rc}4:{_rc}{3 + len(wells)}", f'RIGHT({_rc}4,9)="DIFFERENT"', SERIOUS)

# ================================================================ Log
lg = wb.create_sheet("Log")
band(lg, "Log  ·  OpenServer calls made by the macros", 6)
for j, (h, w) in enumerate([("Time", 18), ("Well", 9), ("Action", 14), ("Tag / command", 60), ("Value", 16), ("Status", 50)], 1):
    hdr(lg, 3, j, h, w)

rb.freeze_panes = "A4"
chip_if(rb, "F4:F5000", 'AND(ISNUMBER(F4),ABS(N(F4))>0.000001)', WARN)
finish(rb)
lg.freeze_panes = "A4"
for f_, st_ in (('F4="OK"', (None, "146C2E")), ('LEFT(F4,5)="WARN:"', WARN), ('F4<>""', BAD)):
    lg.conditional_formatting.add("F4:F60000", FormulaRule(formula=[f_], stopIfTrue=True, fill=fill(st_[0]) if st_[0] else None,
                                                           font=Font(name=FONT, color=st_[1], bold=st_[0] is not None)))
finish(lg)
# analysis sheets directly after Calibration: summary, comparison, what-if, sensitivity, plot
for nm in ("Well_Summary", "Comparison", "What_If", "SRIT_Analysis", "SRIT_Trend", "Operating_Limits", "Stimulation", "Acid_Gas_EOS", "AG_SRIT", "Early_Warning", "Friction_Match", "Date_Check"):
    wb.move_sheet(nm, wb.sheetnames.index("Sensitivity") - wb.sheetnames.index(nm))
wb.move_sheet("SRIT_Data", wb.sheetnames.index("Wells") + 1 - wb.sheetnames.index("SRIT_Data"))
wb.move_sheet("AG_SRIT_Data", wb.sheetnames.index("SRIT_Data") + 1 - wb.sheetnames.index("AG_SRIT_Data"))
wb.move_sheet("AG_Calc", len(wb.sheetnames) - 1 - wb.sheetnames.index("AG_Calc"))

# ---------------------------------------------------------------- last pass over every sheet
# Excel ignores an indent without an explicit side, puts text at the bottom of tall rows, and cuts a wrapped header whose row is too low.
_AR = [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278] + [556] * 10 + [278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722,
       778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584]


def text_px(s_, font):
    """Width of a text in Arial, pixels (bold: 7 % wider)."""
    return sum(_AR[ord(x) - 32] if 32 <= ord(x) < 127 else 600 for x in s_) / 1000 * (font.sz or 10) * 96 / 72 * (1.07 if font.b else 1)


def lines_needed(s_, font, px):
    n_, cur, sp = 1, 0, text_px(" ", font)
    for wd in s_.split(" "):
        w_ = text_px(wd, font)
        if cur and cur + sp + w_ > px - 7:
            n_, cur = n_ + 1, w_
        else:
            cur += (sp if cur else 0) + w_
    return n_


# labels that begin with a gas well's name follow the name on Wells, so the wells can be renamed there
for ws in (ge, gs, gc):
    for row in ws.iter_rows():
        for c in row:
            w = next((w for w in gas_wells if isinstance(c.value, str) and (c.value == w or c.value.startswith((w + " ", w + ":", w + ",")))), None)
            if w:
                rest = c.value[len(w):].replace('"', '""')
                c.value = f"=Wells!$B${WROW[w]}" + (f'&"{rest}"' if rest else "")

for ws in wb.worksheets:
    al_cache, need = {}, {}
    span = {(m.min_row, m.min_col): m.max_col for m in ws.merged_cells.ranges if m.min_row == m.max_row}
    px_ = lambda c_: int((ws.column_dimensions[CL(c_)].width or 8.43) * 7 + 5)
    for row in ws.iter_rows():
        for c in row:
            if c.value is None:
                continue
            a = c.alignment
            key = (a.horizontal, a.vertical, a.indent, a.wrap_text)
            if key not in al_cache:
                al_cache[key] = Alignment(horizontal=a.horizontal or ("left" if a.indent else None), vertical=a.vertical or "center", indent=a.indent, wrap_text=a.wrap_text)
            c.alignment = al_cache[key]
            if a.wrap_text:
                v = c.value.text if isinstance(c.value, ArrayFormula) else str(c.value)
                if v.startswith("="):
                    v = "0000".join(re.findall(r'"([^"]*)"', v)) or "0000"
                w_ = sum(px_(i) for i in range(c.column, span.get((c.row, c.column), c.column) + 1))
                need[c.row] = max(need.get(c.row, 0), lines_needed(v, c.font, w_) * (c.font.sz or 10) * 1.22 + 5)
    for r, h_ in need.items():
        if h_ > (ws.row_dimensions[r].height or 15):
            ws.row_dimensions[r].height = round(h_)
wb.calculation.fullCalcOnLoad = True
# Drop-down lists refuse other entries (pasted cells are not checked by Excel)
for _ws in wb.worksheets:
    for _dv in _ws.data_validations.dataValidation:
        if _dv.type == "list":
            _dv.showErrorMessage = True
            _dv.errorTitle, _dv.error = "Not in the list", "Choose a value from the drop-down list."
wb.save(OUT)
print("saved", OUT, "wells", len(wells), "days", NDAY, "blocks", BLOCK)

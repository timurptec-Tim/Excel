# RLIC injector well model: Excel ↔ PROSPER (OpenServer), V2

V2 is the corrected standalone baseline. It fixes the audit findings in the workbook and the VBA, before any HTML integration. See [What changed in V2](#what-changed-in-v2).

| File | What it is |
|---|---|
| `RLIC_Prosper_Well_Model.xlsx` | Well model workbook. It holds the inputs, status data and QC, the native injector model, calibration, the sensitivity sheet, the plots and the PROSPER tag map. |
| `vba/RLIC_Prosper_Link.bas` | VBA module. It pushes inputs to PROSPER, pulls them back, runs the calculation, calibrates PI, runs the WHP sensitivity, imports status data and extends the date range. |
| `tools/build_workbook.py` | Regenerates the workbook from a status file: `python tools/build_workbook.py data/RLIC_status_3y.xlsx RLIC_Prosper_Well_Model.xlsx` |
| `tools/add_cached_values.py` | Run after the build: `python tools/add_cached_values.py RLIC_Prosper_Well_Model.xlsx`. LibreOffice (headless) calculates a copy of the workbook, and the results are stored in the formula cells. Protected View and file previews then show numbers, and Excel still recalculates on open. |
| `data/RLIC_status_3y.xlsx` | Source status data. It is DUMMY synthetic data for 15 wells (13 water injectors and 2 acid-gas injectors), covering 15-Oct-2023 to 14-Oct-2026. |
| `tests/` | Macro test harness. It runs the real VBA in LibreOffice (VBA compatibility mode) against a mock OpenServer object: `python3 tests/run_harness.py RLIC_Prosper_Well_Model.xlsx vba/RLIC_Prosper_Link.bas /tmp/rlic_test` |

## Set-up (Windows, Excel desktop, PROSPER with an OpenServer licence)
1. Open the workbook and save it as `.xlsm`.
2. Import the macros: Alt+F11, then File > Import File, and choose `vba/RLIC_Prosper_Link.bas`.
3. Add the buttons: Alt+F8, then run `InstallButtons`. The buttons appear on the **Control** sheet.
4. Point the workbook at your PROSPER files on **Control**:
   - C5 is the folder with one `.Out` file per well. File names are on **Wells**.
   - C6 is an optional template for water injectors. C25 is an optional template for gas injectors.
   - C26 is the backup folder. If it is blank, the macros use `<C5>\Backup`.
5. Confirm the tags on **Prosper_Map**. Paste your own strings into **column G** (OpenServer tag), in the rows keyed **IWHP**, **WHT**, **RATE**, **BHP** and **PI**. Never type in column F: it holds the Excel field keys. To see any field's OpenServer string, Ctrl + right-click that field in PROSPER.
6. Set the well files' IPR model to **PI Entry**, so the PI tag drives injectivity.
7. Replace the yellow placeholders on **Wells** with real data, then set **APPROVED = Y** for that well.
8. Start PROSPER, then run the buttons in this order: Push inputs, Run at test IWHP, Calibrate PI. Or use **Push + calibrate** to do it in one pass.

## Protection rules
- **Wells!APPROVED** is N by default. Only APPROVED wells are pushed to PROSPER or saved. A well with APPROVED = N runs on the inputs already in its `.Out` file, and its status ends with `[inputs as found in the .Out file (Wells!APPROVED = N)]`.
- **Control!C10** (save) is N by default. With C10 = Y, a `.Out` file is saved only when all of these hold:
  - the well is APPROVED;
  - every required input was pushed (and, after calibration, every required result was read);
  - a timestamped copy of `<well>.*` was made in the backup folder first. If the copy fails, the save is cancelled.

  The copy is recorded in Prosper_Results!LAST_BACKUP.
- **Prosper_Map column J (Required)**:
  - Required = Y (the default): if the row is blank, has no usable tag or fails, that well stops. Nothing is calculated, calibrated or saved.
  - Required = N: the failure is only a warning. The PI push row and the PULL rows are N.
- **Control!C21 = Y**: every time a macro opens a `.Out` file, it re-pushes the Excel inputs of APPROVED wells first.
- **PI status (Calibration!PI_STATE)**:
  - Each converged calibration stores the PI, the time and an input signature in Prosper_Results (CAL_PI, CAL_TIME, CAL_SIG). The signature covers Pres, temperatures, depths, tubing, fluid, calibration window and test point.
  - PI_STATE reads **CURRENT** while the inputs still match. Then Calibration!PI_PUSH is the calibrated PI.
  - PI_STATE reads **OUTDATED** after any of those inputs changes, and **NOT CALIBRATED** before the first calibration. In both cases PI_PUSH falls back to the native calibrated II.
- **Failed calibration**: the PI that was in PROSPER memory before calibration is set back. The status says whether that worked. The file is never saved on this path. If the current PI can't be read, calibration does not start.

## Data flow
- **Daily_Monitor:** gets Rate and IWHP per day and flags each day as MISSING, SHUT-IN, RATE OUTLIER, WHP OUTLIER or OK. The rate-outlier test is skipped when a well's median rate is 0.
- **Calibration:** averages the OK days in each well's window into a test point (q, IWHP). The native model then gives Pwf and a calibrated II.
- **PROSPER:** the macro pushes the PUSH tags and sets the RUN tags (test IWHP and temperature). It then runs the System calc and reads the RESULT tags (rate and BHP).
- **Calibrate PI:** a secant search on the PI tag until the PROSPER rate matches the test rate within the Control tolerance. Each step is limited to between ×0.1 and ×10, and the best point is kept.
- **Prosper_Results** also records:
  - the PI found in the `.Out` file when it was opened (PI_FILE);
  - when the rate and BHP results were produced (RESULT_TIME). A Push clears the old results, because the model changed. A Pull leaves them alone.
- **WHP sensitivity:** runs PROSPER at the IWHP cases on Sensitivity!J2:N2.
  - It stops if the other run conditions, such as the temperature, can't be set.
  - It records the well and the IWHP values it used. When the selected well or the IWHP cases change afterwards, the sheet shows **STALE** and leaves Rate diff blank.
- **Import status data:** reads a status workbook with the same layout as `RLIC_status_3y`. It overwrites only the dates present in the file, so other history is kept.
  - A number stored as text is read as a number.
  - For a date that appears twice in the file, a value beats a blank. Between two different values, the later row wins and the conflict is logged.
  - Newer dates extend Daily_Monitor and Plot first, but never past today. Rows are inserted inside the existing ranges, so every formula and chart range grows with them.
  - Future dates, dates before the first day and unknown wells are logged.
- **Extend date range to today:** adds empty days up to today.
- **Log:** every OpenServer call and its status, marked OK, WARN or error. The sheet trims itself to the newest 20,000 entries once it passes 50,000.
- **Plot:** shows actual rate against the model rate at the measured IWHP, the injectivity ratio and a Hall plot. Use it to spot loss of injectivity.

## What changed in V2
| Audit item | Fix |
|---|---|
| BUG-01 | A save happens only if every required input was pushed. |
| BUG-02 | A failed required input stops Run, Calibrate, Push + calibrate and Sensitivity for that well. |
| BUG-03 | Separate water and gas templates. Gas wells never get the water template, and gas wells are skipped when both templates point to the same file. |
| BUG-04 | APPROVED flag (default N), save default N, a backup before every save. |
| BUG-05 | README text corrected: OpenServer strings go in column G. |
| BUG-06 | Calibration needs a readable current PI. The restore is verified and reported truthfully. PI_FILE records the PI in the file. |
| BUG-07 | "PI converged" and "results read" are reported separately. Incomplete results are not saved. |
| BUG-08 | CAL_PI, CAL_TIME and CAL_SIG are stored, and PI_STATE shows CURRENT, OUTDATED or NOT CALIBRATED. An outdated PI is no longer pushed. |
| BUG-09 | Sensitivity stops if the temperature or other run conditions can't be set. |
| BUG-10 | A blank duplicate no longer erases a valid value. Conflicts keep the later row and are logged. |
| BUG-11 | Numbers stored as text are imported. Unreadable text is counted and logged. |
| BUG-12 | Daily_Monitor and Plot extend automatically on import, and there is an "Extend date range to today" button. Plot formulas are row-relative. |
| BUG-14 | No #DIV/0! when a well's median rate is 0. |
| BUG-15 | No #DIV/0! when the friction multiplier is 0 (linear injectivity is used instead). |
| BUG-16 | No #VALUE! in daily Pwf or Hall when the calibration window has no data. |
| BUG-17 | Sensitivity PROSPER points are tied to their well and IWHP cases, with a STALE flag. |
| BUG-18 | A crossing exactly at the last grid rate (16,000 bbl/d) is no longer labelled "> grid". |
| BUG-19 | A Push clears the old results, and RESULT_TIME is kept separate from the action time. |
| BUG-20 | Not changed. The fixed friction coefficient used for the daily rate (k = dPf/q² at the test rate) is within **0.75 %** of the full Swamee-Jain calculation for all 13 water injectors at IWHP 300–700 psig, and exact at the test point. |
| BUG-13 | **Open.** Aligning daily QC with the RLIC dashboard rules (choke, active-day, pressure-validity) needs the dashboard's exact rules. |

## Limits
- All completion, reservoir and fluid inputs are **assumed placeholders** (yellow cells). Replace them with real well data before setting APPROVED = Y.
- The OpenServer tags shipped in Prosper_Map follow common PROSPER conventions. They have **not been tested against a PROSPER installation**, so check each one. Confirm in particular:
  - the system-calculation command;
  - the result tags and their BHP reference depth;
  - the deviation and equipment row indexes;
  - psig against psia;
  - the sign convention for injection rate.
- The VBA has not been run in Excel or against a real PROSPER. It was run in LibreOffice (VBA compatibility mode) against a mock OpenServer object that simulates a water injector. `tests/test_macros.py` covers the V1 behaviour and one regression test per audit finding. Excel-only features, such as the macro buttons and the file dialog, were not exercised.
- The backup copies `<well>.*` from the model folder. If your PROSPER version keeps a model in files with other names, back those up yourself.
- The native model covers water injectors only. The AGI wells (XX-3 and XX-4) get QC here and go through PROSPER for modelling. Their rate unit is assumed to be MMscf/d.
- On the Plot sheet, days that are not OK return `NA()` on purpose, so the charts leave gaps.

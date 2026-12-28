# RLIC injector well model: Excel ↔ PROSPER (OpenServer), V7

V3 is the corrected standalone baseline, built before any HTML integration. V2 fixed the first audit (BUG-01 to BUG-20). V3 fixes the second audit (V2-01 to V2-09), which includes the RLIC choke-based day rules. See [What changed in V3](#what-changed-in-v3) and [What changed in V2](#what-changed-in-v2).

| File | What it is |
|---|---|
| `RLIC_Prosper_Well_Model.xlsx` | Well model workbook. It holds the inputs, status data and QC, the native injector model, calibration, the sensitivity sheet, the plots and the PROSPER tag map. |
| `vba/RLIC_Prosper_Link.bas` | VBA module. It pushes inputs to PROSPER, pulls them back, runs the calculation, calibrates PI, runs the WHP sensitivity, imports status data and extends the date range. |
| `tools/build_workbook.py` | Regenerates the workbook from a status file: `python tools/build_workbook.py data/RLIC_status_3y.xlsx RLIC_Prosper_Well_Model.xlsx` |
| `tools/add_cached_values.py` | Run after the build: `python tools/add_cached_values.py RLIC_Prosper_Well_Model.xlsx`. LibreOffice (headless) calculates a copy of the workbook, and the results are stored in the formula cells. Protected View and file previews then show numbers, and Excel still recalculates on open. |
| `data/RLIC_status_3y.xlsx` | Source status data. It is DUMMY synthetic data for 15 wells (13 water injectors and 2 acid-gas injectors), covering 15-Oct-2023 to 14-Oct-2026. |
| `tests/` | `python3 tests/run_all.py RLIC_Prosper_Well_Model.xlsx vba/RLIC_Prosper_Link.bas /tmp/rlic_test` runs the real VBA in LibreOffice (VBA compatibility mode) against a mock OpenServer object, in independent parts at the same time. `python3 tests/check_tables.py RLIC_Prosper_Well_Model.xlsx` recalculates Well_Summary, Comparison, What_If and the measured and native side of Date_Check in plain Python and compares every number. `python3 tests/check_srit.py RLIC_Prosper_Well_Model.xlsx /tmp/srit10.xlsx` does the same for the SRIT sheets on a generated ten-year campaign, and `python3 tests/check_limits.py RLIC_Prosper_Well_Model.xlsx /tmp/limits.xlsx` for Operating_Limits and Stimulation with every kind of limit in play. `python3 tests/check_watch.py RLIC_Prosper_Well_Model.xlsx /tmp/watch.xlsx` puts known losses and known tubing friction into a copy and checks Early_Warning and Friction_Match. `python3 tests/check_vba.py vba/RLIC_Prosper_Link.bas` checks the module for undeclared variables. |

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

## Workbook design
Every sheet uses the same look. It is built by `tools/build_workbook.py` and changes no cell, row or key that the macros read.
- **Title band:** each sheet opens with a navy band and a one-line note. Tabs are coloured by role: blue = inputs (Control, Wells, SRIT_Data, Prosper_Map), teal = data and model (Daily_Monitor, Calibration), violet = analysis (Well_Summary, Comparison, What_If, SRIT_Analysis, SRIT_Trend, Operating_Limits, Stimulation, Early_Warning, Friction_Match, Date_Check, Sensitivity, Plot), slate = macro outputs (Prosper_Results, Calibration_History, Prosper_Readback, Log).
- **Tables:** light headers with a navy rule, hairline rows, banded rows on the long sheets and no gridlines. Field-key rows are small grey monospace text.
- **Colour meaning is unchanged:**
  - blue text in a light field = input;
  - yellow = ASSUMED value;
  - dark text = formula;
  - green = link from another sheet.
- **Status chips:** green = OK, amber = outlier, warning or outdated, orange = check, red = error, stopped or rejected, grey = not active. They are drawn by conditional formatting on Day status, Pressure, QC, PI_STATE, the Prosper_Results status and model check, the sensitivity run status, the last macro status, the Log and the APPROVED flags. The cell text always names the status.
- **Control:** the settings are grouped (files, commands, safety, calibration, QC, run, day rules), with a status box for the last macro. `InstallButtons` draws rounded action buttons from F4, colour-coded by group: navy = workflow steps 1–5, teal = one-pass, violet = analysis, slate = data. It also removes the grey buttons of earlier versions.
- **README sheet:** a cover page with a colour legend and links to every sheet.
- **Charts:** a light frame, horizontal gridlines only, the legend underneath, and series colours from a colour-blind-checked palette.

## Summary and comparison tables
All are live formulas on the other sheets. They follow the date range when an import extends it, and the macros don't read them.

| Sheet | Table | How it is calculated |
|---|---|---|
| Well_Summary | One row per well, totals by system | Test point from Calibration. Day counts over the whole history. Uptime = ACTIVE days / days with a rate reading. |
| Comparison | 1. Period A against period B | OK-day averages between the dates in B5:C6. II = rate / (Pwf − Pres). The rate change is split in two: the change period A's II would give at period B's IWHP, and the rest, which is injectivity. LOSS or GAIN when II moves more than B8 (5 %, assumed). |
| Comparison | 2. Year by year | 12-month periods from the first day of data, four years. |
| Comparison | 3. Native model against measured rate | Error = actual / model − 1 on all OK days, compared with simply assuming the test rate every day. |
| What_If | 1. Rate of every water injector at each IWHP | IWHP cases from Sensitivity!J2:N2. The friction factor is updated at each rate. Orange = above the highest allowed IWHP of Operating_Limits. While the fracture gradient is missing, only the maximum IWHP counts. |
| What_If | 2–3. Effect of a wrong input on II | Each input is moved down and up by the test size in the yellow cells (assumed). `impossible` = with that input the well could not have taken the measured rate. |
| Prosper_Readback | Input check, from column I | After `Pull inputs`: `same`, `DIFFERENT`, `FAILED` or `not read` for all 13 inputs of each well. Run it before setting APPROVED = Y. |

- Comparison uses one reservoir pressure (Wells!PRES) for all dates, so a real change of reservoir pressure shows up as a change of II.
- The synthetic data has no relation between daily rate and IWHP. On it, the native model does worse than a constant rate, and years and periods look the same. These tables only mean something with real data.
- With Control!C20 = Y, `Pull inputs` copies file values to Wells. The three geotherm rows (GEO_*) are compared but never copied, because they share columns with the injection temperature, survey depth and reservoir temperature.

## Step-rate tests (SRIT_Data, SRIT_Analysis, SRIT_Trend)
One test point can't separate injectivity from reservoir pressure. Several rates can: BHP = reservoir pressure + rate / II.

**Entering tests.** Paste the approved steps into **SRIT_Data**, columns A to J, one row per step. Same well and same date = one test. Row order doesn't matter. There is room for 2,400 steps and 400 tests (13 wells × 2 tests a year × 15 years). Clear the ten EXAMPLE rows first. A downhole gauge pressure is optional: when given, it replaces the calculated BHP. Column J is the depth (TVD) of the gauge; leave it empty when the reading is already at mid-perf depth. `Use step? = N` leaves a step out. `CHECK ROW` marks a row that can't be used.

**SRIT_Analysis**, for every test:
- II and reservoir pressure, each with its 95 % uncertainty. GOOD = reservoir pressure is known within ±50 psi (B6), otherwise WEAK. Fewer than three steps give no result.
- Fracture opening: from the fourth step on, a BHP more than 25 psi (B5) below the line through the lower steps marks that step and all higher ones as `above fracture`, and they are left out of the line. With a 5 psi gauge error, this gave about 1 % false alarms and found 97 % of the openings in a simulation. An opening within the first three steps can't be seen.
- By well: the latest test against the test before and against today's model, and what to do with Wells!PRES. Nothing is changed for you. Results from EXAMPLE rows never give advice.

**SRIT_Trend**, for up to 30 tests per well: II and reservoir pressure of every test against time, one chart per well, the change per year, whether the trend is clear (95 %), and between which two tests the largest drop happened.

**In PROSPER** (`SRIT in PROSPER`): runs every step at its own IWHP and temperature, first with today's model, then with the II and reservoir pressure of the test. The errors show which describes the well better. B8 = LATEST or ALL tests. Both values are then put back in PROSPER memory and read back. Nothing is saved.

What to keep in mind:
- The straight line holds only for stabilised steps of about equal length.
- The calculated BHP uses today's tubing and fluid on Wells for all dates. If a well was recompleted, use gauge BHP for the older tests.

## Operating limits (Operating_Limits)
The highest rate and IWHP each well may use. The maximum IWHP is filled in as given by RLIC: **600 psig for water injectors (C6)** and **1,600 psig for the CO2 wells XX-3 and XX-4 (C9)**. A value per well overrides it. **Still to type: the fracture gradient** (C5 for water injectors, per well for the CO2 wells). It is never assumed: until it is known, a well shows LIMITS MISSING and gets no allowed rate. Meanwhile the sheet says from which gradient up 600 psig is safe.

- Fracture pressure = gradient × mid-perf TVD, read as absolute pressure (14.7 psi on the safe side if your gradient is based on gauge pressure). Allowed BHP = fracture pressure − margin (C7, 100 psi, assumed).
- If a real step-rate test saw a fracture open below that pressure, the highest BHP that still held in the latest such test is used instead (`SRIT yyyy`). EXAMPLE tests are ignored.
- Velocity limit = C / √density (API RP 14E, C in C8, 100, assumed). A maximum rate per well is optional.
- The allowed rate is the lowest of these, at today's II and reservoir pressure. `Limited by` names the one that governs.
- History counts every day with injection above a limit, outlier days included, because pressure spikes are exactly what QC removes elsewhere. It applies today's limits to all dates.
- Acid-gas wells: the native model does not apply, so they show RUN PROSPER until the macro has run.

## Stimulation ranking (Stimulation)
Ranks the water injectors by what a job adds **within those limits**, on top of what raising IWHP adds without a job.

- Evidence, in this order: your own value (II after / II today); a clear II loss between step-rate tests; skin calculated from k and h on Wells.
- **CANDIDATE** = your own value or a measured loss. **POSSIBLE** = skin only, always ranked after them: confirm it with a fall-off test. NO GAIN = less than C6 (500 bbl/d, assumed), usually because velocity or a maximum rate governs.
- SRIT loss: latest test against the highest II of the well, or the second highest when there are more than five tests. A loss is clear when it is larger than the 95 % uncertainty of both tests together. In a simulation with 20 tests and 5 psi gauge error, the highest test wrongly flagged 6.5 % of healthy wells and the second highest 3.3 %. The job is assumed to bring that II back.
- The ratio is applied to today's calibrated II, so a different reservoir pressure on Wells and in the test does not distort it.
- Not included: cost, risk, how long the effect lasts, interference between wells, and water supply.

**In PROSPER** (`Limits in PROSPER`): for each well with RUN = Y and both limits typed, the macro searches for the highest IWHP at which PROSPER respects the maximum IWHP, the allowed BHP and the rate limit, first with today's PI, then with the PI after the job. Only calculated points that respect every limit are written. The PI is put back and read back. Nothing is saved.

## Early warning (Early_Warning)
Finds a well that is losing injectivity before its rate shows it: when IWHP is raised to hold the rate, the rate says nothing.

- Each point is the median II of 30 days. The latest point is compared with the 12 points that ended three points earlier.
- **WATCH** = the latest point is lower by more than 5 % (assumed) or by more than the well's own scatter allows (99 %), whichever is larger. **ALARM** = the point before was too. **DECLINING** = a clear trend of at least 5 % a year over the last 15 points. **II UP** = the same limit on the other side: a job, an open fracture or a meter fault.
- It uses every day with a VALID pressure, not only `QC = OK`. The daily QC drops days whose rate is more than 25 % from the median, so a well that lost 40 % kept 2 OK days out of 59 in the test: a warning built on OK days would have gone silent.
- `Months until the limit` = at this trend, with today's rate held, against the limits typed on Operating_Limits. It is empty after a sudden loss.
- A rising reservoir pressure looks like a loss. Type its yearly change in column C, or enter at least four real step-rate tests: a clear trend is then used by itself.
- C5 can be set to an older date to see what the sheet would have said then.
- In a simulation with 1.8 to 2.8 % scatter between points, 13 healthy wells gave 0.4 to 1.4 false WATCH a year and about 0.1 false ALARM or fewer. A sudden loss of 10 % was seen at the first point in 71 to 98 % of cases, one of 15 % in at least 98 %. A loss of 5 % is often missed.

## Tubing friction match (Friction_Match)
Compares the calculated tubing friction with downhole gauges on SRIT_Data. IWHP + head − gauge = an offset + friction. Friction grows with the rate; head, gauge depth and gauge zero do not, so at least three rates on one date separate them. Every test has its own offset.

- **CHANGE** = the friction differs clearly (95 %) from the calculated one: the sheet gives the roughness that fits, and the tubing ID that would fit if the cause is scale. **AGREES**, **WEAK** (not known within ± 0.25, assumed), **CHECK DATA** (less friction than in a smooth pipe), **TOO FEW POINTS**, **NO GAUGE DATA**.
- Roughness is the value to change because the same input feeds both models: Wells!TBG_ROUGH is pushed to PROSPER. The friction multiplier is not.
- A head difference of more than 15 psi (assumed) is reported separately. It points at gauge depth, TVD, salinity or gauge zero.
- Friction of each test against time: scale shows as a rise from test to test. `Use tests since` leaves out tests from before a workover.
- Expected precision with a 3 psi gauge error and five rates up to 9,000 bbl/d: ± 0.20 with one test, ± 0.11 with two.
- Nothing on Wells is changed for you, and EXAMPLE rows are ignored.

**In PROSPER** (`Friction in PROSPER`): reads PROSPER's BHP at the measured rate, IWHP and temperature of each gauge step, with the roughness now and with the roughness that fits. The friction of each is shown against the measured one: 1.00 = agrees, orange = more than 10 % off. PI, reservoir pressure and roughness are put back and read back. Nothing is saved.

## PROSPER at other dates (Date_Check)
At its own test point, a calibrated PROSPER model matches by design. This sheet tests it elsewhere. Set up to six date windows (from and to; use the same day twice for a one-day test such as an SRIT) and run `PROSPER at other dates`.
- For every well with RUN = Y, the macro holds the calibrated PI fixed, sets the measured IWHP of each window and reads rate and BHP. It never saves.
- The sheet compares PROSPER, the native model and the measured rate. A window that overlaps the well's calibration window is run but not counted.
- **MATCH** = both models are within the limit (5 %, assumed). **WELL CHANGED?** = the two models agree with each other but not with the measurement, so injectivity or reservoir pressure was probably different then. **CHECK PROSPER** or **CHECK NATIVE** = only that model is off. **BOTH OFF** = the models disagree with each other and with the measurement.
- By well: **HOLDS**, `n OF m OFF`, **STALE** (the inputs, PI, `.Out` file or windows changed since the run), **FAILED** or **NOT RUN**. "Calibrated PI used?" says NO when the well has no valid calibration.
- "IWHP range tested" matters: windows at almost the same IWHP test the model over time, not over pressure.

## Calibration history (Calibration_History)
`Calibrate PI` and `Push + calibrate` add one row for every calibration they start, including those that did not converge or were not accepted. The macros never change or delete a row. Each row holds the PI, the test point, the PROSPER results, the input source and whether the file was saved.
- **Model inputs changed since the previous accepted calibration** lists old and new values, for example `Reservoir pressure 1900 -> 1950`. `none` means a PI change comes from the well or its test point.
- When both calibrations used the `.Out` file's own inputs, only the file is compared.
- The top table gives the latest and first accepted PI of each well. The chart shows the well selected on Control!C18.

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
- **Results must be numbers**: a RESULT tag that returns text, such as "No Solution", or an empty value is not accepted. A required one makes the run "Calculation done but required results could not be read".
- **Accepted calibration**: a calibration is accepted only when it converged **and** every required result was read as a number. Only then are CAL_PI, CAL_TIME, CAL_SIG and CAL_MODEL written. A converged PI with missing or non-numeric results is reported as "PI converged at … (trial) … NOT accepted". Nothing is recorded or saved, and PROSPER memory is reset.
- **PI status (Calibration!PI_STATE)**:
  - **CURRENT** requires both of these:
    - Calibration!CAL_SIG_NOW still equals the signature stored at calibration. The signature covers Pres, temperatures, depths, tubing, fluid, calibration window, test point, the **.Out file name** and the **input source**. The source is `SRC=EXCEL` when APPROVED Excel inputs were pushed, and `SRC=FILE` when the .Out inputs were used (APPROVED = N or Control!C21 = N).
    - Prosper_Results!CAL_CHECK = OK. At the start of every macro, CAL_MODEL is compared with the current model: the .Out path, its file time and the Prosper_Map fingerprint. A file changed outside these macros, a renamed or missing file, or changed tags give `INVALID: why`. Saves made by these macros refresh the file time, so they don't invalidate the calibration.
  - When CURRENT, Calibration!PI_PUSH is the calibrated PI.
  - **OUTDATED** or **NOT CALIBRATED**: PI_PUSH falls back to the native calibrated II.
  - A calibration made on the .Out inputs therefore can't become the pushed PI once the well is approved.
  - Native-only inputs (viscosity, friction multiplier, permeability and the like) are left out of the signature on purpose, because they don't change the PROSPER PI.
- **Failed or not-accepted calibration**: the PI that was in PROSPER memory just before calibration (after any push) is set back and **read back**. The status says whether that worked, and which PI the untouched .Out file still holds (PI_FILE). The file is never saved on this path. If the current PI can't be read, calibration does not start.

## Data flow
- **Daily_Monitor:** gets Rate, IWHP and Choke (%) per day and applies the RLIC day rules. Thresholds are on Control: C27 = 5 % choke and C28 = 250 psig.

  | Rate | Choke | IWHP | Day status | Pressure |
  |---|---|---|---|---|
  | > 0 | > 5 % | > 0 | ACTIVE | VALID (then statistical QC) |
  | > 0 | > 5 % | ≤ 0 | ACTIVE | REJECTED |
  | > 0 | > 5 % | missing | ACTIVE | MISSING *(assumption)* |
  | > 0 | ≤ 5 % or missing | ≤ 250 or missing | INACTIVE (CHOKE) | – |
  | > 0 | ≤ 5 % or missing | > 250 | CHECK CHOKE *(assumption: excluded until the choke is checked)* | – |
  | ≤ 0 | any | any | SHUT-IN | – |
  | missing | – | – | MISSING RATE, or NO DATA when rate, IWHP and choke are all blank | – |

  **QC** is the final flag:
  - on a day that isn't ACTIVE, the day status;
  - PRESSURE REJECTED or PRESSURE MISSING;
  - RATE OUTLIER, when |rate/median − 1| exceeds the tolerance (skipped when the median is 0);
  - WHP OUTLIER;
  - otherwise OK.

  Calibration eligibility = QC OK. PROSPER simulation eligibility = ACTIVE and Pressure VALID. The acid-gas wells use the same rules *(assumption)*.
- **Calibration:** averages the OK days in each well's window into a test point (q, IWHP). The native model then gives Pwf and a calibrated II.
- **PROSPER:** the macro pushes the PUSH tags and sets the RUN tags (test IWHP and temperature). It then runs the System calc and reads the RESULT tags (rate and BHP).
- **Calibrate PI:** a secant search on the PI tag until the PROSPER rate matches the test rate within the Control tolerance. Each step is limited to between ×0.1 and ×10, and the best point is kept.
- **Prosper_Results** also records:
  - the PI found in the `.Out` file when it was opened (PI_FILE);
  - when the rate and BHP results were produced (RESULT_TIME). A Push clears the old results, because the model changed. A Pull leaves them alone.
- **WHP sensitivity:** runs PROSPER at the IWHP cases on Sensitivity!J2:N2.
  - It stops if the other run conditions, such as the temperature, can't be set.
  - Sensitivity!I39 shows the run status: **NOT RUN**, **COMPLETE (5/5)**, **PARTIAL (n/5)**, **FAILED (0/5)** or **STALE**.
  - The macro records the well, the IWHP values it used and a model signature (K39). The signature is CAL_SIG_NOW plus the pushed PI and PI_STATE.
  - Any later change gives STALE and leaves Rate diff blank: a different well, different IWHP cases, inputs, the .Out file name, the input source, the PI or the PI state.
- **Import status data:** reads a status workbook with the same layout as `RLIC_status_3y`. It overwrites only the dates present in the file, so other history is kept.
  - A number stored as text is read as a number.
  - For a well and date repeated **anywhere in the file** (same block, another block or another sheet), a value beats a blank. Between two different values, the later row wins and the conflict is logged.
  - Choke (the 5th block column, headed "Choke") is imported when present. A block without it leaves the choke untouched.
  - Newer dates extend Daily_Monitor and Plot first, but never past today. Rows are inserted inside the existing ranges, so every formula and chart range grows with them.
  - Future dates, dates before the first day and unknown wells are logged.
- **Extend date range to today:** adds empty days up to today.
- **Log:** every OpenServer call and its status, marked OK, WARN or error. The sheet trims itself to the newest 20,000 entries once it passes 50,000.
- **Plot:** shows actual rate against the model rate at the measured IWHP, the injectivity ratio and a Hall plot. Use it to spot loss of injectivity.

## What changed in V7
| Item | Change |
|---|---|
| Early_Warning | New sheet: 30-day injectivity of every water injector against its own history. |
| Friction_Match, `RunFriction` | New sheet, macro and button `Friction in PROSPER`. |
| SRIT_Data | New input column J, gauge depth. The calculated columns moved one to the right. |
| Operating_Limits | Maximum IWHP filled in: 600 psig water, 1,600 psig CO2 wells (new cell C9). New: the fracture gradient from which that pressure is safe. |
| What_If | Uses the maximum IWHP while the fracture gradient is missing. |
| Stored values | **Fixed:** a date cell holding 0 was stored as the text `00:00:00`. Only Protected View and previews were affected; Excel recalculates on open. |

## What changed in V6
| Item | Change |
|---|---|
| Operating_Limits, Stimulation | New sheets: allowed rate and IWHP per well, days above the limits, and wells ranked by what a job adds within them. |
| `RunLimits` | New macro and button `Limits in PROSPER`. |
| What_If | New column with the highest allowed IWHP. Cases above it turn orange. |

## What changed in V5
| Item | Change |
|---|---|
| SRIT_Data, SRIT_Analysis, SRIT_Trend | New sheets for step-rate tests: II and reservoir pressure per test, fracture opening, ten-year trends. |
| `RunSRIT` | New macro and button `SRIT in PROSPER`. |

## What changed in V4
| Item | Change |
|---|---|
| Date_Check | New sheet and macro `RunOtherDates`. |
| Calibration_History | New sheet, filled by both calibration macros. |
| WHP sensitivity | **Fixed:** for a well whose calibration had not been saved (APPROVED = N or Control!C10 = N), the macro reopened the `.Out` file and ran with the old PI, while the sheet reported COMPLETE. It now sets the valid calibrated PI again before running. |

## What changed in V3
| Audit item | Fix |
|---|---|
| V2-01 | A calibration is recorded (CAL_*) only after every required result was read as a number. A converged PI with incomplete results is a trial: it is not recorded or saved, and PROSPER memory is reset. |
| V2-02 | The input source (EXCEL or FILE) is part of the signature, so a calibration made on the .Out inputs is OUTDATED once the well is APPROVED (or once Control!C21 changes). |
| V2-03 | RESULT values must be numbers. Text and empty results are rejected and logged, and a required one fails the run or calibration. |
| V2-04 | The PI reset is read back and compared. The message gives the pre-calibration PI and the PI still in the unsaved .Out file. Memory goes back to its pre-calibration state (after any push), so it stays consistent with the inputs in memory. |
| V2-05 | Model identity: the .Out file name is in the signature, and CAL_MODEL / CAL_CHECK record the file path, its file time and the Prosper_Map fingerprint. Each macro re-checks them at the start. |
| V2-06 | Duplicates are resolved per well across all blocks and sheets of the file. |
| V2-07 | The sensitivity signature includes inputs, the .Out file, the source, the pushed PI and PI_STATE. Any change gives STALE. |
| V2-08 | Sensitivity run status: NOT RUN, COMPLETE, PARTIAL, FAILED or STALE. |
| V2-09 / BUG-13 | Choke column and the RLIC day rules, with separate Day status, Pressure and QC columns. Thresholds are on Control!C27:C28. |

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
| BUG-13 | Done in V3 (V2-09): RLIC choke-based day rules, see [Data flow](#data-flow). |

## Limits
- All completion, reservoir and fluid inputs are **assumed placeholders** (yellow cells). Replace them with real well data before setting APPROVED = Y.
- The OpenServer tags shipped in Prosper_Map follow common PROSPER conventions. They have **not been tested against a PROSPER installation**, so check each one. Confirm in particular:
  - the system-calculation command;
  - the result tags and their BHP reference depth;
  - the deviation and equipment row indexes;
  - psig against psia;
  - the sign convention for injection rate.
- The VBA has not been run in Excel or against a real PROSPER. It was run in LibreOffice (VBA compatibility mode) against a mock OpenServer object that simulates a water injector. `tests/part*.py` covers the V1 behaviour and one regression test per finding of both audits. Excel-only features, such as the macro buttons and the file dialog, were not exercised.
- Assumptions in the day rules, to confirm against the dashboard:
  - CHECK CHOKE: rate > 0, choke ≤ 5 % or missing, IWHP > 250 psig. Excluded until the choke is checked.
  - An ACTIVE day with no IWHP is PRESSURE MISSING.
  - The acid-gas wells use the same rules.
  - The synthetic data has choke = 55 % on every day, so these rules don't change its results.
- External changes to a `.Out` file are detected from its file time (seconds). A copy that keeps the old file time is not detected.
- The backup copies `<well>.*` from the model folder. If your PROSPER version keeps a model in files with other names, back those up yourself.
- The native model covers water injectors only. The AGI wells (XX-3 and XX-4) get QC here and go through PROSPER for modelling. Their rate unit is assumed to be MMscf/d.
- On the Plot sheet, days that are not OK return `NA()` on purpose, so the charts leave gaps.

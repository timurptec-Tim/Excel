# RLIC injector well model: Excel ↔ PROSPER (OpenServer)

| File | What it is |
|---|---|
| `RLIC_Prosper_Well_Model.xlsx` | Well model workbook. It holds the inputs, status data and QC, the native injector model, calibration, the sensitivity sheet, the plots and the PROSPER tag map. |
| `vba/RLIC_Prosper_Link.bas` | VBA module. It pushes inputs to PROSPER, pulls them back, runs the calculation, calibrates PI, runs the WHP sensitivity and imports status data. |
| `tools/build_workbook.py` | Regenerates the workbook from a status file: `python tools/build_workbook.py data/RLIC_status_3y.xlsx RLIC_Prosper_Well_Model.xlsx` |
| `data/RLIC_status_3y.xlsx` | Source status data. It is DUMMY synthetic data for 15 wells (13 water injectors and 2 acid-gas injectors), covering 15-Oct-2023 to 14-Oct-2026. |

## Set-up (Windows, Excel desktop, PROSPER with an OpenServer licence)
1. Open the workbook and save it as `.xlsm`.
2. Import the macros: Alt+F11, then File > Import File, and choose `vba/RLIC_Prosper_Link.bas`.
3. Add the buttons: Alt+F8, then run `InstallButtons`. The buttons appear on the **Control** sheet.
4. Point the workbook at your PROSPER files on **Control**:
   - C5 is the folder with one `.Out` file per well. File names are on **Wells**.
   - C6 is an optional water-injector template file.
5. Confirm the tags on **Prosper_Map**. Paste your own strings into column G, in the rows keyed **IWHP**, **WHT**, **RATE** and **PI**. To see any field's OpenServer string, Ctrl + right-click that field in PROSPER.
6. Start PROSPER, then run the buttons in this order: Push inputs, Run at test IWHP, Calibrate PI.

## Data flow
- **Daily_Monitor:** gets Rate and IWHP per day and flags each day as MISSING, SHUT-IN, RATE OUTLIER, WHP OUTLIER or OK.
- **Calibration:** averages the OK days in each well's window into a test point (q, IWHP). The native model then gives Pwf and a calibrated II.
- **PROSPER:** the macro pushes the PUSH tags and sets the RUN tags (test IWHP and temperature). It then runs the System calc and reads the RESULT tags (rate and BHP).
- **Calibrate PI:** a secant search on the PI tag until the PROSPER rate matches the test rate within the Control tolerance. The result goes to **Prosper_Results**, and **Calibration** compares it with the native model.
- **Plot:** shows actual rate against the model rate at the measured IWHP, the injectivity ratio and a Hall plot. Use it to spot loss of injectivity.

## Limits
- All completion, reservoir and fluid inputs are **assumed placeholders** (yellow cells). Replace them with real well data before using the results.
- The OpenServer tags shipped in Prosper_Map follow common PROSPER conventions. They have **not been tested against a PROSPER installation**, so check each one.
- The VBA has not been run here: it needs Windows Excel and PROSPER. Its sheet, cell and key references were cross-checked against the workbook.
- The native model covers water injectors only. The AGI wells (XX-3 and XX-4) get QC here and go through PROSPER for modelling. Their rate unit is assumed to be MMscf/d.
- On the Plot sheet, days that are not OK return `NA()` on purpose, so the charts leave gaps.

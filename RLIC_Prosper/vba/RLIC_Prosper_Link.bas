Attribute VB_Name = "RLIC_Prosper_Link"
'==============================================================================
' RLIC injector well model  -  Excel <-> PROSPER link via Petex OpenServer
' Version V9 (status import reads any well-name spelling, text numbers, psia / psig, 28-Dec-2026)
'
' Import into RLIC_Prosper_Well_Model (saved as .xlsm):
'   Alt+F11 > File > Import File > RLIC_Prosper_Link.bas, then run InstallButtons.
'
' Requirements: Windows Excel, PROSPER running, OpenServer licence
'               (COM class "PX32.OpenServer.1").
'
' Every tag is taken from the Prosper_Map sheet and every command from the
' Control sheet, so no OpenServer string is hard-coded here.
' Public macros:
'   InstallButtons          - adds buttons to the Control sheet
'   CreateFilesFromTemplate - copies the water / gas template .Out for each missing well file
'   PushInputs              - Excel -> PROSPER (PUSH rows) for APPROVED wells; saves only if
'                             Control!C10 = Y, every required input was pushed and a backup was made
'   PullInputs              - PROSPER -> Prosper_Readback (PULL rows)
'   RunAtTestIWHP           - sets RUN rows, runs the System calc, reads RESULT rows
'   CalibratePI             - tunes the PI tag until the PROSPER rate = test rate
'   PushCalibrateAll        - PushInputs + CalibratePI in one pass per well
'   WHPSensitivity          - runs PROSPER at the IWHP cases on Sensitivity!J2:N2
'   RunOtherDates           - runs PROSPER with the calibrated PI at the measured IWHP of
'                             every window on Date_Check (never saves)
'   RunSRIT                 - runs PROSPER at every step of the step-rate tests, with today's
'                             model and with the II and reservoir pressure of the test (never saves)
'   RunLimits               - searches in PROSPER for the highest IWHP that respects the limits typed on
'                             Operating_Limits, with today's PI and with the PI after a job (never saves)
'   RunFriction             - PROSPER's BHP at the measured rate of every downhole-gauge step, with the
'                             roughness now and with the roughness that fits the gauges (never saves)
'   ImportStatusData        - loads an RLIC status workbook into Daily_Monitor (extends the dates)
'   ExtendDateRange         - adds empty days to Daily_Monitor / Plot up to today
'
' Protection rules (V2):
'   * Only wells with Wells!APPROVED = Y are pushed to PROSPER or saved. Other wells
'     run on the inputs already in their .Out file, and the status says so.
'   * Prosper_Map column J (Required): a required row that fails stops that well
'     (no calculation, no calibration, no save). Required = N rows only warn.
'   * A save needs Control!C10 = Y, an APPROVED well, complete required inputs /
'     results and a successful timestamped backup copy (Control!C26).
'   * RESULT values must be numbers. A calibration is accepted (Prosper_Results
'     CAL_*) only when it converged AND every required result was read; it records
'     the input source (EXCEL / FILE) and the model identity (.Out file, its time
'     stamp, Prosper_Map fingerprint). At the start of every macro a calibration
'     whose .Out file or tags changed is marked INVALID (PI_STATE = OUTDATED).
'   * Every calibration that was started adds one row to Calibration_History.
'     Rows are never changed or deleted by the macros.
' Every time a .Out file is opened, the Excel inputs of APPROVED wells are re-pushed
' when Control!C21 = Y, so unsaved pushes are never lost when the next macro
' reopens the file.
'==============================================================================
Option Explicit

Private Server As Object
Private gErrors As Long
Private gWarnings As Long
Private gBusy As Boolean
Private gAbort As Boolean
Private gLogRow As Long

Private Const SH_CTRL As String = "Control"
Private Const SH_WELLS As String = "Wells"
Private Const SH_CAL As String = "Calibration"
Private Const SH_MAP As String = "Prosper_Map"
Private Const SH_RES As String = "Prosper_Results"
Private Const SH_RB As String = "Prosper_Readback"
Private Const SH_LOG As String = "Log"
Private Const SH_DM As String = "Daily_Monitor"
Private Const SH_SENS As String = "Sensitivity"
Private Const SH_PLOT As String = "Plot"
Private Const SH_DATES As String = "Date_Check"
Private Const SH_HIST As String = "Calibration_History"
Private Const SH_SD As String = "SRIT_Data"
Private Const SH_SA As String = "SRIT_Analysis"
Private Const SH_OL As String = "Operating_Limits"
Private Const SH_SM As String = "Stimulation"
Private Const SH_FM As String = "Friction_Match"
Private gCalOutcome As String              ' outcome of the last calibration ("" = not started)
Private gCalPi As Double                   ' its accepted or best trial PI
Private gCalBefore As Double               ' PI in PROSPER memory before it
Private gInputsNote As String              ' which inputs the last prepared well used

Private Const MAP_FIRST As Long = 6
Private Const MAP_LAST As Long = 200

'------------------------------------------------------------------------------
' Small helpers
'------------------------------------------------------------------------------
Private Function SafeStr(ByVal v As Variant) As String
    If IsError(v) Then
        SafeStr = ""
    ElseIf IsNull(v) Or IsEmpty(v) Then
        SafeStr = ""
    Else
        SafeStr = Trim$(CStr(v))
    End If
End Function

Private Function IsNum(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then
        IsNum = False
    ElseIf VarType(v) = vbString Then
        IsNum = False
    Else
        IsNum = IsNumeric(v)
    End If
End Function

' True when s is a plain number written with "." as decimal separator (OpenServer format).
Private Function IsNumText(ByVal s As String) As Boolean
    Dim i As Long, ch As String, digits As Long
    s = Trim$(s)
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            digits = digits + 1
        ElseIf InStr(1, "+-.eE", ch) = 0 Then
            Exit Function
        End If
    Next i
    If digits > 0 Then IsNumText = (Abs(Val(s)) < 1E+30)      ' 3.4E+35 = "no value" in Petex programs
End Function

' Last used row of a column / last used column of a row. Not End(xlUp): that stops at the
' last visible cell, so a filter or hidden rows would hide data from the macros.
Private Function LastRow(ByVal ws As Worksheet, ByVal c As Long) As Long
    Dim v As Variant, i As Long
    i = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If i < 2 Then i = 2
    v = ws.Range(ws.Cells(1, c), ws.Cells(i, c)).Value
    For i = UBound(v, 1) To 1 Step -1
        If IsError(v(i, 1)) Then Exit For
        If Len(SafeStr(v(i, 1))) > 0 Then Exit For
    Next i
    LastRow = IIf(i < 1, 1, i)
End Function

Private Function LastCol(ByVal ws As Worksheet, ByVal r As Long) As Long
    Dim v As Variant, i As Long
    i = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If i < 2 Then i = 2
    v = ws.Range(ws.Cells(r, 1), ws.Cells(r, i)).Value
    For i = UBound(v, 2) To 1 Step -1
        If IsError(v(1, i)) Then Exit For
        If Len(SafeStr(v(1, i))) > 0 Then Exit For
    Next i
    LastCol = IIf(i < 1, 1, i)
End Function

' All rows visible: inserting and filling rows works on visible rows only.
Private Sub ShowAllRows(ByVal ws As Worksheet)
    On Error Resume Next
    If ws.FilterMode Then ws.ShowAllData
End Sub

Private Function ToNum(ByVal s As String) As Variant
    s = Trim$(s)
    If Len(s) = 0 Then
        ToNum = Empty
    ElseIf IsNumText(s) Then
        ToNum = Val(s)                     ' Val always reads "." as decimal separator
    Else
        ToNum = s
    End If
End Function

'------------------------------------------------------------------------------
' Control settings
'------------------------------------------------------------------------------
Private Function Ctl(ByVal r As Long) As String
    Ctl = SafeStr(ThisWorkbook.Worksheets(SH_CTRL).Cells(r, 3).Value)
End Function
Private Function CtlNum(ByVal r As Long, ByVal dflt As Double) As Double
    Dim v As Variant
    v = ThisWorkbook.Worksheets(SH_CTRL).Cells(r, 3).Value
    If IsNum(v) Then
        CtlNum = CDbl(v)
    ElseIf IsNumText(SafeStr(v)) Then
        CtlNum = Val(SafeStr(v))
    Else
        CtlNum = dflt
    End If
    If CtlNum <= 0 Then CtlNum = dflt
End Function
Private Function Folder() As String
    Folder = TrimSep(Ctl(5))
End Function

' Path helpers. The separator follows the folder written on Control ("\" on Windows).
Private Function PathSep(ByVal p As String) As String
    If InStr(1, p, "/") > 0 And InStr(1, p, "\") = 0 Then PathSep = "/" Else PathSep = "\"
End Function

Private Function TrimSep(ByVal p As String) As String
    p = Trim$(p)
    Do While Len(p) > 1 And (Right$(p, 1) = "\" Or Right$(p, 1) = "/")
        p = Left$(p, Len(p) - 1)
    Loop
    TrimSep = p
End Function

Private Function JoinPath(ByVal a As String, ByVal b As String) As String
    a = TrimSep(a)
    JoinPath = a & PathSep(a) & b
End Function

Private Function LastSepPos(ByVal f As String) As Long
    Dim i As Long
    For i = Len(f) To 1 Step -1
        If Mid$(f, i, 1) = "\" Or Mid$(f, i, 1) = "/" Then
            LastSepPos = i
            Exit Function
        End If
    Next i
End Function

Private Function FolderOf(ByVal f As String) As String
    Dim p As Long
    p = LastSepPos(f)
    If p > 1 Then FolderOf = Left$(f, p - 1)
End Function

Private Function FileNameOf(ByVal f As String) As String
    FileNameOf = Mid$(f, LastSepPos(f) + 1)
End Function

Private Function FolderExists(ByVal p As String) As Boolean
    On Error Resume Next
    If Len(p) = 0 Then Exit Function
    FolderExists = ((GetAttr(p) And vbDirectory) = vbDirectory)
End Function

' Creates the folder (and missing parent folders). True when it exists afterwards.
Private Function EnsureFolder(ByVal p As String) As Boolean
    Dim parent As String
    On Error GoTo fail
    p = TrimSep(p)
    If Len(p) = 0 Then Exit Function
    If FolderExists(p) Then
        EnsureFolder = True
        Exit Function
    End If
    parent = FolderOf(p)
    If Len(parent) > 0 And Right$(parent, 1) <> ":" Then
        If Not FolderExists(parent) Then
            If Not EnsureFolder(parent) Then Exit Function
        End If
    End If
    MkDir p
    EnsureFolder = FolderExists(p)
    Exit Function
fail:
    EnsureFolder = False
End Function

Private Function Two(ByVal n As Long) As String
    Two = Right$("0" & CStr(n), 2)
End Function

' Day number of today (Now, not Date: Date is text in some Basic dialects).
Private Function TodayNum() As Long
    TodayNum = CLng(Int(CDbl(Now)))
End Function

' yyyymmdd_hhnnss (built by hand: no locale-dependent format codes)
Private Function StampOf(ByVal d As Date) As String
    StampOf = Year(d) & Two(Month(d)) & Two(Day(d)) & "_" & Two(Hour(d)) & Two(Minute(d)) & Two(Second(d))
End Function

'------------------------------------------------------------------------------
' Logging. Status "OK" = fine, "WARN: ..." = warning, anything else = error.
'------------------------------------------------------------------------------
Private Sub LogLine(ByVal well As String, ByVal action As String, ByVal tag As String, _
                    ByVal v As Variant, ByVal status As String)
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Worksheets(SH_LOG)
    If gLogRow < 4 Then gLogRow = NextLogRow()
    r = gLogRow
    gLogRow = gLogRow + 1
    ws.Cells(r, 1).Value = Now
    ws.Cells(r, 1).NumberFormat = "dd-mmm-yyyy hh:mm:ss"
    ws.Cells(r, 2).Value = well
    ws.Cells(r, 3).Value = action
    ws.Cells(r, 4).Value = tag
    ws.Cells(r, 5).Value = v
    ws.Cells(r, 6).Value = status
    If status = "OK" Then
        ' nothing
    ElseIf Left$(status, 5) = "WARN:" Then
        gWarnings = gWarnings + 1
    Else
        gErrors = gErrors + 1
    End If
End Sub

Private Function NextLogRow() As Long
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SH_LOG)
    NextLogRow = LastRow(ws, 1) + 1
    If NextLogRow < 4 Then NextLogRow = 4
End Function

' Keep the Log sheet bounded: above 50,000 entries, keep the newest 20,000.
' Also fixes the next free Log row for this macro run.
Private Sub TrimLog()
    Dim ws As Worksheet, lastR As Long
    Set ws = ThisWorkbook.Worksheets(SH_LOG)
    lastR = LastRow(ws, 1)
    If lastR > 50003 Then ws.Rows("4:" & (lastR - 20000)).Delete
    gLogRow = NextLogRow()
End Sub

Private Sub SetStatus(ByVal msg As String)
    ThisWorkbook.Worksheets(SH_CTRL).Range("C23").Value = Format$(Now, "dd-mmm-yyyy hh:mm") & "  " & msg
    Application.StatusBar = msg
End Sub

'------------------------------------------------------------------------------
' Macro start / end: re-entrancy guard, manual calculation, clean-up
'------------------------------------------------------------------------------
Private Function StartMacro(ByVal title As String) As Boolean
    If gBusy Then
        MsgBox "Another PROSPER macro is still running. Wait for it to finish.", vbExclamation
        StartMacro = False
        Exit Function
    End If
    gBusy = True
    gErrors = 0
    gWarnings = 0
    gAbort = False
    On Error Resume Next
    Application.EnableCancelKey = 2             ' Esc ends the macro through its error handler (xlErrorHandler)
    On Error GoTo 0
    TrimLog
    ValidateCalibrations                        ' before calculating: PI_STATE / PI_PUSH depend on it
    Application.Calculate                       ' make sure every value read is current
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    SetStatus title & " ..."
    StartMacro = True
End Function

Private Sub EndMacro(ByVal title As String)
    Dim msg As String
    On Error Resume Next
    Set Server = Nothing
    ValidateCalibrations                                 ' files saved by this macro: status right away
    Application.Calculation = xlCalculationAutomatic     ' always: statuses must follow the inputs
    Application.Calculate
    Application.EnableCancelKey = 1
    Application.ScreenUpdating = True
    If gErrors = 0 And gWarnings = 0 Then
        msg = title & " - completed, no errors."
    Else
        msg = title & " - completed with " & gErrors & " error(s) and " & gWarnings & " warning(s). See Log sheet."
    End If
    If gAbort Then msg = msg & " Run was ABORTED (timeout or runtime error)."
    SetStatus msg
    Application.StatusBar = False
    gLogRow = 0
    gBusy = False
    On Error GoTo 0
    MsgBox ThisWorkbook.Worksheets(SH_CTRL).Range("C23").Value, IIf(gErrors = 0 And Not gAbort, vbInformation, vbExclamation)
End Sub

Private Sub RuntimeFail(ByVal title As String)
    gAbort = True
    LogLine "", "VBA", title, "", "Runtime error " & Err.Number & ": " & Err.Description
End Sub

'------------------------------------------------------------------------------
' OpenServer wrappers (Petex DoCmd / DoSet / DoGet pattern, errors logged)
'------------------------------------------------------------------------------
Private Function Connect() As Boolean
    On Error GoTo fail
    If Server Is Nothing Then Set Server = CreateObject("PX32.OpenServer.1")
    Connect = True
    Exit Function
fail:
    LogLine "", "CONNECT", "PX32.OpenServer.1", "", "Could not create OpenServer object: " & Err.Description & _
            " - check that PROSPER / IPM and OpenServer are installed and licensed."
    Connect = False
End Function

Private Function GetAppName(ByVal s As String) As String
    Dim p As Long
    p = InStr(1, s, ".")
    If p = 0 Then p = InStr(1, s, "(")
    If p = 0 Then
        GetAppName = UCase$(s)
    Else
        GetAppName = UCase$(Left$(s, p - 1))
    End If
End Function

Private Function ErrText(ByVal lErr As Long) As String
    On Error Resume Next
    ErrText = "Error " & lErr & ": " & Server.GetErrorDescription(lErr)
End Function

' Short command, synchronous.
Private Function DoCmd(ByVal cmd As String, ByVal well As String) As Boolean
    Dim lErr As Long
    On Error GoTo fail
    lErr = Server.DoCommand(cmd)
    If lErr > 0 Then
        LogLine well, "CMD", cmd, "", ErrText(lErr)
        DoCmd = False
    Else
        LogLine well, "CMD", cmd, "", "OK"
        DoCmd = True
    End If
    Exit Function
fail:
    If Err.Number = 18 Then gAbort = True                  ' Esc pressed
    LogLine well, "CMD", cmd, "", "VBA error: " & Err.Description
    DoCmd = False
End Function

' Long command (open file, calculation): asynchronous with IsBusy polling,
' falls back to DoCommand if the async interface is not available.
' A timeout aborts the whole macro run, because PROSPER is still busy.
Private Function DoSlowCmd(ByVal cmd As String, ByVal well As String) As Boolean
    Dim lErr As Long, app As String, t0 As Date, tmax As Double
    app = GetAppName(cmd)
    tmax = CtlNum(19, 300)
    On Error GoTo noasync
    lErr = Server.DoCommandAsync(cmd)
    On Error GoTo fail
    If lErr > 0 Then
        LogLine well, "CMD", cmd, "", ErrText(lErr)
        DoSlowCmd = False
        Exit Function
    End If
    t0 = Now
    Do While Server.IsBusy(app)
        DoEvents
        If (Now - t0) * 86400# > tmax Then
            LogLine well, "CMD", cmd, "", "Timeout after " & tmax & " s - run aborted"
            gAbort = True
            DoSlowCmd = False
            Exit Function
        End If
    Loop
    lErr = Server.GetLastError(app)
    If lErr > 0 Then
        LogLine well, "CMD", cmd, "", ErrText(lErr)
        DoSlowCmd = False
    Else
        LogLine well, "CMD", cmd, "", "OK"
        DoSlowCmd = True
    End If
    Exit Function
noasync:
    Resume useSync
useSync:
    On Error GoTo 0
    DoSlowCmd = DoCmd(cmd, well)
    Exit Function
fail:
    If Err.Number = 18 Then gAbort = True                  ' Esc pressed
    LogLine well, "CMD", cmd, "", "VBA error: " & Err.Description
    DoSlowCmd = False
End Function

Private Function DoSet(ByVal tag As String, ByVal v As Variant, ByVal well As String, _
                       Optional ByVal warnOnly As Boolean = False) As Boolean
    Dim lErr As Long, s As String
    On Error GoTo fail
    If IsNum(v) Then
        s = Trim$(Str$(CDbl(v)))          ' Str$ always uses "." as decimal separator
    Else
        s = SafeStr(v)
    End If
    lErr = Server.SetValue(tag, s)
    lErr = Server.GetLastError(GetAppName(tag))
    If lErr > 0 Then
        LogLine well, "SET", tag, s, IIf(warnOnly, "WARN: ", "") & ErrText(lErr)
        DoSet = False
    Else
        LogLine well, "SET", tag, s, "OK"
        DoSet = True
    End If
    Exit Function
fail:
    If Err.Number = 18 Then gAbort = True                  ' Esc pressed
    LogLine well, "SET", tag, s, IIf(warnOnly, "WARN: ", "") & "VBA error: " & Err.Description
    DoSet = False
End Function

Private Function DoGet(ByVal tag As String, ByVal well As String, ByRef ok As Boolean, _
                       Optional ByVal warnOnly As Boolean = False) As String
    Dim lErr As Long, s As String
    ok = False
    On Error GoTo fail
    s = CStr(Server.GetValue(tag))
    lErr = Server.GetLastError(GetAppName(tag))
    If lErr > 0 Then
        LogLine well, "GET", tag, "", IIf(warnOnly, "WARN: ", "") & ErrText(lErr)
    Else
        LogLine well, "GET", tag, s, "OK"
        ok = True
    End If
    DoGet = s
    Exit Function
fail:
    If Err.Number = 18 Then gAbort = True                  ' Esc pressed
    LogLine well, "GET", tag, "", IIf(warnOnly, "WARN: ", "") & "VBA error: " & Err.Description
End Function

' GET that must return a number.
Private Function DoGetNum(ByVal tag As String, ByVal well As String, ByRef ok As Boolean) As Double
    Dim s As String
    s = DoGet(tag, well, ok)
    If ok Then
        If IsNumText(s) Then
            DoGetNum = Val(s)
        Else
            LogLine well, "GET", tag, s, "Value is not numeric"
            ok = False
        End If
    End If
End Function

'------------------------------------------------------------------------------
' Workbook field access (key rows: Wells/Calibration row 5, Prosper_Results row 4)
'------------------------------------------------------------------------------
Private Function KeyRow(ByVal sh As String) As Long
    If sh = SH_RES Then KeyRow = 4 Else KeyRow = 5
End Function

Private Function SheetExists(ByVal sh As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sh)
    SheetExists = Not ws Is Nothing
End Function

Private Function KeyCol(ByVal sh As String, ByVal key As String) As Long
    Dim ws As Worksheet, c As Long, kr As Long
    If Not SheetExists(sh) Then Exit Function
    Set ws = ThisWorkbook.Worksheets(sh)
    kr = KeyRow(sh)
    For c = 1 To 80
        If UCase$(SafeStr(ws.Cells(kr, c).Value)) = UCase$(key) Then
            KeyCol = c
            Exit Function
        End If
    Next c
End Function

Private Function WellRow(ByVal sh As String, ByVal well As String) As Long
    Dim ws As Worksheet, wc As Long, r As Long
    wc = KeyCol(sh, "WELL")
    If wc = 0 Then Exit Function
    Set ws = ThisWorkbook.Worksheets(sh)
    For r = KeyRow(sh) + 1 To KeyRow(sh) + 60
        If UCase$(SafeStr(ws.Cells(r, wc).Value)) = UCase$(well) Then
            WellRow = r
            Exit Function
        End If
    Next r
End Function

' Reads a field. Missing sheet / key / well = error. Blank or n/a = warning
' (or silent when quiet = True). ok = True only for a usable value.
Private Function GetField(ByVal sh As String, ByVal key As String, ByVal well As String, ByRef ok As Boolean, _
                          Optional ByVal quiet As Boolean = False) As Variant
    Dim r As Long, c As Long, v As Variant
    ok = False
    r = WellRow(sh, well)
    c = KeyCol(sh, key)
    If r = 0 Or c = 0 Then
        LogLine well, "FIELD", sh & "!" & key, "", "Sheet, field key or well not found"
        Exit Function
    End If
    v = ThisWorkbook.Worksheets(sh).Cells(r, c).Value
    If IsError(v) Then
        LogLine well, "FIELD", sh & "!" & key, "", "Cell holds an error value"
        Exit Function
    End If
    If SafeStr(v) = "" Or LCase$(SafeStr(v)) = "n/a" Then
        If Not quiet Then LogLine well, "FIELD", sh & "!" & key, "", "WARN: cell is blank / n/a - not sent"
        Exit Function
    End If
    GetField = v
    ok = True
End Function

Private Sub SetField(ByVal sh As String, ByVal key As String, ByVal well As String, ByVal v As Variant)
    Dim r As Long, c As Long
    r = WellRow(sh, well)
    c = KeyCol(sh, key)
    If r = 0 Or c = 0 Then
        LogLine well, "FIELD", sh & "!" & key, v, "Sheet, field key or well not found - not written"
        Exit Sub
    End If
    If IsEmpty(v) Then
        ThisWorkbook.Worksheets(sh).Cells(r, c).ClearContents
    Else
        ThisWorkbook.Worksheets(sh).Cells(r, c).Value = v
    End If
End Sub

Private Function WellType(ByVal well As String) As String
    Dim ok As Boolean
    If InStr(1, UCase$(SafeStr(GetField(SH_WELLS, "TYPE", well, ok, True))), "GAS") > 0 Then
        WellType = "GAS"
    Else
        WellType = "WATER"
    End If
End Function

'------------------------------------------------------------------------------
' Model identity of a calibration: .Out file | its time stamp | Prosper_Map fingerprint
'------------------------------------------------------------------------------
Private Function TextHash(ByVal s As String) As String
    Dim i As Long, a As Double, h1 As Double, h2 As Double
    h1 = 7: h2 = 11
    For i = 1 To Len(s)
        a = AscW(Mid$(s, i, 1))
        If a < 0 Then a = a + 65536
        h1 = h1 * 31 + a: h1 = h1 - Int(h1 / 2147483647#) * 2147483647#
        h2 = h2 * 37 + a: h2 = h2 - Int(h2 / 2147483629#) * 2147483629#
    Next i
    TextHash = CStr(h1) & "-" & CStr(h2)
End Function

' Fingerprint of the active PUSH / RUN / RESULT rows of Prosper_Map.
Private Function MapPrint() As String
    Dim ws As Worksheet, r As Long, c As Long, s As String, d As String
    Set ws = ThisWorkbook.Worksheets(SH_MAP)
    For r = MAP_FIRST To MAP_LAST
        If UCase$(SafeStr(ws.Cells(r, 1).Value)) = "Y" Then
            d = UCase$(SafeStr(ws.Cells(r, 2).Value))
            If d = "PUSH" Or d = "RUN" Or d = "RESULT" Then
                For c = 2 To 7
                    s = s & SafeStr(ws.Cells(r, c).Value) & "~"
                Next c
                s = s & UCase$(SafeStr(ws.Cells(r, 10).Value)) & ";"
            End If
        End If
    Next r
    MapPrint = TextHash(s)
End Function

Private Function FileStamp(ByVal f As String) As String
    On Error Resume Next
    If Not FileExists(f) Then
        FileStamp = "(missing)"
    Else
        FileStamp = CStr(FileDateTime(f))
    End If
End Function

Private Function ModelId(ByVal well As String, ByVal mapFp As String) As String
    Dim f As String
    f = WellFile(well)
    ModelId = f & "|" & FileStamp(f) & "|" & mapFp
End Function

' Why a recorded model identity differs from the current one.
Private Function ModelDiff(ByVal was As String, ByVal cur As String) As String
    Dim a As Variant, b As Variant
    If Len(was) = 0 Then
        ModelDiff = "no model identity recorded (calibrated before V3)"
        Exit Function
    End If
    a = Split(was, "|")
    b = Split(cur, "|")
    If UBound(a) < 2 Or UBound(b) < 2 Then
        ModelDiff = "model identity unreadable"
    ElseIf UCase$(a(0)) <> UCase$(b(0)) Then
        ModelDiff = ".Out file renamed / moved (now " & b(0) & ")"
    ElseIf a(1) <> b(1) Then
        If b(1) = "(missing)" Then
            ModelDiff = ".Out file missing"
        Else
            ModelDiff = ".Out file changed since the calibration (" & a(1) & " -> " & b(1) & ")"
        End If
    ElseIf a(2) <> b(2) Then
        ModelDiff = "Prosper_Map tags changed"
    Else
        ModelDiff = "model identity differs"
    End If
End Function

' Re-checks every accepted calibration against its model identity and writes
' Prosper_Results!CAL_CHECK (OK / INVALID: why). Calibration!PI_STATE is CURRENT
' only with CAL_CHECK = OK, so a calibration made on another model is never pushed.
Private Sub ValidateCalibrations()
    Dim ws As Worksheet, r As Long, wc As Long, sc As Long, mc As Long, cc As Long
    Dim well As String, model As String, cur As String, why As String, mapFp As String, prev As String
    On Error GoTo done
    Set ws = ThisWorkbook.Worksheets(SH_RES)
    wc = KeyCol(SH_RES, "WELL"): sc = KeyCol(SH_RES, "CAL_SIG")
    mc = KeyCol(SH_RES, "CAL_MODEL"): cc = KeyCol(SH_RES, "CAL_CHECK")
    If wc = 0 Or sc = 0 Or mc = 0 Or cc = 0 Then Exit Sub
    mapFp = MapPrint()
    For r = KeyRow(SH_RES) + 1 To KeyRow(SH_RES) + 60
        well = SafeStr(ws.Cells(r, wc).Value)
        If Len(well) > 0 And Len(SafeStr(ws.Cells(r, sc).Value)) > 0 Then
            model = SafeStr(ws.Cells(r, mc).Value)
            cur = ModelId(well, mapFp)
            prev = SafeStr(ws.Cells(r, cc).Value)
            If model = cur Then
                ws.Cells(r, cc).Value = "OK"
            Else
                why = "INVALID: " & ModelDiff(model, cur)
                ws.Cells(r, cc).Value = why
                If prev <> why Then LogLine well, "CALIBRATION", "", "", "WARN: calibrated PI no longer valid - " & Mid$(why, 10) & "; recalibrate"
            End If
        End If
    Next r
done:
End Sub

' After one of these macros saved the .Out file, its new time stamp belongs to the
' recorded model identity - but only when the file was still the calibrated one at the start
' of this macro (CAL_CHECK = OK) and the calibration belongs to the Excel inputs, which every
' run pushes again. Otherwise the old stamp stays and the calibration becomes INVALID.
Private Sub RefreshModelStamp(ByVal well As String)
    Dim ok As Boolean, model As String, a As Variant
    If SafeStr(GetField(SH_RES, "CAL_CHECK", well, ok, True)) <> "OK" Then Exit Sub
    If Right$(SafeStr(GetField(SH_RES, "CAL_SIG", well, ok, True)), 10) <> "|SRC=EXCEL" Then Exit Sub
    model = SafeStr(GetField(SH_RES, "CAL_MODEL", well, ok, True))
    If Len(model) = 0 Then Exit Sub
    a = Split(model, "|")
    If UBound(a) < 2 Then Exit Sub
    If UCase$(a(0)) <> UCase$(WellFile(well)) Then Exit Sub
    SetField SH_RES, "CAL_MODEL", well, a(0) & "|" & FileStamp(WellFile(well)) & "|" & a(2)
End Sub

' Wells!APPROVED = Y: the Excel inputs of this well may be written to its PROSPER file.
Private Function WellApproved(ByVal well As String) As Boolean
    Dim ok As Boolean
    WellApproved = (UCase$(SafeStr(GetField(SH_WELLS, "APPROVED", well, ok, True))) = "Y")
End Function

Private Function AllWells() As Collection
    Dim ws As Worksheet, wc As Long, r As Long, col As New Collection
    Set ws = ThisWorkbook.Worksheets(SH_WELLS)
    wc = KeyCol(SH_WELLS, "WELL")
    r = KeyRow(SH_WELLS) + 1
    Do While Len(SafeStr(ws.Cells(r, wc).Value)) > 0
        col.Add SafeStr(ws.Cells(r, wc).Value)
        r = r + 1
    Loop
    Set AllWells = col
End Function

Private Function RunWells() As Collection
    Dim ws As Worksheet, wc As Long, rc As Long, r As Long, col As New Collection
    Set ws = ThisWorkbook.Worksheets(SH_WELLS)
    wc = KeyCol(SH_WELLS, "WELL")
    rc = KeyCol(SH_WELLS, "RUN")
    r = KeyRow(SH_WELLS) + 1
    Do While Len(SafeStr(ws.Cells(r, wc).Value)) > 0
        If UCase$(SafeStr(ws.Cells(r, rc).Value)) = "Y" Then col.Add SafeStr(ws.Cells(r, wc).Value)
        r = r + 1
    Loop
    Set RunWells = col
End Function

Private Function WellFile(ByVal well As String) As String
    Dim ok As Boolean, f As String
    f = SafeStr(GetField(SH_WELLS, "PROSPER_FILE", well, ok, True))
    If Len(f) = 0 Then
        WellFile = ""
    ElseIf InStr(1, f, ":") > 0 Or Left$(f, 2) = "\\" Or Left$(f, 1) = "/" Then
        WellFile = f
    Else
        WellFile = JoinPath(Folder(), f)
    End If
End Function

Private Function FileExists(ByVal f As String) As Boolean
    On Error Resume Next
    If Len(f) = 0 Then Exit Function
    FileExists = (Len(Dir$(f)) > 0)
End Function

'------------------------------------------------------------------------------
' Prosper_Map access
'------------------------------------------------------------------------------
Private Function MapApplies(ByVal applies As String, ByVal wtype As String) As Boolean
    applies = UCase$(Trim$(applies))
    MapApplies = (applies = "ALL" Or applies = wtype)
End Function

Private Function TagUsable(ByVal tag As String) As Boolean
    TagUsable = (Len(tag) > 0 And Left$(tag, 1) <> "(")
End Function

' Prosper_Map column J. Blank counts as required (safe side).
Private Function MapRequired(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    MapRequired = (UCase$(SafeStr(ws.Cells(r, 10).Value)) <> "N")
End Function

' Find the tag for a key / direction / well type. Returns "" if no active row.
Private Function MapTag(ByVal key As String, ByVal direction As String, ByVal wtype As String) As String
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Worksheets(SH_MAP)
    For r = MAP_FIRST To MAP_LAST
        If UCase$(SafeStr(ws.Cells(r, 1).Value)) = "Y" _
           And UCase$(SafeStr(ws.Cells(r, 2).Value)) = UCase$(direction) _
           And UCase$(SafeStr(ws.Cells(r, 4).Value)) = UCase$(key) Then
            If MapApplies(SafeStr(ws.Cells(r, 3).Value), wtype) Then
                MapTag = SafeStr(ws.Cells(r, 7).Value)
                If Not TagUsable(MapTag) Then MapTag = ""
                Exit Function
            End If
        End If
    Next r
End Function

' Apply every active map row of one direction for a well (skipKey: a key to leave out).
' PUSH / RUN : Excel field -> SetValue.   RESULT : GetValue -> Excel field.
' Returns False if a REQUIRED row (Prosper_Map column J) was missing or failed.
' Optional rows (Required = N) only log a warning.
Private Function ApplyMap(ByVal direction As String, ByVal well As String, _
                          Optional ByVal skipKey As String = "") As Boolean
    Dim ws As Worksheet, r As Long, wtype As String, tag As String, sh As String, fld As String
    Dim v As Variant, ok As Boolean, s As String, allOk As Boolean, req As Boolean, key As String
    Set ws = ThisWorkbook.Worksheets(SH_MAP)
    wtype = WellType(well)
    allOk = True
    For r = MAP_FIRST To MAP_LAST
        If UCase$(SafeStr(ws.Cells(r, 1).Value)) = "Y" _
           And UCase$(SafeStr(ws.Cells(r, 2).Value)) = direction Then
            key = SafeStr(ws.Cells(r, 4).Value)
            If MapApplies(SafeStr(ws.Cells(r, 3).Value), wtype) _
               And Not (Len(skipKey) > 0 And UCase$(key) = UCase$(skipKey)) Then
                sh = SafeStr(ws.Cells(r, 5).Value)
                fld = SafeStr(ws.Cells(r, 6).Value)
                tag = SafeStr(ws.Cells(r, 7).Value)
                req = MapRequired(ws, r)
                If Not TagUsable(tag) Then
                    If req Then
                        LogLine well, direction, key, tag, "Required Prosper_Map row has no usable OpenServer tag (column G)"
                        allOk = False
                    End If
                Else
                    Select Case direction
                        Case "PUSH", "RUN"
                            v = GetField(sh, fld, well, ok, True)
                            If Not ok Then
                                If req Then
                                    LogLine well, direction, sh & "!" & fld, "", "Required input is blank / n/a / an error - not sent"
                                    allOk = False
                                Else
                                    LogLine well, direction, sh & "!" & fld, "", "WARN: optional input is blank / n/a - not sent"
                                End If
                            ElseIf Not DoSet(tag, v, well, Not req) Then
                                If req Then allOk = False
                            End If
                        Case "RESULT"
                            s = DoGet(tag, well, ok, Not req)
                            If ok And Not IsNumText(s) Then
                                LogLine well, "GET", tag, s, IIf(req, "", "WARN: ") & "Result is not a number - not accepted"
                                ok = False
                            End If
                            If ok Then
                                SetField sh, fld, well, Val(Trim$(s))
                            Else
                                SetField sh, fld, well, Empty
                                If req Then allOk = False
                            End If
                    End Select
                End If
            End If
        End If
    Next r
    ApplyMap = allOk
End Function

Private Function OpenWell(ByVal well As String) As Boolean
    Dim f As String, w As Variant
    f = WellFile(well)
    If Len(f) = 0 Then
        LogLine well, "OPEN", "", "", "No PROSPER file name on Wells sheet"
        Exit Function
    End If
    If Not FileExists(f) Then
        LogLine well, "OPEN", f, "", "File not found"
        Exit Function
    End If
    For Each w In AllWells()
        If CStr(w) <> well Then
            If UCase$(WellFile(CStr(w))) = UCase$(f) Then
                LogLine well, "OPEN", f, "", "Same PROSPER file as well " & w & " on the Wells sheet - not opened, one file per well"
                Exit Function
            End If
        End If
    Next w
    OpenWell = DoSlowCmd(Replace(Ctl(7), "{file}", f), well)
End Function

' Open the well file, record the PI found in it, then re-push the Excel inputs when
' Control!C21 = Y and the well is APPROVED. A required input that cannot be pushed
' stops the well (False). gInputsNote says which inputs the calculation uses.
Private Function PrepareWell(ByVal well As String) As Boolean
    gInputsNote = ""
    If Not OpenWell(well) Then Exit Function
    ReadFilePI well
    If UCase$(Ctl(21)) <> "Y" Then
        gInputsNote = "inputs as found in the .Out file (Control!C21 = N)"
    ElseIf Not WellApproved(well) Then
        gInputsNote = "inputs as found in the .Out file (Wells!APPROVED = N)"
        LogLine well, "PUSH", "", "", "WARN: Excel inputs not approved (Wells!APPROVED = N) - not pushed; PROSPER file inputs used"
    ElseIf ApplyMap("PUSH", well) Then
        gInputsNote = "Excel inputs pushed"
    Else
        gInputsNote = "required inputs could not be pushed"
        LogLine well, "PUSH", "", "", "Required inputs could not be pushed - well stopped (see the rows above)"
        Exit Function
    End If
    PrepareWell = Not gAbort
End Function

' Status text for a well that PrepareWell stopped.
Private Function PrepFailMsg() As String
    If Len(gInputsNote) > 0 Then
        PrepFailMsg = "Stopped: " & gInputsNote & " - nothing calculated or saved, see Log"
    Else
        PrepFailMsg = "Could not open PROSPER file - see Log"
    End If
End Function

Private Function SaveWell(ByVal well As String) As Boolean
    SaveWell = DoSlowCmd(Replace(Ctl(8), "{file}", WellFile(well)), well)
End Function

' Copy every file of the well model (<name>.*) to the backup folder with a time stamp.
Private Function BackupWellFile(ByVal well As String, ByRef info As String) As Boolean
    Dim f As String, src As String, baseName As String, bdir As String, stamp As String
    Dim names As New Collection, nm As String, n As Variant, ext As String, p As Long, dst As String
    On Error GoTo fail
    f = WellFile(well)
    src = FolderOf(f)
    baseName = FileNameOf(f)
    For p = Len(baseName) To 1 Step -1
        If Mid$(baseName, p, 1) = "." Then
            baseName = Left$(baseName, p - 1)
            Exit For
        End If
    Next p
    bdir = TrimSep(Ctl(26))
    If Len(bdir) = 0 Then bdir = JoinPath(Folder(), "Backup")
    If Not EnsureFolder(bdir) Then
        LogLine well, "BACKUP", bdir, "", "Backup folder could not be created - save cancelled"
        Exit Function
    End If
    stamp = StampOf(Now)
    nm = Dir$(JoinPath(src, baseName & ".*"))
    Do While Len(nm) > 0
        names.Add nm
        nm = Dir$()
    Loop
    If names.Count = 0 Then
        LogLine well, "BACKUP", f, "", "Model file not found - save cancelled"
        Exit Function
    End If
    For Each n In names
        ext = Mid$(CStr(n), Len(baseName) + 1)
        dst = JoinPath(bdir, baseName & "_" & stamp & ext)
        FileCopy JoinPath(src, CStr(n)), dst
        LogLine well, "BACKUP", dst, "", "OK"
        If Len(info) > 0 Then info = info & "; "
        info = info & dst
    Next n
    BackupWellFile = True
    Exit Function
fail:
    LogLine well, "BACKUP", dst, "", "Backup copy failed: " & Err.Description & " - save cancelled"
    BackupWellFile = False
End Function

' Saves the .Out only when allowed: Control!C10 = Y, the well is APPROVED, the
' required inputs / results are complete (complete = True) and a backup was made.
' Returns the text added to the status message.
Private Function SaveIfAllowed(ByVal well As String, ByVal complete As Boolean) As String
    Dim info As String
    If UCase$(Ctl(10)) <> "Y" Then
        SaveIfAllowed = "not saved (Control!C10 = N: PROSPER memory only)"
    ElseIf Not WellApproved(well) Then
        SaveIfAllowed = "not saved (Wells!APPROVED = N)"
    ElseIf Not complete Then
        SaveIfAllowed = "NOT SAVED: required inputs / results incomplete"
        LogLine well, "SAVE", "", "", "WARN: save skipped - required inputs or results are incomplete"
    ElseIf Not BackupWellFile(well, info) Then
        SaveIfAllowed = "NOT SAVED: backup copy failed"
    ElseIf Not SaveWell(well) Then
        SetField SH_RES, "LAST_BACKUP", well, info
        SaveIfAllowed = "SAVE FAILED (backup kept: " & info & ")"
    Else
        SetField SH_RES, "LAST_BACKUP", well, info
        RefreshModelStamp well
        SaveIfAllowed = "saved (backup: " & info & ")"
    End If
End Function

' PI found in the .Out file when it was opened (before any push), for traceability.
Private Sub ReadFilePI(ByVal well As String)
    Dim tag As String, ok As Boolean, s As String
    tag = MapTag(Ctl(12), "PUSH", WellType(well))
    If Len(tag) = 0 Then Exit Sub
    s = DoGet(tag, well, ok, True)
    If ok And IsNumText(s) Then
        SetField SH_RES, "PI_FILE", well, Val(s)
    Else
        SetField SH_RES, "PI_FILE", well, Empty
    End If
End Sub

Private Function RunCalc(ByVal well As String) As Boolean
    RunCalc = DoSlowCmd(Ctl(9), well)
End Function

Private Sub WriteResult(ByVal well As String, ByVal action As String, ByVal status As String)
    SetField SH_RES, "RUN_TIME", well, Now
    SetField SH_RES, "ACTION", well, action
    SetField SH_RES, "STATUS", well, status
End Sub

' Clear the per-run result fields (not PR_PI or the calibration record).
Private Sub ClearRunResults(ByVal well As String)
    SetField SH_RES, "PR_RATE", well, Empty
    SetField SH_RES, "PR_BHP", well, Empty
    SetField SH_RES, "ITER", well, Empty
    SetField SH_RES, "ERR", well, Empty
    SetField SH_RES, "RESULT_TIME", well, Empty
    SetField SH_RES, "RES_SIG", well, Empty
End Sub

' Complete results read: their time and the inputs they belong to (Calibration shows them as
' "outdated" when the inputs change).
Private Sub MarkResult(ByVal well As String)
    SetField SH_RES, "RESULT_TIME", well, Now
    SetField SH_RES, "RES_SIG", well, CalSigUsed(well)
End Sub

' Read the current PI from PROSPER into Prosper_Results (tag of the PUSH row of the knob key).
Private Sub ReadPI(ByVal well As String)
    Dim tag As String, ok As Boolean, x As Double
    tag = MapTag(Ctl(12), "PUSH", WellType(well))
    If Len(tag) = 0 Then Exit Sub
    x = DoGetNum(tag, well, ok)
    If ok Then SetField SH_RES, "PR_PI", well, x
End Sub

'==============================================================================
' PUBLIC MACROS
'==============================================================================
Public Sub PushInputs()
    Const T As String = "Push inputs"
    Dim w As Variant, ok As Boolean, msg As String
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    If Connect() Then
        For Each w In RunWells()
            If gAbort Then Exit For
            SetStatus T & ": " & w
            If Not WellApproved(CStr(w)) Then
                LogLine CStr(w), "PUSH", "", "", "WARN: Excel inputs not approved (Wells!APPROVED = N) - nothing pushed"
                WriteResult CStr(w), "PUSH", "Not pushed: Excel inputs not approved (Wells!APPROVED = N)"
            ElseIf OpenWell(CStr(w)) Then
                ReadFilePI CStr(w)
                ClearRunResults CStr(w)              ' the model changes: old results no longer apply
                ok = ApplyMap("PUSH", CStr(w))
                If ok Then ok = NativePiIfFileCal(CStr(w))
                If ok Then
                    msg = "Inputs pushed"
                Else
                    msg = "Push INCOMPLETE: required inputs failed - see Log"
                End If
                WriteResult CStr(w), "PUSH", msg & "; " & SaveIfAllowed(CStr(w), ok)
            Else
                WriteResult CStr(w), "PUSH", "Could not open PROSPER file"
            End If
        Next w
    End If
done:
    EndMacro T
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

Public Sub PullInputs()
    Const T As String = "Pull inputs"
    Dim w As Variant, ws As Worksheet, mp As Worksheet, r As Long, out As Long
    Dim wtype As String, tag As String, sh As String, fld As String, s As String, ok As Boolean
    Dim xv As Variant, pv As Variant, okF As Boolean
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    Set ws = ThisWorkbook.Worksheets(SH_RB)
    Set mp = ThisWorkbook.Worksheets(SH_MAP)
    ws.Range(ws.Cells(4, 1), ws.Cells(Application.Max(4, LastRow(ws, 1)), 7)).ClearContents
    out = 4
    If Connect() Then
        For Each w In RunWells()
            If gAbort Then Exit For
            SetStatus T & ": " & w
            If OpenWell(CStr(w)) Then
                ReadFilePI CStr(w)
                wtype = WellType(CStr(w))
                For r = MAP_FIRST To MAP_LAST
                    If UCase$(SafeStr(mp.Cells(r, 1).Value)) = "Y" _
                       And UCase$(SafeStr(mp.Cells(r, 2).Value)) = "PULL" Then
                        If MapApplies(SafeStr(mp.Cells(r, 3).Value), wtype) Then
                            sh = SafeStr(mp.Cells(r, 5).Value)
                            fld = SafeStr(mp.Cells(r, 6).Value)
                            tag = SafeStr(mp.Cells(r, 7).Value)
                            If TagUsable(tag) Then
                                s = DoGet(tag, CStr(w), ok, Not MapRequired(mp, r))
                                pv = ToNum(s)
                                If ok And Not IsNum(pv) Then
                                    LogLine CStr(w), "GET", tag, s, "WARN: PROSPER returned no number - not compared"
                                    ok = False
                                End If
                                xv = GetField(sh, fld, CStr(w), okF, True)
                                ws.Cells(out, 1).Value = w
                                ws.Cells(out, 2).Value = mp.Cells(r, 4).Value
                                ws.Cells(out, 3).Value = tag
                                If ok Then ws.Cells(out, 4).Value = pv Else ws.Cells(out, 4).Value = "GET FAILED"
                                If okF Then ws.Cells(out, 5).Value = xv
                                If ok And okF Then
                                    If IsNum(pv) And IsNum(xv) Then ws.Cells(out, 6).Value = pv - xv
                                End If
                                ws.Cells(out, 7).Value = Now
                                ws.Cells(out, 7).NumberFormat = "dd-mmm-yyyy hh:mm"
                                out = out + 1
                                ' Optional overwrite of Excel inputs (Wells sheet only; Calibration holds formulas).
                                ' GEO_* rows are compared but never copied: they share Wells columns with other
                                ' inputs (the geotherm surface temperature is not the injection temperature).
                                If ok And UCase$(Ctl(20)) = "Y" And sh = SH_WELLS _
                                   And Left$(UCase$(SafeStr(mp.Cells(r, 4).Value)), 4) <> "GEO_" Then
                                    SetField sh, fld, CStr(w), pv
                                End If
                            End If
                        End If
                    End If
                Next r
                WriteResult CStr(w), "PULL", "Inputs read back to Prosper_Readback"
            Else
                WriteResult CStr(w), "PULL", "Could not open PROSPER file"
            End If
        Next w
    End If
done:
    EndMacro T
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

Public Sub RunAtTestIWHP()
    Const T As String = "Run at test IWHP"
    Dim w As Variant, ok As Boolean, msg As String
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    If Connect() Then
        For Each w In RunWells()
            If gAbort Then Exit For
            SetStatus T & ": " & w
            ClearRunResults CStr(w)
            If PrepareWell(CStr(w)) Then
                If Not UseCalibratedPI(CStr(w)) Then
                    msg = "Calibrated PI could not be set - calculation skipped"
                ElseIf Not ApplyMap("RUN", CStr(w)) Then
                    msg = "Run conditions missing or not set (test IWHP / temperature) - calculation skipped"
                    LogLine CStr(w), "RUN", "", "", msg
                ElseIf Not RunCalc(CStr(w)) Then
                    msg = "System calculation failed - see Log"
                ElseIf Not ApplyMap("RESULT", CStr(w)) Then
                    msg = "Calculation done but required results could not be read - see Log"
                Else
                    msg = "System calc OK"
                    MarkResult CStr(w)
                End If
                ReadPI CStr(w)
                WriteResult CStr(w), "RUN", msg & " [" & gInputsNote & "]"
            Else
                WriteResult CStr(w), "RUN", PrepFailMsg()
            End If
        Next w
    End If
done:
    EndMacro T
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

' One PROSPER evaluation at a given PI. Returns False if anything failed.
Private Function EvalAtPI(ByVal well As String, ByVal piTag As String, ByVal rateTag As String, _
                          ByVal x As Double, ByVal target As Double, ByRef f As Double) As Boolean
    Dim ok As Boolean, q As Double
    If Not DoSet(piTag, x, well) Then Exit Function
    If Not RunCalc(well) Then Exit Function
    q = DoGetNum(rateTag, well, ok)
    If Not ok Then Exit Function
    f = q / target - 1
    EvalAtPI = True
End Function

' Secant search on the PI tag so that the PROSPER rate at test IWHP equals the test rate.
' Steps are limited to x0.1 .. x10; the best point is kept. Only a converged PI is
' recorded (Prosper_Results CAL_*) and may be saved; otherwise the PI that was in
' PROSPER memory before the calibration is set back and the result says whether that worked.
' Returns a status message; failures are logged as errors, skips as warnings.
Private Function CalibrateOne(ByVal well As String) As String
    Dim wtype As String, piTag As String, rateTag As String, target As Variant, v As Variant
    Dim ok As Boolean, x0 As Double, x1 As Double, x2 As Double, f0 As Double, f1 As Double
    Dim xBest As Double, fBest As Double, piOrig As Double, haveOrig As Boolean
    Dim it As Long, maxIt As Long, tol As Double, msg As String, converged As Boolean, resOk As Boolean
    Dim note As String

    note = " [" & gInputsNote & "]"
    gCalOutcome = "": gCalPi = 0: gCalBefore = 0
    wtype = WellType(well)
    piTag = MapTag(Ctl(12), "PUSH", wtype)
    rateTag = MapTag(Ctl(13), "RESULT", wtype)
    If Len(piTag) = 0 Or Len(rateTag) = 0 Then
        msg = "Skipped: no active PI / rate tag for " & wtype & " wells in Prosper_Map"
        LogLine well, "CALIBRATE", "", "", "WARN: " & msg
        CalibrateOne = msg
        Exit Function
    End If
    target = GetField(SH_CAL, Ctl(11), well, ok)
    If Not ok Then
        CalibrateOne = CalFail(well, "No test rate (check calibration window / QC)") & note
        Exit Function
    End If
    If Not IsNum(target) Then
        CalibrateOne = CalFail(well, "Test rate is not a number") & note
        Exit Function
    End If
    If target <= 0 Then
        CalibrateOne = CalFail(well, "Test rate <= 0") & note
        Exit Function
    End If
    maxIt = CLng(CtlNum(15, 15))
    If maxIt < 2 Then maxIt = 2
    tol = CtlNum(14, 0.002)

    If Not ApplyMap("RUN", well) Then
        CalibrateOne = CalFail(well, "Run conditions missing or not set (test IWHP / temperature) - calibration not started") & note
        Exit Function
    End If

    ' PI in PROSPER memory now (after any push). It is needed to undo a failed calibration,
    ' so the calibration does not start without it.
    piOrig = DoGetNum(piTag, well, haveOrig)
    If Not haveOrig Then
        CalibrateOne = CalFail(well, "Current PI could not be read from PROSPER - calibration not started, nothing changed") & note
        Exit Function
    End If

    ' Starting PI: native calibrated value if available, otherwise the PROSPER value
    v = GetField(SH_CAL, "II_CAL", well, ok, True)
    If ok And IsNum(v) Then
        x0 = CDbl(v)
    Else
        x0 = piOrig
    End If
    If x0 <= 0 Then x0 = 1

    If Not EvalAtPI(well, piTag, rateTag, x0, target, f0) Then
        msg = CalFail(well, "PROSPER evaluation failed at start PI.")
        GoTo restore
    End If
    it = 1
    xBest = x0: fBest = f0
    x1 = x0: f1 = f0
    If Abs(f0) > tol Then
        ' First step: rate is roughly proportional to PI
        If (1 + f0) <= 0 Then
            x1 = x0 * 10
        Else
            x1 = x0 / (1 + f0)
        End If
        x1 = Clamp(x1, x0)
        Do
            If Not EvalAtPI(well, piTag, rateTag, x1, target, f1) Then
                msg = CalFail(well, "PROSPER evaluation failed during iteration " & it + 1 & ".")
                GoTo restore
            End If
            it = it + 1
            If Abs(f1) < Abs(fBest) Then xBest = x1: fBest = f1
            If Abs(f1) <= tol Or it >= maxIt Then Exit Do
            If Abs(f1 - f0) < 1E-12 Then Exit Do
            x2 = Clamp(x1 - f1 * (x1 - x0) / (f1 - f0), x1)
            x0 = x1: f0 = f1: x1 = x2
        Loop
    End If
    converged = (Abs(fBest) <= tol)

    If converged Then
        ' Leave PROSPER at the best point and read its results
        If xBest <> x1 Then
            If Not EvalAtPI(well, piTag, rateTag, xBest, target, fBest) Then
                msg = CalFail(well, "PROSPER evaluation failed at best PI.")
                GoTo restore
            End If
        End If
        SetField SH_RES, "ITER", well, it
        SetField SH_RES, "ERR", well, fBest
        resOk = ApplyMap("RESULT", well)
        If resOk Then
            ' Accepted: every required result is a number. Save (if allowed) first, then
            ' record the calibration with the model identity of the file as it now is.
            SetField SH_RES, "PR_PI", well, xBest
            MarkResult well
            msg = "Calibrated: PI = " & Format$(xBest, "0.000") & " in " & it & " runs; " & SaveIfAllowed(well, True)
            SetField SH_RES, "CAL_TIME", well, Now
            SetField SH_RES, "CAL_PI", well, xBest
            SetField SH_RES, "CAL_SIG", well, CalSigUsed(well)
            SetField SH_RES, "CAL_MODEL", well, ModelId(well, MapPrint())
            SetField SH_RES, "CAL_CHECK", well, "OK"
            gCalOutcome = "ACCEPTED": gCalPi = xBest: gCalBefore = piOrig
            CalibrateOne = msg & note
            Exit Function
        End If
        msg = CalFail(well, "PI converged at " & Format$(xBest, "0.000") & " (trial) but required results (rate / BHP) " & _
                      "were not read as numbers - calibration NOT accepted, nothing recorded or saved.")
        gCalOutcome = "NOT ACCEPTED"
        GoTo restore
    End If
    SetField SH_RES, "ITER", well, it
    SetField SH_RES, "ERR", well, fBest
    msg = CalFail(well, "NOT converged after " & it & " runs (best PI " & Format$(xBest, "0.000") & _
                  ", rate error " & Format$(fBest, "0.0%") & "). Check that the test rate is reachable at the test IWHP.")
    gCalOutcome = "NOT CONVERGED"
restore:
    If Len(gCalOutcome) = 0 Then gCalOutcome = "FAILED"
    gCalPi = xBest: gCalBefore = piOrig
    ' Undo the trial PI in PROSPER memory and read it back. The .Out file is never
    ' saved on this path, so it keeps the PI it had when it was opened (PI_FILE).
    ' Memory goes back to its pre-calibration state (after any push), not to PI_FILE,
    ' so it stays consistent with the inputs that are in memory.
    Dim xBack As Double, okBack As Boolean, fileNote As String
    v = GetField(SH_RES, "PI_FILE", well, ok, True)
    If ok And IsNum(v) Then
        fileNote = " The .Out file was not saved and still holds PI " & Format$(CDbl(v), "0.000") & "."
    Else
        fileNote = " The .Out file was not saved."
    End If
    If DoSet(piTag, piOrig, well) Then
        xBack = DoGetNum(piTag, well, okBack)
    End If
    If okBack And Abs(xBack - piOrig) <= 0.0001 * Application.Max(1, Abs(piOrig)) Then
        SetField SH_RES, "PR_PI", well, piOrig
        If RunCalc(well) Then
            If ApplyMap("RESULT", well) Then MarkResult well
        End If
        msg = msg & " PROSPER memory reset to the pre-calibration PI " & Format$(piOrig, "0.000") & " (read back OK)." & fileNote
    Else
        msg = msg & " WARNING: the pre-calibration PI " & Format$(piOrig, "0.000") & _
              " could not be set back and confirmed - PROSPER memory may hold a trial PI." & fileNote
        LogLine well, "CALIBRATE", piTag, piOrig, "Pre-calibration PI could not be set back and read back in PROSPER memory"
    End If
    CalibrateOne = msg & note
End Function

' Input signature recorded with an accepted calibration: Calibration!CAL_SIG_NOW with
' the input source that was really used (EXCEL = Excel inputs pushed, FILE = .Out inputs).
Private Function CalSigUsed(ByVal well As String) As String
    Dim ok As Boolean, sig As String, p As Long, i As Long
    sig = SafeStr(GetField(SH_CAL, "CAL_SIG_NOW", well, ok, True))
    For i = Len(sig) - 4 To 1 Step -1
        If Mid$(sig, i, 5) = "|SRC=" Then
            p = i
            Exit For
        End If
    Next i
    If p > 0 Then sig = Left$(sig, p - 1)
    CalSigUsed = sig & "|SRC=" & IIf(gInputsNote = "Excel inputs pushed", "EXCEL", "FILE")
End Function

'------------------------------------------------------------------------------
' Sheets whose columns are found by a grey key row (Date_Check, Calibration_History)
'------------------------------------------------------------------------------
' Row whose column A holds key (searched in the first 400 rows). 0 = not found.
Private Function KeyRowOf(ByVal ws As Worksheet, ByVal key As String) As Long
    Dim r As Long
    For r = 1 To 400
        If SafeStr(ws.Cells(r, 1).Value) = key Then
            KeyRowOf = r
            Exit Function
        End If
    Next r
End Function

Private Function ColOf(ByVal ws As Worksheet, ByVal kr As Long, ByVal key As String) As Long
    Dim c As Long
    For c = 1 To 60
        If SafeStr(ws.Cells(kr, c).Value) = key Then
            ColOf = c
            Exit Function
        End If
    Next c
    Err.Raise vbObjectError + 513, , "Column " & key & " not found on sheet " & ws.Name
End Function

' Adds one row to Calibration_History for the calibration that just ran.
Private Sub AddHistory(ByVal well As String, ByVal macro As String, ByVal msg As String)
    Dim ws As Worksheet, kr As Long, r As Long, p As Long, c As Long, ok As Boolean, sig As String, model As String
    Dim cW As Long, cR As Long, v As Variant
    If Len(gCalOutcome) = 0 Then Exit Sub               ' nothing was started (skipped, no test point, ...)
    If Not SheetExists(SH_HIST) Then
        LogLine well, "HISTORY", SH_HIST, "", "WARN: sheet not found - calibration not added to the history"
        Exit Sub
    End If
    Set ws = ThisWorkbook.Worksheets(SH_HIST)
    kr = KeyRowOf(ws, "H_TIME")
    If kr = 0 Then
        LogLine well, "HISTORY", SH_HIST, "", "WARN: key row H_TIME not found - calibration not added to the history"
        Exit Sub
    End If
    r = LastRow(ws, 1) + 1
    If r <= kr Then r = kr + 1
    If r > kr + 1 Then
        For c = 1 To 60                                 ' same number formats below the prepared rows
            If SafeStr(ws.Cells(kr, c).Value) = "" Then Exit For
            ws.Cells(r, c).NumberFormat = ws.Cells(kr + 1, c).NumberFormat
        Next c
    End If
    cW = ColOf(ws, kr, "H_WELL")
    cR = ColOf(ws, kr, "H_RESULT")
    For p = r - 1 To kr + 1 Step -1                     ' previous accepted calibration of this well
        If SafeStr(ws.Cells(p, cW).Value) = well And SafeStr(ws.Cells(p, cR).Value) = "ACCEPTED" Then Exit For
    Next p
    If p <= kr Then p = 0
    sig = CalSigUsed(well)
    model = ModelId(well, MapPrint())
    ws.Cells(r, ColOf(ws, kr, "H_TIME")).Value = Now
    ws.Cells(r, cW).Value = well
    ws.Cells(r, ColOf(ws, kr, "H_MACRO")).Value = macro
    ws.Cells(r, cR).Value = gCalOutcome
    If gCalPi > 0 Then ws.Cells(r, ColOf(ws, kr, "H_PI")).Value = gCalPi
    ws.Cells(r, ColOf(ws, kr, "H_BEFORE")).Value = gCalBefore
    HistCopy ws, kr, r, "H_NATIVE", SH_CAL, "II_CAL", well
    HistCopy ws, kr, r, "H_FROM", SH_WELLS, "CAL_START", well
    HistCopy ws, kr, r, "H_TO", SH_WELLS, "CAL_END", well
    HistCopy ws, kr, r, "H_RATE", SH_CAL, "TEST_RATE", well
    HistCopy ws, kr, r, "H_WHP", SH_CAL, "TEST_WHP", well
    HistCopy ws, kr, r, "H_ERR", SH_RES, "ERR", well
    HistCopy ws, kr, r, "H_ITER", SH_RES, "ITER", well
    ' Reservoir pressure and results only when they belong to this calibration
    If gInputsNote = "Excel inputs pushed" Then HistCopy ws, kr, r, "H_PRES", SH_WELLS, "PRES", well
    If gCalOutcome = "ACCEPTED" Then
        HistCopy ws, kr, r, "H_PR_RATE", SH_RES, "PR_RATE", well
        HistCopy ws, kr, r, "H_PR_BHP", SH_RES, "PR_BHP", well
        If p = 0 Then
            ws.Cells(r, ColOf(ws, kr, "H_INPUTS")).Value = "first accepted calibration"
        Else
            v = ws.Cells(p, ColOf(ws, kr, "H_PI")).Value
            If IsNum(v) Then
                If v > 0 Then ws.Cells(r, ColOf(ws, kr, "H_CHANGE")).Value = gCalPi / v - 1
            End If
            ws.Cells(r, ColOf(ws, kr, "H_INPUTS")).Value = InputChanges(SafeStr(ws.Cells(kr - 2, ColOf(ws, kr, "H_SIG")).Value), _
                    SafeStr(ws.Cells(p, ColOf(ws, kr, "H_SIG")).Value), sig, SafeStr(ws.Cells(p, ColOf(ws, kr, "H_MODEL")).Value), model)
        End If
    End If
    ws.Cells(r, ColOf(ws, kr, "H_SRC")).Value = IIf(gInputsNote = "Excel inputs pushed", "EXCEL", ".Out file")
    ws.Cells(r, ColOf(ws, kr, "H_SAVED")).Value = IIf(InStr(1, msg, "; saved (") > 0, "YES", "no")
    ws.Cells(r, ColOf(ws, kr, "H_NOTE")).Value = msg
    ws.Cells(r, ColOf(ws, kr, "H_SIG")).Value = sig
    ws.Cells(r, ColOf(ws, kr, "H_MODEL")).Value = model
    gCalOutcome = ""
End Sub

Private Sub HistCopy(ByVal ws As Worksheet, ByVal kr As Long, ByVal r As Long, ByVal hKey As String, _
                     ByVal sh As String, ByVal key As String, ByVal well As String)
    Dim v As Variant, ok As Boolean
    v = GetField(sh, key, well, ok, True)
    If ok Then ws.Cells(r, ColOf(ws, kr, hKey)).Value = v
End Sub

' "Reservoir pressure 1900 -> 1950; Tubing ID 3.958 -> 3.5" between two input signatures.
' names lists the parts of the signature in order; "-" = not a model input.
' When both calibrations ran on the .Out file's own inputs, the Excel inputs played no part:
' only the file itself is compared.
Private Function InputChanges(ByVal names As String, ByVal sigWas As String, ByVal sigNow As String, _
                              ByVal modelWas As String, ByVal modelNow As String) As String
    Dim nm As Variant, a As Variant, b As Variant, i As Long, t As String, ma As Variant, mb As Variant, bothFile As Boolean
    nm = Split(names, "|")
    a = Split(sigWas, "|")
    b = Split(sigNow, "|")
    If UBound(nm) < 1 Or UBound(a) <> UBound(nm) Or UBound(b) <> UBound(nm) Then
        InputChanges = "not comparable (input list changed)"
        Exit Function
    End If
    bothFile = (a(UBound(a)) = "SRC=FILE" And b(UBound(b)) = "SRC=FILE")
    For i = 0 To UBound(nm)
        If nm(i) <> "-" And a(i) <> b(i) And (Not bothFile Or Left$(a(i), 5) = "FILE=") Then
            If Len(t) > 0 Then t = t & "; "
            t = t & nm(i) & " " & SigPart(CStr(a(i))) & " -> " & SigPart(CStr(b(i)))
        End If
    Next i
    ma = Split(modelWas, "|")
    mb = Split(modelNow, "|")
    If UBound(ma) >= 2 And UBound(mb) >= 2 Then
        If bothFile And ma(0) = mb(0) And ma(1) <> mb(1) Then t = t & IIf(Len(t) > 0, "; ", "") & ".Out file edited outside the macros"
        If ma(2) <> mb(2) Then t = t & IIf(Len(t) > 0, "; ", "") & "Prosper_Map tags changed"
    End If
    If Len(t) = 0 Then t = "none"
    InputChanges = t
End Function

Private Function SigPart(ByVal s As String) As String
    If Left$(s, 5) = "FILE=" Then
        SigPart = FileNameOf(Mid$(s, 6))
    ElseIf Left$(s, 4) = "SRC=" Then
        SigPart = Mid$(s, 5)
    ElseIf Len(s) = 0 Then
        SigPart = "(blank)"
    Else
        SigPart = s
    End If
End Function

' Puts the valid calibrated PI back into PROSPER memory. A calibration that was not saved
' (well not APPROVED, or Control!C10 = N) is lost when the .Out file is reopened, so a run
' that should test the calibrated model has to set it again. Nothing is saved.
' True when there is nothing to set or the PI was set.
Private Function UseCalibratedPI(ByVal well As String) As Boolean
    Dim tag As String, v As Variant, ok As Boolean
    UseCalibratedPI = True
    tag = MapTag(Ctl(12), "PUSH", WellType(well))
    If Len(tag) = 0 Then Exit Function
    If SafeStr(GetField(SH_CAL, "PI_STATE", well, ok, True)) <> "CURRENT" Then Exit Function
    v = GetField(SH_CAL, "CAL_PI", well, ok, True)
    If ok And IsNum(v) Then UseCalibratedPI = DoSet(tag, v, well)
End Function

' "Push inputs" writes the Excel inputs over those in the file. A PI calibrated on the file's own
' inputs (Control!C21 = N) does not belong to them, so the native II goes in instead.
Private Function NativePiIfFileCal(ByVal well As String) As Boolean
    Dim tag As String, v As Variant, ok As Boolean
    NativePiIfFileCal = True
    If SafeStr(GetField(SH_CAL, "PI_STATE", well, ok, True)) <> "CURRENT" Then Exit Function
    If Right$(SafeStr(GetField(SH_RES, "CAL_SIG", well, ok, True)), 9) <> "|SRC=FILE" Then Exit Function
    tag = MapTag(Ctl(12), "PUSH", WellType(well))
    If Len(tag) = 0 Then Exit Function
    v = GetField(SH_CAL, "II_CAL", well, ok, True)
    If Not ok Or Not IsNum(v) Then Exit Function
    LogLine well, "PUSH", "PI", v, "WARN: the calibrated PI was found with the inputs in the .Out file, not with the Excel inputs - native II pushed, recalibrate"
    NativePiIfFileCal = DoSet(tag, v, well)
End Function

Private Function Clamp(ByVal x As Double, ByVal ref As Double) As Double
    If x < ref / 10 Then x = ref / 10
    If x > ref * 10 Then x = ref * 10
    Clamp = x
End Function

Private Function CalFail(ByVal well As String, ByVal msg As String) As String
    LogLine well, "CALIBRATE", "", "", msg
    CalFail = msg
End Function

Public Sub CalibratePI()
    Const T As String = "Calibrate PI"
    Dim w As Variant, msg As String
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    If Connect() Then
        For Each w In RunWells()
            If gAbort Then Exit For
            SetStatus T & ": " & w
            ClearRunResults CStr(w)
            If PrepareWell(CStr(w)) Then
                msg = CalibrateOne(CStr(w))
                WriteResult CStr(w), "CALIBRATE", msg
                AddHistory CStr(w), "Calibrate PI", msg
            Else
                WriteResult CStr(w), "CALIBRATE", PrepFailMsg()
            End If
        Next w
    End If
done:
    EndMacro T
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

Public Sub PushCalibrateAll()
    Const T As String = "Push + calibrate"
    Dim w As Variant, msg As String
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    If UCase$(Ctl(21)) <> "Y" Then
        ' the next macros would run on the inputs in the .Out file, so the new PI would count as OUTDATED at once
        LogLine "", "CALIBRATE", "Control!C21", Ctl(21), "Not started: Push + calibrate needs Control!C21 = Y. With C21 = N use 'Calibrate PI' (inputs of the .Out file)"
    ElseIf Connect() Then
        For Each w In RunWells()
            If gAbort Then Exit For
            SetStatus T & ": " & w
            ClearRunResults CStr(w)
            If Not WellApproved(CStr(w)) Then
                LogLine CStr(w), "PUSH", "", "", "WARN: Excel inputs not approved (Wells!APPROVED = N) - well skipped"
                WriteResult CStr(w), "PUSH+CALIBRATE", "Skipped: Excel inputs not approved (Wells!APPROVED = N). " & _
                            "'Calibrate PI' calibrates on the inputs in the .Out file without pushing."
            ElseIf OpenWell(CStr(w)) Then
                ReadFilePI CStr(w)
                If ApplyMap("PUSH", CStr(w)) Then
                    gInputsNote = "Excel inputs pushed"
                    msg = CalibrateOne(CStr(w))
                    WriteResult CStr(w), "PUSH+CALIBRATE", msg
                    AddHistory CStr(w), "Push + calibrate", msg
                Else
                    LogLine CStr(w), "PUSH", "", "", "Required inputs could not be pushed - calibration not started"
                    WriteResult CStr(w), "PUSH+CALIBRATE", "Stopped: required inputs could not be pushed - " & _
                                "calibration not started, file not saved, see Log"
                End If
            Else
                WriteResult CStr(w), "PUSH+CALIBRATE", "Could not open PROSPER file"
            End If
        Next w
    End If
done:
    EndMacro T
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

' Runs PROSPER for the selected well at each IWHP on Sensitivity!J2:N2 and
' writes rate / BHP next to the native operating points.
Public Sub WHPSensitivity()
    Const T As String = "WHP sensitivity"
    Dim ws As Worksheet, well As String, wtype As String, r As Long, hdrRow As Long
    Dim whpTag As String, rateTag As String, bhpTag As String, ok As Boolean
    Dim whp As Variant, i As Long, q As Double, b As Double, nOk As Long, okB As Boolean
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    Set ws = ThisWorkbook.Worksheets(SH_SENS)
    well = Ctl(18)
    wtype = WellType(well)
    whpTag = MapTag("IWHP", "RUN", wtype)
    rateTag = MapTag("RATE", "RESULT", wtype)
    bhpTag = MapTag("BHP", "RESULT", wtype)
    For r = 30 To 80
        If SafeStr(ws.Cells(r, 4).Value) = "IWHP (psig)" Then hdrRow = r: Exit For
    Next r
    If hdrRow = 0 Then
        LogLine well, "SENS", "", "", "Sensitivity operating-point table not found"
    ElseIf Len(whpTag) = 0 Or Len(rateTag) = 0 Then
        LogLine well, "SENS", "", "", "No active IWHP (RUN) or RATE (RESULT) tag in Prosper_Map"
    ElseIf Connect() Then
        ' Row above the table: H = well, J = run result, K = model signature at the run
        ' (the sheet compares K with the live signature in L and shows STALE when they differ).
        ws.Cells(hdrRow - 1, 8).Value = well
        ws.Cells(hdrRow - 1, 10).Value = "RUNNING"
        ws.Cells(hdrRow - 1, 11).Value = SafeStr(ws.Cells(hdrRow - 1, 12).Value)
        For i = 1 To 5
            ws.Cells(hdrRow + i, 7).ClearContents
            ws.Cells(hdrRow + i, 8).ClearContents
            ws.Cells(hdrRow + i, 10).Value = ws.Cells(hdrRow + i, 4).Value   ' IWHP cases of this run (also when it fails)
        Next i
        If Not PrepareWell(well) Then
            LogLine well, "SENS", "", "", PrepFailMsg()
            ws.Cells(hdrRow - 1, 10).Value = "FAILED (0/5): " & PrepFailMsg()
        ElseIf Not UseCalibratedPI(well) Then
            LogLine well, "SENS", "", "", "Calibrated PI could not be set - sensitivity stopped"
            ws.Cells(hdrRow - 1, 10).Value = "FAILED (0/5): calibrated PI could not be set - see Log"
        ElseIf Not ApplyMap("RUN", well, "IWHP") Then
            LogLine well, "SENS", "", "", "Run conditions other than IWHP (e.g. temperature) could not be set - sensitivity stopped"
            ws.Cells(hdrRow - 1, 10).Value = "FAILED (0/5): run conditions (temperature) could not be set - see Log"
        Else
            For i = 1 To 5
                If gAbort Then Exit For
                r = hdrRow + i
                whp = ws.Cells(r, 4).Value
                If IsNum(whp) Then
                    If DoSet(whpTag, whp, well) Then
                        If RunCalc(well) Then
                            q = DoGetNum(rateTag, well, ok)
                            If ok Then ws.Cells(r, 7).Value = q
                            okB = True
                            If Len(bhpTag) > 0 Then
                                b = DoGetNum(bhpTag, well, okB)
                                If okB Then ws.Cells(r, 8).Value = b
                            End If
                            If ok And okB Then nOk = nOk + 1
                        End If
                    End If
                Else
                    LogLine well, "SENS", "", whp, "IWHP case is not a number - not calculated"
                End If
            Next i
            If nOk = 5 Then
                ws.Cells(hdrRow - 1, 10).Value = "COMPLETE (5/5)"
            ElseIf nOk = 0 Then
                ws.Cells(hdrRow - 1, 10).Value = "FAILED (0/5) - see Log"
            Else
                ws.Cells(hdrRow - 1, 10).Value = "PARTIAL (" & nOk & "/5) - see Log"
            End If
        End If
    End If
done:
    EndMacro T & " (" & well & ")"
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

' Runs PROSPER with the calibrated PI held fixed at the measured IWHP of every window on
' Date_Check, for the wells with RUN = Y. Rate and BHP are written next to the measured and
' native values; the sheet does the comparison. Nothing is saved.
Public Sub RunOtherDates()
    Const T As String = "PROSPER at other dates"
    Dim ws As Worksheet, w As Variant, well As String, wtype As String, kW As Long, kP As Long, r As Long, wr As Long
    Dim whpTag As String, rateTag As String, bhpTag As String, piTag As String, stopMsg As String
    Dim cWell As Long, cRun As Long, cUsed As Long, cQ As Long, cB As Long, cWhp As Long, cRate As Long
    Dim whp As Variant, q As Double, b As Double, x As Double, ok As Boolean, okB As Boolean, n As Long, nOk As Long, lastR As Long
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    Set ws = ThisWorkbook.Worksheets(SH_DATES)
    kW = KeyRowOf(ws, "DC_WELL")
    kP = KeyRowOf(ws, "PT_WELL")
    If kW = 0 Or kP = 0 Then
        LogLine "", "DATES", SH_DATES, "", "Key rows DC_WELL / PT_WELL not found in column A"
    ElseIf Connect() Then
        cWell = ColOf(ws, kP, "PT_WELL"): cRun = ColOf(ws, kP, "PT_RUN"): cUsed = ColOf(ws, kP, "PT_USED")
        cQ = ColOf(ws, kP, "PT_PR_RATE"): cB = ColOf(ws, kP, "PT_PR_BHP")
        cWhp = ColOf(ws, kP, "PT_WHP"): cRate = ColOf(ws, kP, "PT_RATE")
        lastR = kP
        Do While Len(SafeStr(ws.Cells(lastR + 1, ColOf(ws, kP, "PT_NO")).Value)) > 0
            lastR = lastR + 1
        Loop
        For Each w In RunWells()
            If gAbort Then Exit For
            well = CStr(w)
            SetStatus T & ": " & well
            wr = 0
            For r = kW + 1 To kP - 1
                If SafeStr(ws.Cells(r, 1).Value) = well Then
                    wr = r
                    Exit For
                End If
            Next r
            If wr = 0 Then
                LogLine well, "DATES", SH_DATES, "", "WARN: well not on Date_Check - skipped"
            Else
                ' clear the last run of this well; the signature ties the new one to the model as it is now
                ws.Cells(wr, ColOf(ws, kW, "DC_PI")).ClearContents
                ws.Cells(wr, ColOf(ws, kW, "DC_NOTE")).Value = "running"
                ws.Cells(wr, ColOf(ws, kW, "DC_TIME")).Value = Now
                ws.Cells(wr, ColOf(ws, kW, "DC_SIG")).Value = SafeStr(ws.Cells(wr, ColOf(ws, kW, "DC_SIGNOW")).Value)
                n = 0: nOk = 0: stopMsg = ""
                wtype = WellType(well)
                whpTag = MapTag("IWHP", "RUN", wtype)
                rateTag = MapTag("RATE", "RESULT", wtype)
                bhpTag = MapTag("BHP", "RESULT", wtype)
                piTag = MapTag(Ctl(12), "PUSH", wtype)
                If Len(whpTag) = 0 Or Len(rateTag) = 0 Then
                    stopMsg = "no active IWHP (RUN) or RATE (RESULT) tag in Prosper_Map"
                ElseIf Not PrepareWell(well) Then
                    stopMsg = PrepFailMsg()
                ElseIf Not UseCalibratedPI(well) Then
                    stopMsg = "calibrated PI could not be set"
                ElseIf Not ApplyMap("RUN", well, "IWHP") Then
                    stopMsg = "run conditions other than IWHP (temperature) could not be set"
                ElseIf Len(piTag) > 0 Then
                    x = DoGetNum(piTag, well, ok)
                    If ok Then ws.Cells(wr, ColOf(ws, kW, "DC_PI")).Value = x
                End If
                If Len(stopMsg) > 0 Then LogLine well, "DATES", "", "", "Stopped: " & stopMsg
                For r = kP + 1 To lastR
                    If SafeStr(ws.Cells(r, cWell).Value) = well Then
                        ws.Cells(r, cQ).ClearContents
                        ws.Cells(r, cB).ClearContents
                        ws.Cells(r, cRun).ClearContents
                        ws.Cells(r, cUsed).ClearContents
                        whp = ws.Cells(r, cWhp).Value
                        If IsNum(whp) And IsNum(ws.Cells(r, cRate).Value) Then
                            n = n + 1
                            ws.Cells(r, cUsed).Value = whp
                            ws.Cells(r, cRun).Value = "FAILED"
                            If Len(stopMsg) = 0 And Not gAbort Then
                                If DoSet(whpTag, whp, well) Then
                                    If RunCalc(well) Then
                                        q = DoGetNum(rateTag, well, ok)
                                        okB = True
                                        If Len(bhpTag) > 0 Then b = DoGetNum(bhpTag, well, okB)
                                        If ok And okB Then
                                            ws.Cells(r, cQ).Value = q
                                            If Len(bhpTag) > 0 Then ws.Cells(r, cB).Value = b
                                            ws.Cells(r, cRun).Value = "OK"
                                            nOk = nOk + 1
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    End If
                Next r
                If Len(stopMsg) > 0 Then
                    ws.Cells(wr, ColOf(ws, kW, "DC_NOTE")).Value = "Stopped: " & stopMsg
                Else
                    ws.Cells(wr, ColOf(ws, kW, "DC_NOTE")).Value = nOk & " of " & n & " windows run"
                End If
            End If
        Next w
    End If
done:
    EndMacro T
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

' Runs PROSPER at the measured IWHP and temperature of every step of the step-rate tests of
' the wells with RUN = Y (SRIT_Analysis!B8: LATEST usable test per well, or ALL).
' Pass 1 uses today's model (calibrated PI when valid). Pass 2 uses the II and the reservoir
' pressure of the test. Afterwards both values are put back and read back. Nothing is saved.
Public Sub RunSRIT()
    Const T As String = "SRIT in PROSPER"
    Dim sa As Worksheet, sd As Worksheet, w As Variant, well As String, wtype As String, kT As Long, kD As Long
    Dim r As Long, lastD As Long, nT As Long, i As Long, tests() As Long, allTests As Boolean, stopMsg As String
    Dim cII As Long, cP As Long, cRun As Long, piTag As String, prTag As String
    Dim pi0 As Double, p0 As Double, ok As Boolean, n1 As Long, n2 As Long, m As Long, note As String, nAll As Long
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    Set sa = ThisWorkbook.Worksheets(SH_SA)
    Set sd = ThisWorkbook.Worksheets(SH_SD)
    kT = KeyRowOf(sa, "ST_WELL")
    kD = KeyRowOf(sd, "SD_WELL")
    allTests = (UCase$(SafeStr(sa.Range("B8").Value)) = "ALL")
    If kT = 0 Or kD = 0 Then
        LogLine "", "SRIT", SH_SA, "", "Key rows ST_WELL / SD_WELL not found in column A"
    ElseIf Connect() Then
        cII = ColOf(sa, kT, "ST_II"): cP = ColOf(sa, kT, "ST_PRES"): cRun = ColOf(sa, kT, "ST_RUN")
        lastD = LastRow(sd, 1)
        For Each w In RunWells()
            If gAbort Then Exit For
            well = CStr(w)
            ' the tests to run for this well
            nT = 0
            ReDim tests(0 To 0)
            r = kT + 1
            Do While Len(SafeStr(sa.Cells(r, ColOf(sa, kT, "ST_NO")).Value)) > 0
                If SafeStr(sa.Cells(r, 1).Value) = well And IsNum(sa.Cells(r, cII).Value) Then
                    If allTests Or SafeStr(sa.Cells(r, ColOf(sa, kT, "ST_LATEST")).Value) = "YES" Then
                        nT = nT + 1
                        ReDim Preserve tests(0 To nT)
                        tests(nT) = r
                    End If
                End If
                r = r + 1
            Loop
            If nT > 0 Then
                SetStatus T & ": " & well & " (" & nT & " test(s))"
                stopMsg = ""
                wtype = WellType(well)
                piTag = MapTag(Ctl(12), "PUSH", wtype)
                prTag = MapTag("PRES", "PUSH", wtype)
                If Len(piTag) = 0 Or Len(prTag) = 0 Or Len(MapTag("IWHP", "RUN", wtype)) = 0 Or Len(MapTag("RATE", "RESULT", wtype)) = 0 Then
                    stopMsg = "no active PI, PRES, IWHP or RATE tag in Prosper_Map"
                ElseIf Not PrepareWell(well) Then
                    stopMsg = PrepFailMsg()
                ElseIf Not UseCalibratedPI(well) Then
                    stopMsg = "calibrated PI could not be set"
                ElseIf Not ApplyMap("RUN", well, "IWHP") Then
                    stopMsg = "run conditions other than IWHP (temperature) could not be set"
                Else
                    pi0 = DoGetNum(piTag, well, ok)
                    If ok Then p0 = DoGetNum(prTag, well, ok)
                    If Not ok Then stopMsg = "PI and reservoir pressure in PROSPER could not be read, so they could not be put back"
                End If
                If Len(stopMsg) > 0 Then LogLine well, "SRIT", "", "", "Stopped: " & stopMsg
                For i = 1 To nT
                    r = tests(i)
                    sa.Cells(r, ColOf(sa, kT, "ST_SIG")).Value = SafeStr(sa.Cells(r, ColOf(sa, kT, "ST_SIGNOW")).Value)
                    sa.Cells(r, ColOf(sa, kT, "ST_TIME")).Value = Now
                    sa.Cells(r, ColOf(sa, kT, "ST_PI")).ClearContents
                    If Len(stopMsg) > 0 Then
                        sa.Cells(r, cRun).Value = "Stopped: " & stopMsg
                    Else
                        sa.Cells(r, ColOf(sa, kT, "ST_PI")).Value = pi0
                        n1 = SritPass(sd, kD, lastD, well, wtype, CLng(sa.Cells(r, ColOf(sa, kT, "ST_NO")).Value), "SD_Q_NOW", "SD_B_NOW", True, m)
                        n2 = 0
                        If DoSet(piTag, sa.Cells(r, cII).Value, well) Then
                            If DoSet(prTag, sa.Cells(r, cP).Value, well) Then
                                n2 = SritPass(sd, kD, lastD, well, wtype, CLng(sa.Cells(r, ColOf(sa, kT, "ST_NO")).Value), "SD_Q_SRIT", "SD_B_SRIT", False, m)
                            End If
                        End If
                        note = n1 & " of " & m & " steps, today's model; " & n2 & " of " & m & ", SRIT model"
                        If n1 = 0 And n2 = 0 Then note = "Stopped: no step could be calculated - see Log"
                        ' today's model back into PROSPER memory, confirmed by reading it
                        If Not (PutBack(piTag, pi0, well) And PutBack(prTag, p0, well)) Then
                            LogLine well, "SRIT", piTag, pi0, "PI / reservoir pressure could not be put back - PROSPER memory holds the SRIT values"
                            stopMsg = "PI / reservoir pressure could not be put back in PROSPER memory (nothing was saved)"
                            note = "Stopped: " & stopMsg
                        End If
                        sa.Cells(r, cRun).Value = note
                    End If
                    If gAbort Then Exit For
                Next i
                nAll = nAll + nT
            End If
        Next w
        If nAll = 0 Then LogLine "", "SRIT", SH_SA, "", "WARN: no usable step-rate test for the wells with Run = Y - nothing calculated"
    End If
done:
    EndMacro T
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

' Injection temperature of a step; empty = the temperature on Wells, as in the sheet formulas
' (without this PROSPER would keep the temperature of the step before).
Private Function StepTemp(ByVal v As Variant, ByVal well As String) As Variant
    Dim ok As Boolean
    If IsNum(v) Then StepTemp = v Else StepTemp = GetField(SH_CAL, "TEST_WHT", well, ok, True)
End Function

' One pass over the usable steps of a test with the model now in PROSPER memory.
' Returns the number of steps calculated; m = number of usable steps.
Private Function SritPass(ByVal sd As Worksheet, ByVal kD As Long, ByVal lastD As Long, ByVal well As String, ByVal wtype As String, _
                          ByVal testNo As Long, ByVal qKey As String, ByVal bKey As String, ByVal first As Boolean, ByRef m As Long) As Long
    Dim r As Long, cT As Long, cS As Long, cW As Long, cH As Long, cQ As Long, cB As Long, cU As Long
    Dim whp As Variant, wht As Variant, whpTag As String, whtTag As String, rateTag As String, bhpTag As String
    Dim q As Double, b As Double, ok As Boolean, okB As Boolean, okT As Boolean, st As String
    whpTag = MapTag("IWHP", "RUN", wtype)
    whtTag = MapTag("WHT", "RUN", wtype)
    rateTag = MapTag("RATE", "RESULT", wtype)
    bhpTag = MapTag("BHP", "RESULT", wtype)
    cT = ColOf(sd, kD, "SD_TEST"): cS = ColOf(sd, kD, "SD_STATUS"): cW = ColOf(sd, kD, "SD_WHP"): cH = ColOf(sd, kD, "SD_WHT")
    cQ = ColOf(sd, kD, qKey): cB = ColOf(sd, kD, bKey): cU = ColOf(sd, kD, "SD_USED")
    m = 0
    For r = kD + 1 To lastD
        If IsNum(sd.Cells(r, cT).Value) Then
            If sd.Cells(r, cT).Value = testNo Then
                sd.Cells(r, cQ).ClearContents
                sd.Cells(r, cB).ClearContents
                If first Then sd.Cells(r, cU).ClearContents
                st = SafeStr(sd.Cells(r, cS).Value)
                whp = sd.Cells(r, cW).Value
                If (st = "fit" Or st = "above fracture") And IsNum(whp) And Not gAbort Then
                    m = m + 1
                    wht = StepTemp(sd.Cells(r, cH).Value, well)
                    okT = True
                    If Len(whtTag) > 0 And IsNum(wht) Then okT = DoSet(whtTag, wht, well)
                    If okT Then
                        If DoSet(whpTag, whp, well) Then
                            If RunCalc(well) Then
                                q = DoGetNum(rateTag, well, ok)
                                okB = True
                                If Len(bhpTag) > 0 Then b = DoGetNum(bhpTag, well, okB)
                                If ok And okB Then
                                    sd.Cells(r, cQ).Value = q
                                    If Len(bhpTag) > 0 Then sd.Cells(r, cB).Value = b
                                    sd.Cells(r, cU).Value = whp
                                    SritPass = SritPass + 1
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next r
End Function

' For every well with RUN = Y and typed limits: the highest IWHP at which PROSPER stays within
' the maximum IWHP, the allowed BHP and the rate limit. Pass 1 uses today's model, pass 2 (water
' injectors with something to gain on Stimulation) the PI after the job. The PI is put back
' and read back. Nothing is saved.
Public Sub RunLimits()
    Const T As String = "Limits in PROSPER"
    Dim wl As Worksheet, ws As Worksheet, w As Variant, well As String, wtype As String, kO As Long, kS As Long, r As Long, rs As Long
    Dim hMax As Variant, gLim As Variant, qLim As Variant, ratio As Variant, whpTag As String, rateTag As String, bhpTag As String, piTag As String
    Dim q As Double, b As Double, h As Double, pi0 As Double, by As String, msg As String, stopMsg As String, ok As Boolean, nRun As Long
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    Set wl = ThisWorkbook.Worksheets(SH_OL)
    Set ws = ThisWorkbook.Worksheets(SH_SM)
    kO = KeyRowOf(wl, "OL_WELL")
    kS = KeyRowOf(ws, "SM_WELL")
    If kO = 0 Or kS = 0 Then
        LogLine "", "LIMITS", SH_OL, "", "Key rows OL_WELL / SM_WELL not found in column A"
    ElseIf Connect() Then
        For Each w In RunWells()
            If gAbort Then Exit For
            well = CStr(w)
            r = RowOfWell(wl, kO, well)
            rs = RowOfWell(ws, kS, well)
            If r > 0 Then ClearLimitRun wl, r, kO, "OL_PH,OL_PQ,OL_PB,OL_PBY,OL_RUN,OL_TIME,OL_SIG"
            If rs > 0 Then ClearLimitRun ws, rs, kS, "SM_PH,SM_PQ,SM_RUN,SM_TIME,SM_SIG"
            If r = 0 Then
                LogLine well, "LIMITS", SH_OL, "", "WARN: well not on Operating_Limits - skipped"
            Else
                hMax = wl.Cells(r, ColOf(wl, kO, "OL_HLIM")).Value
                gLim = wl.Cells(r, ColOf(wl, kO, "OL_GLIM")).Value
                qLim = wl.Cells(r, ColOf(wl, kO, "OL_QLIM")).Value
                If Not (IsNum(hMax) And IsNum(gLim)) Then
                    LogLine well, "LIMITS", SH_OL, "", "WARN: fracture gradient or maximum IWHP not typed - skipped"
                Else
                    SetStatus T & ": " & well
                    nRun = nRun + 1
                    stopMsg = ""
                    wtype = WellType(well)
                    whpTag = MapTag("IWHP", "RUN", wtype)
                    rateTag = MapTag("RATE", "RESULT", wtype)
                    bhpTag = MapTag("BHP", "RESULT", wtype)
                    piTag = MapTag(Ctl(12), "PUSH", wtype)
                    wl.Cells(r, ColOf(wl, kO, "OL_SIG")).Value = SafeStr(wl.Cells(r, ColOf(wl, kO, "OL_SIGNOW")).Value)
                    wl.Cells(r, ColOf(wl, kO, "OL_TIME")).Value = Now
                    wl.Cells(r, ColOf(wl, kO, "OL_RUN")).Value = "Stopped: run not finished"
                    If Len(whpTag) = 0 Or Len(rateTag) = 0 Or Len(bhpTag) = 0 Then
                        stopMsg = "no active IWHP, RATE or BHP tag in Prosper_Map"
                    ElseIf Not PrepareWell(well) Then
                        stopMsg = PrepFailMsg()
                    ElseIf Not UseCalibratedPI(well) Then
                        stopMsg = "calibrated PI could not be set"
                    ElseIf Not ApplyMap("RUN", well, "IWHP") Then
                        stopMsg = "run conditions other than IWHP (temperature) could not be set"
                    ElseIf Not FindAllowed(well, whpTag, rateTag, bhpTag, wl.Cells(r, ColOf(wl, kO, "OL_H")).Value, CDbl(hMax), CDbl(gLim), qLim, h, q, b, by, msg) Then
                        stopMsg = msg
                    End If
                    If Len(stopMsg) > 0 Then
                        LogLine well, "LIMITS", "", "", "Stopped: " & stopMsg
                        msg = "Stopped: " & stopMsg
                    Else
                        If by = "rate" Then by = RateLimitName(wl, r, kO, qLim)
                        wl.Cells(r, ColOf(wl, kO, "OL_PH")).Value = h
                        wl.Cells(r, ColOf(wl, kO, "OL_PQ")).Value = q
                        wl.Cells(r, ColOf(wl, kO, "OL_PB")).Value = b
                        wl.Cells(r, ColOf(wl, kO, "OL_PBY")).Value = by
                    End If
                    wl.Cells(r, ColOf(wl, kO, "OL_RUN")).Value = msg
                    ' pass 2: the PI after the job
                    If rs > 0 And Not gAbort Then
                        ratio = ws.Cells(rs, ColOf(ws, kS, "SM_R")).Value
                        ok = IsNum(ratio)
                        If ok Then ok = (ratio > 1)
                        If ok Then
                            ws.Cells(rs, ColOf(ws, kS, "SM_SIG")).Value = SafeStr(ws.Cells(rs, ColOf(ws, kS, "SM_SIGNOW")).Value)
                            ws.Cells(rs, ColOf(ws, kS, "SM_TIME")).Value = Now
                            If Len(stopMsg) > 0 Then
                                msg = "Stopped: " & stopMsg
                            ElseIf Len(piTag) = 0 Then
                                msg = "Stopped: no active PI tag in Prosper_Map"
                            Else
                                pi0 = DoGetNum(piTag, well, ok)
                                If Not ok Then
                                    msg = "Stopped: PI in PROSPER could not be read, so it could not be put back"
                                ElseIf Not DoSet(piTag, pi0 * ratio, well) Then
                                    msg = "Stopped: PI after the job could not be set"
                                ElseIf FindAllowed(well, whpTag, rateTag, bhpTag, h, CDbl(hMax), CDbl(gLim), qLim, h, q, b, by, msg) Then
                                    ws.Cells(rs, ColOf(ws, kS, "SM_PH")).Value = h
                                    ws.Cells(rs, ColOf(ws, kS, "SM_PQ")).Value = q
                                Else
                                    msg = "Stopped: " & msg
                                End If
                                If ok Then
                                    If Not PutBack(piTag, pi0, well) Then
                                        LogLine well, "LIMITS", piTag, pi0, "PI could not be put back - PROSPER memory holds the PI after the job"
                                        ws.Cells(rs, ColOf(ws, kS, "SM_PH")).ClearContents
                                        ws.Cells(rs, ColOf(ws, kS, "SM_PQ")).ClearContents
                                        msg = "Stopped: PI could not be put back in PROSPER memory (nothing was saved)"
                                    End If
                                End If
                            End If
                            ws.Cells(rs, ColOf(ws, kS, "SM_RUN")).Value = msg
                        End If
                    End If
                End If
            End If
        Next w
        If nRun = 0 And Not gAbort Then LogLine "", "LIMITS", SH_OL, "", "WARN: no well with RUN = Y has both limits typed - nothing to run"
    End If
done:
    EndMacro T
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

' Highest IWHP (up to hMax) at which PROSPER keeps BHP <= gLim and rate <= qLim, with the model now in memory.
' Only points that were calculated and respect every limit are returned, so the answer is never above a limit.
Private Function FindAllowed(ByVal well As String, ByVal whpTag As String, ByVal rateTag As String, ByVal bhpTag As String, ByVal hStart As Variant, _
                             ByVal hMax As Double, ByVal gLim As Double, ByVal qLim As Variant, ByRef h As Double, ByRef q As Double, ByRef b As Double, _
                             ByRef by As String, ByRef msg As String) As Boolean
    Dim lo As Double, hi As Double, vLo As Double, vHi As Double, x As Double, qx As Double, bx As Double, v As Double, i As Long, n As Long, f As Double
    n = 1
    If Not LimitPoint(well, whpTag, rateTag, bhpTag, hMax, gLim, qLim, q, b, v, by) Then
        msg = "no PROSPER result at the maximum IWHP - see Log"
        Exit Function
    End If
    If v <= 0 Then
        h = hMax
        by = "maximum IWHP"
        msg = n & " calculation(s)"
        FindAllowed = True
        Exit Function
    End If
    hi = hMax: vHi = v
    ' a lower IWHP that respects the limits
    lo = hMax / 2
    If IsNum(hStart) Then
        If hStart > 0 And hStart < hMax Then lo = hStart
    End If
    Do
        n = n + 1
        If Not LimitPoint(well, whpTag, rateTag, bhpTag, lo, gLim, qLim, qx, bx, v, by) Then
            msg = "no PROSPER result at IWHP " & Format$(lo, "0") & " - see Log"
            Exit Function
        End If
        If v <= 0 Then Exit Do
        hi = lo: vHi = v
        If lo <= 0 Then
            msg = "above the limits even without wellhead pressure"
            Exit Function
        End If
        lo = lo - 150
        If lo < 0 Then lo = 0
    Loop
    vLo = v: h = lo: q = qx: b = bx
    ' close in from both sides; each new point lies on the straight line between them, slightly on the safe side
    For i = 1 To 15
        If hi - lo <= 0.5 Or vLo >= -0.5 Then Exit For
        f = (-vLo - 0.2) / (vHi - vLo)
        If f < 0.02 Then f = 0.02
        If f > 0.98 Then f = 0.98
        If i Mod 4 = 0 Then f = 0.5
        x = lo + f * (hi - lo)
        n = n + 1
        If Not LimitPoint(well, whpTag, rateTag, bhpTag, x, gLim, qLim, qx, bx, v, by) Then
            msg = "no PROSPER result at IWHP " & Format$(x, "0") & " - see Log"
            Exit Function
        End If
        If v <= 0 Then
            lo = x: vLo = v
            h = x: q = qx: b = bx
        Else
            hi = x: vHi = v
        End If
    Next i
    msg = n & " calculation(s)"
    FindAllowed = True
End Function

' One PROSPER point. v = distance above the nearest limit: psi for the BHP, 0.1 % for the rate; negative = within both.
Private Function LimitPoint(ByVal well As String, ByVal whpTag As String, ByVal rateTag As String, ByVal bhpTag As String, ByVal h As Double, _
                            ByVal gLim As Double, ByVal qLim As Variant, ByRef q As Double, ByRef b As Double, ByRef v As Double, ByRef by As String) As Boolean
    Dim ok As Boolean, okB As Boolean, vq As Double, hasQ As Boolean
    If gAbort Then Exit Function
    If Not DoSet(whpTag, h, well) Then Exit Function
    If Not RunCalc(well) Then Exit Function
    q = DoGetNum(rateTag, well, ok)
    b = DoGetNum(bhpTag, well, okB)
    If Not (ok And okB) Then Exit Function
    v = b - gLim
    by = "fracture"
    hasQ = IsNum(qLim)
    If hasQ Then hasQ = (qLim > 0)
    If hasQ Then
        vq = (q / qLim - 1) * 1000
        If vq > v Then
            v = vq
            by = "rate"
        End If
    End If
    LimitPoint = True
End Function

Private Function RateLimitName(ByVal wl As Worksheet, ByVal r As Long, ByVal kO As Long, ByVal qLim As Variant) As String
    Dim x As Variant
    RateLimitName = "velocity"
    x = wl.Cells(r, ColOf(wl, kO, "OL_QMAX")).Value
    If IsNum(x) Then
        If Abs(x - qLim) < 0.000001 Then RateLimitName = "maximum rate"
    End If
End Function

' For every water injector with RUN = Y and a friction match: the BHP PROSPER calculates at the measured rate
' and IWHP of each gauge step (Friction_Match!C7: LATEST test or ALL), with the roughness now in PROSPER and
' with the roughness that fits. Tubing friction does not depend on the reservoir, so a low reservoir pressure and
' the PI that gives the measured rate are used meanwhile. All three are put back and read back. Nothing is saved.
Public Sub RunFriction()
    Const T As String = "Friction in PROSPER"
    Dim wf As Worksheet, sd As Worksheet, w As Variant, well As String, wtype As String, kF As Long, kD As Long, r As Long, i As Long, n As Long, lastD As Long
    Dim cX As Long, cN As Long, cT As Long, cP As Long, steps() As Long, tLast As Double, allTests As Boolean, use As Boolean, pass As Long, nRun As Long
    Dim piTag As String, prTag As String, rgTag As String, pi0 As Double, p0 As Double, rg0 As Double, pLow As Double, b As Double, ok As Boolean
    Dim rgFit As Variant, rgNow As Variant, msg As String, stopMsg As String, res() As Double, col As Long
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    Set wf = ThisWorkbook.Worksheets(SH_FM)
    Set sd = ThisWorkbook.Worksheets(SH_SD)
    kF = KeyRowOf(wf, "FM_WELL")
    kD = KeyRowOf(sd, "SD_WELL")
    allTests = (UCase$(SafeStr(wf.Range("C7").Value)) = "ALL")
    If kF = 0 Or kD = 0 Then
        LogLine "", "FRICTION", SH_FM, "", "Key rows FM_WELL / SD_WELL not found in column A"
    ElseIf Connect() Then
        cX = ColOf(sd, kD, "SD_FX"): cN = ColOf(sd, kD, "SD_FN"): cT = ColOf(sd, kD, "SD_DATE"): cP = ColOf(sd, kD, "SD_PWF")
        lastD = LastRow(sd, 1)
        For Each w In RunWells()
            If gAbort Then Exit For
            well = CStr(w)
            r = RowOfWell(wf, kF, well)
            If r > 0 Then
                ClearLimitRun wf, r, kF, "FM_RUN,FM_TIME,FM_SIG"
                ' the gauge steps to run: tests with at least two gauge points, latest date or all
                tLast = 0
                For i = kD + 1 To lastD
                    If SafeStr(sd.Cells(i, 1).Value) = well Then
                        ClearLimitRun sd, i, kD, "SD_FB0,SD_FB1"
                        If FrictionStep(sd, i, cX, cN) Then
                            If CDbl(sd.Cells(i, cT).Value) > tLast Then tLast = CDbl(sd.Cells(i, cT).Value)
                        End If
                    End If
                Next i
                n = 0
                pLow = 1000000
                ReDim steps(0 To 0)
                For i = kD + 1 To lastD
                    use = (SafeStr(sd.Cells(i, 1).Value) = well)
                    If use Then use = FrictionStep(sd, i, cX, cN)
                    If use And Not allTests Then use = (CDbl(sd.Cells(i, cT).Value) = tLast)
                    If use Then
                        n = n + 1
                        ReDim Preserve steps(0 To n)
                        steps(n) = i
                        If sd.Cells(i, cP).Value < pLow Then pLow = sd.Cells(i, cP).Value
                    End If
                Next i
                If n > 0 And IsNum(wf.Cells(r, ColOf(wf, kF, "FM_F")).Value) Then
                    SetStatus T & ": " & well & " (" & n & " step(s))"
                    nRun = nRun + 1
                    stopMsg = ""
                    msg = ""
                    ReDim res(1 To 2, 1 To n)
                    wtype = WellType(well)
                    piTag = MapTag(Ctl(12), "PUSH", wtype)
                    prTag = MapTag("PRES", "PUSH", wtype)
                    rgTag = MapTag("TBG_ROUGH", "PUSH", wtype)
                    rgFit = wf.Cells(r, ColOf(wf, kF, "FM_E1")).Value
                    rgNow = wf.Cells(r, ColOf(wf, kF, "FM_E0")).Value
                    wf.Cells(r, ColOf(wf, kF, "FM_SIG")).Value = SafeStr(wf.Cells(r, ColOf(wf, kF, "FM_SIGNOW")).Value)
                    wf.Cells(r, ColOf(wf, kF, "FM_TIME")).Value = Now
                    wf.Cells(r, ColOf(wf, kF, "FM_RUN")).Value = "Stopped: run not finished"
                    If Len(piTag) = 0 Or Len(prTag) = 0 Or Len(rgTag) = 0 Or Len(MapTag("IWHP", "RUN", wtype)) = 0 _
                       Or Len(MapTag("RATE", "RESULT", wtype)) = 0 Or Len(MapTag("BHP", "RESULT", wtype)) = 0 Then
                        stopMsg = "no active PI, PRES, TBG_ROUGH, IWHP, RATE or BHP tag in Prosper_Map"
                    ElseIf Not PrepareWell(well) Then
                        stopMsg = PrepFailMsg()
                    ElseIf Not ApplyMap("RUN", well, "IWHP") Then
                        stopMsg = "run conditions other than IWHP (temperature) could not be set"
                    Else
                        pi0 = DoGetNum(piTag, well, ok)
                        If ok Then p0 = DoGetNum(prTag, well, ok)
                        If ok Then rg0 = DoGetNum(rgTag, well, ok)
                        If Not ok Then
                            stopMsg = "PI, reservoir pressure and roughness in PROSPER could not be read, so they could not be put back"
                        Else
                            pLow = pLow - 500
                            If pLow < 0 Then pLow = 0
                            If Not DoSet(prTag, pLow, well) Then stopMsg = "a value could not be set - see Log"
                            For pass = 1 To 2
                                If Len(stopMsg) = 0 And pass = 2 Then
                                    If Not IsNum(rgFit) Then Exit For
                                    If Not DoSet(rgTag, rgFit, well) Then stopMsg = "the roughness that fits could not be set"
                                End If
                                If Len(stopMsg) > 0 Or gAbort Then Exit For
                                For i = 1 To n
                                    If Not BhpAtRate(sd, kD, steps(i), well, wtype, piTag, pLow, b) Then
                                        stopMsg = "no PROSPER result at " & Format$(sd.Cells(steps(i), ColOf(sd, kD, "SD_RATE")).Value, "0") & " bbl/d - see Log"
                                        Exit For
                                    End If
                                    res(pass, i) = b
                                Next i
                            Next pass
                            If gAbort And Len(stopMsg) = 0 Then stopMsg = "run was interrupted"
                            ' the model as it was, confirmed by reading it
                            ok = PutBack(piTag, pi0, well)
                            If Not PutBack(prTag, p0, well) Then ok = False
                            If Not PutBack(rgTag, rg0, well) Then ok = False
                            If Not ok Then stopMsg = "PI, reservoir pressure or roughness could not be put back in PROSPER memory (nothing was saved)"
                        End If
                    End If
                    If Len(stopMsg) > 0 Then
                        LogLine well, "FRICTION", "", "", "Stopped: " & stopMsg
                        msg = "Stopped: " & stopMsg
                    Else
                        For pass = 1 To 2
                            col = ColOf(sd, kD, IIf(pass = 1, "SD_FB0", "SD_FB1"))
                            If pass = 1 Or IsNum(rgFit) Then
                                For i = 1 To n
                                    sd.Cells(steps(i), col).Value = res(pass, i)
                                Next i
                            End If
                        Next pass
                        msg = n & " step(s)" & IIf(IsNum(rgFit), ", both roughness values", ", roughness now")
                        If IsNum(rgNow) Then
                            If Abs(rg0 - rgNow) > 0.000001 Then msg = msg & "; PROSPER has roughness " & Trim$(Str$(rg0))
                        End If
                    End If
                    wf.Cells(r, ColOf(wf, kF, "FM_RUN")).Value = msg
                End If
            End If
        Next w
        If nRun = 0 And Not gAbort Then LogLine "", "FRICTION", SH_FM, "", "WARN: no water injector with RUN = Y has a friction match - nothing to run"
    End If
done:
    EndMacro T
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

' True when a row of SRIT_Data is a gauge point of a test with at least two gauge points.
Private Function FrictionStep(ByVal sd As Worksheet, ByVal r As Long, ByVal cX As Long, ByVal cN As Long) As Boolean
    If IsNum(sd.Cells(r, cX).Value) And IsNum(sd.Cells(r, cN).Value) Then FrictionStep = (sd.Cells(r, cN).Value < 0.51)
End Function

' BHP PROSPER calculates at the measured rate, IWHP and temperature of one step: the PI is adjusted until the rate fits (0.05 %).
Private Function BhpAtRate(ByVal sd As Worksheet, ByVal kD As Long, ByVal r As Long, ByVal well As String, ByVal wtype As String, _
                           ByVal piTag As String, ByVal pRes As Double, ByRef b As Double) As Boolean
    Dim q As Double, qm As Double, x As Double, f As Double, ok As Boolean, okB As Boolean, i As Long, wht As Variant, whtTag As String
    qm = sd.Cells(r, ColOf(sd, kD, "SD_RATE")).Value
    whtTag = MapTag("WHT", "RUN", wtype)
    wht = StepTemp(sd.Cells(r, ColOf(sd, kD, "SD_WHT")).Value, well)
    If Len(whtTag) > 0 And IsNum(wht) Then
        If Not DoSet(whtTag, wht, well) Then Exit Function
    End If
    If Not DoSet(MapTag("IWHP", "RUN", wtype), sd.Cells(r, ColOf(sd, kD, "SD_WHP")).Value, well) Then Exit Function
    f = sd.Cells(r, ColOf(sd, kD, "SD_DPF")).Value               ' calculated friction: only speeds up the search
    x = qm / (sd.Cells(r, ColOf(sd, kD, "SD_PWF")).Value - pRes)
    For i = 1 To 12
        If gAbort Then Exit Function
        If Not DoSet(piTag, x, well) Then Exit Function
        If Not RunCalc(well) Then Exit Function
        q = DoGetNum(MapTag("RATE", "RESULT", wtype), well, ok)
        b = DoGetNum(MapTag("BHP", "RESULT", wtype), well, okB)
        If Not (ok And okB) Then Exit Function
        If q <= 0 Or b <= pRes Then
            LogLine well, "FRICTION", "", q, "PROSPER gives no injection at this step"
            Exit Function
        End If
        If Abs(q / qm - 1) <= 0.0005 Then
            BhpAtRate = True
            Exit Function
        End If
        x = qm / Application.Max(1, b + f * (1 - (qm / q) ^ 2) - pRes)
    Next i
    LogLine well, "FRICTION", "", q, "Measured rate " & Format$(qm, "0") & " not reached in 12 calculations"
End Function

' Row of a well in the table under key row k (column A), 0 = not there.
Private Function RowOfWell(ByVal ws As Worksheet, ByVal k As Long, ByVal well As String) As Long
    Dim r As Long
    For r = k + 1 To k + 60
        If SafeStr(ws.Cells(r, 1).Value) = well Then
            RowOfWell = r
            Exit Function
        End If
    Next r
End Function

Private Sub ClearLimitRun(ByVal ws As Worksheet, ByVal r As Long, ByVal k As Long, ByVal keys As String)
    Dim x As Variant
    For Each x In Split(keys, ",")
        ws.Cells(r, ColOf(ws, k, CStr(x))).ClearContents
    Next x
End Sub

' Sets a value in PROSPER memory and confirms it by reading it back.
Private Function PutBack(ByVal tag As String, ByVal v As Double, ByVal well As String) As Boolean
    Dim x As Double, ok As Boolean
    If Not DoSet(tag, v, well) Then Exit Function
    x = DoGetNum(tag, well, ok)
    PutBack = ok And Abs(x - v) <= 0.0001 * Application.Max(1, Abs(v))
End Function

Public Sub CreateFilesFromTemplate()
    Const T As String = "Create files from template"
    Dim w As Variant, tplW As String, tplG As String, tpl As String, f As String, n As Long, wt As String
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    tplW = Ctl(6)
    tplG = Ctl(25)
    If Len(tplW) > 0 And UCase$(tplW) = UCase$(tplG) Then
        LogLine "", "COPY", tplG, "", "Water and gas templates are the same file - gas wells skipped"
        tplG = ""
    End If
    For Each w In RunWells()
        f = WellFile(CStr(w))
        wt = WellType(CStr(w))
        If wt = "GAS" Then tpl = tplG Else tpl = tplW
        If Len(f) = 0 Then
            LogLine CStr(w), "COPY", "", "", "No PROSPER file name on Wells sheet"
        ElseIf FileExists(f) Then
            ' file already there: never overwritten
        ElseIf Len(tpl) = 0 Then
            LogLine CStr(w), "COPY", f, "", "WARN: no " & LCase$(wt) & " injector template on Control - file not created"
        ElseIf Not FileExists(tpl) Then
            LogLine CStr(w), "COPY", tpl, "", "Template not found - file not created"
        Else
            On Error Resume Next
            FileCopy tpl, f
            If Err.Number <> 0 Then
                LogLine CStr(w), "COPY", f, "", "Copy failed: " & Err.Description
                Err.Clear
            Else
                LogLine CStr(w), "COPY", f, tpl, "OK"
                n = n + 1
            End If
            On Error GoTo fail
        End If
    Next w
done:
    EndMacro T & " (" & n & " file(s) created)"
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

'------------------------------------------------------------------------------
' Load an RLIC status workbook into Daily_Monitor.
' Source layout: row 2 of every sheet holds the headers of one or more tables
' (Well, Date, Rate, IWHP, Choke ...), data from row 3. The columns are found by their
' header, so their order does not matter. The source is read into memory and closed
' before Daily_Monitor is touched. Only the dates present in the file are overwritten
' (a blank rate / IWHP for an imported date clears that cell); other dates keep their values.
' Rules:
'   * Control!C31 = REPLACE ALL (as delivered, because the file holds example data): all
'     Rate / IWHP / Choke values are removed first, then the cell is set to UPDATE;
'   * wells are matched by number and letter: "RLIC-1", "rlic 01", "RLIC1" and "XX-1" are
'     the same well (WellKey). Rows without a well name, or of a well that is not in this
'     workbook, are not imported: they are counted and reported;
'   * IWHP: psia in the file (Control!C30, the column header or the cell itself) is
'     converted to psig, because all calculations use psig;
'   * numbers stored as text are read: "5892", " 476.6 ", "6,123.4", "512 psi";
'   * dates stored as text are read as day/month/year or year-month-day, never by the
'     regional settings of the PC. Impossible dates are counted and reported;
'   * the same well and date repeated anywhere in the file: a value beats a blank; between
'     two different values the later row wins and the conflict is reported;
'   * a table without a Choke column leaves the Daily_Monitor choke untouched;
'   * dates after the last Daily_Monitor date extend Daily_Monitor and Plot first
'     (never past today); future dates and dates before the first date are counted
'     and ignored.
'------------------------------------------------------------------------------
Public Sub ImportStatusData()
    Const T As String = "Import status data"
    Dim fn As Variant, src As Workbook, sws As Worksheet, dm As Worksheet, ct As Worksheet, wbk As Workbook
    Dim c As Long, c2 As Long, lastC As Long, lastR As Long, r As Long, blk As Long, h As String
    Dim d0 As Long, nDays As Long, lastDm As Long, idx As Long, dn As Long, dmLastC As Long
    Dim hdrArr As Variant, srcArr As Variant, dstArr As Variant, colArr As Variant, v As Variant, x As Double
    Dim data() As Variant, cols() As Variant, tblName() As String, tgt() As Long, maxR As Long
    Dim seen() As Integer, k As Long, nK As Long, nb As Long, i As Long, j As Long
    Dim nRows As Long, nOut As Long, nBefore As Long, nBlocks As Long, missing As String, nHere As Long
    Dim maxDn As Long, dLast As Long, nAdded As Long, nConf As Long, nText As Long, plL As Long, plC As Long
    Dim nNoWell As Long, nOther As Long, nBadDate As Long, sBadDate As String, nDM As Long, nHighCh As Long, nTables As Long, nMatched As Long
    Dim nm As String, lastNm As String, lastBlk As Long, unitFile As String, unitCol As String, replaceAll As Boolean, wasOpen As Boolean, ambiguous As Boolean
    fn = Application.GetOpenFilename("Excel files (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls", , "Select RLIC status workbook")
    If VarType(fn) = vbBoolean Then Exit Sub
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail

    ' 1. Settings and Daily_Monitor / Plot layout
    Set ct = ThisWorkbook.Worksheets(SH_CTRL)
    unitFile = LCase$(SafeStr(ct.Range("C30").Value))
    If unitFile <> "psia" Then unitFile = "psig"
    replaceAll = (UCase$(SafeStr(ct.Range("C31").Value)) = "REPLACE ALL")
    If Not replaceAll And Len(SafeStr(ct.Range("C32").Value)) > 0 And LCase$(SafeStr(ct.Range("C32").Value)) <> unitFile Then
        LogLine "", "IMPORT", "Control!C30", unitFile, "ERROR: the IWHP unit was changed after the last import. Nothing imported. Set Control!C31 to REPLACE ALL and import the complete status file"
        GoTo done
    End If
    Set dm = ThisWorkbook.Worksheets(SH_DM)
    Layout lastDm, dmLastC, plL, plC
    hdrArr = dm.Range(dm.Cells(3, 1), dm.Cells(4, dmLastC)).Value
    d0 = CLng(Int(CDbl(dm.Range("A5").Value)))
    dLast = CLng(Int(CDbl(dm.Cells(lastDm, 1).Value)))

    ' 2. Read every table of the source into memory, then close it
    For Each wbk In Application.Workbooks               ' already open in Excel: use it and leave it open
        If LCase$(wbk.FullName) = LCase$(CStr(fn)) Then
            Set src = wbk
            wasOpen = True
        End If
    Next wbk
    If src Is Nothing Then Set src = Workbooks.Open(CStr(fn), ReadOnly:=True)
    For Each sws In src.Worksheets
        lastC = LastCol(sws, 2)
        For c = 1 To lastC
            If UCase$(SafeStr(sws.Cells(2, c).Value)) = "WELL" Then
                nTables = nTables + 1
                colArr = Array(0, 0, 0, 0, "")           ' Date, Rate, IWHP, Choke, unit written in the IWHP header
                c2 = c + 1
                Do While c2 <= lastC
                    h = UCase$(SafeStr(sws.Cells(2, c2).Value))
                    If h = "" Or h = "WELL" Then Exit Do
                    If Left$(h, 4) = "DATE" And colArr(0) = 0 Then colArr(0) = c2 - c + 1
                    If Left$(h, 4) = "RATE" And colArr(1) = 0 Then colArr(1) = c2 - c + 1
                    If Left$(h, 4) = "IWHP" And colArr(2) = 0 Then
                        colArr(2) = c2 - c + 1
                        If InStr(1, h, "PSIA") > 0 Then colArr(4) = "psia"
                        If InStr(1, h, "PSIG") > 0 Then colArr(4) = "psig"
                    End If
                    If Left$(h, 5) = "CHOKE" And colArr(3) = 0 Then colArr(3) = c2 - c + 1
                    c2 = c2 + 1
                Loop
                If colArr(0) = 0 Or colArr(1) = 0 Or colArr(2) = 0 Then
                    LogLine "", "IMPORT", sws.Name & " col " & c, "", "WARN: table without a Date, Rate or IWHP column - skipped"
                Else
                    lastR = LastRow(sws, c + colArr(0) - 1)
                    If lastR >= 3 Then
                        nb = nb + 1
                        ReDim Preserve data(1 To nb)
                        ReDim Preserve cols(1 To nb)
                        ReDim Preserve tblName(1 To nb)
                        data(nb) = sws.Range(sws.Cells(3, c), sws.Cells(lastR, c2 - 1)).Value
                        cols(nb) = colArr
                        tblName(nb) = sws.Name & " col " & c
                    End If
                End If
            End If
        Next c
    Next sws
    If Not wasOpen Then src.Close SaveChanges:=False
    Set src = Nothing
    If nb = 0 Then
        LogLine "", "IMPORT", CStr(fn), "", IIf(nTables > 0, "ERROR: the file has headers but no data rows. Nothing imported", _
                "ERROR: no status table found (row 2 must hold the headers Well, Date, Rate, IWHP). Nothing imported")
        GoTo done
    End If

    ' 3. Daily_Monitor block of every row (0 = not imported)
    For i = 1 To nb
        If UBound(data(i), 1) > maxR Then maxR = UBound(data(i), 1)
    Next i
    ReDim tgt(1 To nb, 1 To maxR)
    For i = 1 To nb
        srcArr = data(i)
        colArr = cols(i)
        lastNm = ""
        lastBlk = 0
        For r = 1 To UBound(srcArr, 1)
            nm = SafeStr(srcArr(r, 1))
            If Len(nm) = 0 Then
                If Len(SafeStr(srcArr(r, colArr(0)))) > 0 Then nNoWell = nNoWell + 1
            Else
                If nm <> lastNm Then
                    lastNm = nm
                    lastBlk = DmBlock(hdrArr, nm)
                    If lastBlk = 0 And InStr(1, missing & ",", " " & nm & ",") = 0 And Len(missing) < 200 Then missing = missing & IIf(Len(missing) > 0, ",", "") & " " & nm
                End If
                If lastBlk = 0 Then
                    nOther = nOther + 1
                Else
                    dn = DateNum(srcArr(r, colArr(0)), ambiguous)
                    If ambiguous Then nDM = nDM + 1
                    If dn <= 0 Then
                        If Len(SafeStr(srcArr(r, colArr(0)))) > 0 Or Len(SafeStr(srcArr(r, colArr(1)))) > 0 Then
                            nBadDate = nBadDate + 1
                            If nBadDate <= 5 Then sBadDate = sBadDate & IIf(nBadDate > 1, "; ", "") & nm & " """ & SafeStr(srcArr(r, colArr(0))) & """"
                        End If
                    Else
                        If dn > TodayNum() Then
                            nOut = nOut + 1
                        Else
                            tgt(i, r) = lastBlk
                            nMatched = nMatched + 1
                            If dn > maxDn Then maxDn = dn
                        End If
                    End If
                End If
            End If
        Next r
    Next i
    If nMatched = 0 Then
        LogLine "", "IMPORT", CStr(fn), "", "ERROR: no usable row in this file. Nothing imported (reasons in the next lines)"
        GoTo warnings
    End If

    ' 4. Extend Daily_Monitor / Plot when the file holds newer dates (future dates never extend it)
    If maxDn > dLast Then
        nAdded = ExtendDays(maxDn, lastDm, dmLastC, plL, plC)
        LogLine "", "EXTEND", SH_DM, nAdded, "OK"
        lastDm = lastDm + nAdded
    End If
    nDays = lastDm - 4

    ' 5. First import, or on request: remove what is there, so example data and real data never mix
    If replaceAll Then
        For c = 2 To UBound(hdrArr, 2)
            Select Case SafeStr(hdrArr(2, c))
                Case "Rate", "IWHP", "Choke"
                    dm.Range(dm.Cells(5, c), dm.Cells(lastDm, c)).ClearContents
            End Select
        Next c
        LogLine "", "IMPORT", "Control!C31 = REPLACE ALL", "", "OK"
    End If

    ' 6. Merge into Daily_Monitor one well at a time, over every table of the file (file order),
    '    so duplicates are handled across tables and sheets
    For blk = 2 To UBound(hdrArr, 2)
        If SafeStr(hdrArr(2, blk)) = "Rate" And Len(SafeStr(hdrArr(1, blk))) > 0 Then
            nHere = 0
            nK = 2                                         ' Rate, IWHP (+ Choke when Daily_Monitor has it)
            If blk + 2 <= UBound(hdrArr, 2) Then
                If UCase$(SafeStr(hdrArr(2, blk + 2))) = "CHOKE" Then nK = 3
            End If
            For j = 1 To nb
                For r = 1 To maxR
                    If tgt(j, r) = blk Then Exit For
                Next r
                If r <= maxR Then                            ' this table holds rows of the well
                    If nHere = 0 Then
                        ReDim seen(1 To nDays, 1 To 3)     ' 0 = not in file, 1 = blank in file, 2 = value in file
                        dstArr = dm.Range(dm.Cells(5, blk), dm.Cells(lastDm, blk + nK - 1)).Value
                    End If
                    srcArr = data(j)
                    colArr = cols(j)
                    unitCol = colArr(4)
                    If unitCol = "" Then unitCol = unitFile
                    nm = SafeStr(srcArr(r, 1))
                    nBlocks = nBlocks + 1
                    k = nRows
                    For r = r To maxR
                        If tgt(j, r) = blk Then
                            dn = DateNum(srcArr(r, colArr(0)), ambiguous)
                            idx = dn - d0 + 1
                            If idx < 1 Then
                                nBefore = nBefore + 1
                            ElseIf idx > nDays Then
                                nOut = nOut + 1
                            Else
                                MergeRow srcArr, r, colArr, unitCol, idx, nK, dstArr, seen, SafeStr(hdrArr(1, blk)), nConf, nText, nHighCh
                                nRows = nRows + 1
                                nHere = nHere + 1
                            End If
                        End If
                    Next r
                    LogLine SafeStr(hdrArr(1, blk)), "IMPORT", tblName(j) & IIf(UCase$(nm) = UCase$(SafeStr(hdrArr(1, blk))), "", " (" & nm & ")"), nRows - k, "OK"
                End If
            Next j
            If nHere > 0 Then
                dm.Range(dm.Cells(5, blk), dm.Cells(lastDm, blk + nK - 1)).Value = dstArr
                For idx = 1 To nDays                       ' blank in the file and no value: make sure the cell is empty
                    For k = 1 To nK
                        If seen(idx, k) = 1 Then dm.Cells(4 + idx, blk + k - 1).ClearContents
                    Next k
                Next idx
            ElseIf replaceAll Then
                LogLine SafeStr(hdrArr(1, blk)), "IMPORT", "", "", "WARN: no data for this well in the file - its columns are empty now"
            End If
        End If
    Next blk
    ct.Range("C31").Value = "UPDATE"
    ct.Range("C32").Value = unitFile

warnings:
    If nOther > 0 Then LogLine "", "IMPORT", "", nOther, "WARN: rows of wells that are not in this workbook were not imported:" & missing
    If nNoWell > 0 Then LogLine "", "IMPORT", "", nNoWell, "WARN: rows with an empty Well cell were not imported"
    If nBadDate > 0 Then LogLine "", "IMPORT", "", nBadDate, "WARN: rows with an impossible or missing date were not imported: " & sBadDate
    If nDM > 0 Then LogLine "", "IMPORT", "", nDM, "WARN: dates stored as text such as 05/03/2026 were read as day/month/year - check them"
    If nBefore > 0 Then LogLine "", "IMPORT", "", nBefore, "WARN: rows dated before the first Daily_Monitor date were ignored"
    If nOut > 0 Then LogLine "", "IMPORT", "", nOut, "WARN: rows dated after today / outside the Daily_Monitor date range were ignored"
    If nConf > 0 Then LogLine "", "IMPORT", "", nConf, "WARN: repeated well / date with conflicting values (later row kept)"
    If nText > 0 Then LogLine "", "IMPORT", "", nText, "WARN: Rate / IWHP / Choke cells with unreadable text, a date, an error or an impossible negative value were treated as blank"
    If nHighCh > 0 Then LogLine "", "IMPORT", "", nHighCh, "WARN: choke openings above 100 % - check them"
done:
    On Error Resume Next
    If Not src Is Nothing And Not wasOpen Then src.Close SaveChanges:=False
    On Error GoTo 0
    EndMacro T & " (" & nBlocks & " well table(s), " & nRows & " daily rows, " & nAdded & " day(s) added)"
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

' One row of the status file into the day array of its well. colArr = column of Date, Rate, IWHP, Choke.
Private Sub MergeRow(ByRef srcArr As Variant, ByVal r As Long, ByRef colArr As Variant, ByVal unitIwhp As String, _
                     ByVal idx As Long, ByVal nK As Long, ByRef dstArr As Variant, ByRef seen() As Integer, ByVal well As String, _
                     ByRef nConf As Long, ByRef nText As Long, ByRef nHighCh As Long)
    Dim k As Long, v As Variant, x As Double, good As Boolean
    For k = 1 To nK                                        ' 1 = Rate, 2 = IWHP, 3 = Choke
        If colArr(k) > 0 Then
            v = srcArr(r, colArr(k))
            good = ImportNum(v, x, IIf(k = 2, unitIwhp, ""))
            If good Then good = (x >= IIf(k = 2, -14.7, 0))    ' a negative rate or choke is no measurement
            If good Then
                If k = 3 And x > 100 Then nHighCh = nHighCh + 1
                If seen(idx, k) = 2 Then
                    If dstArr(idx, k) <> x Then
                        nConf = nConf + 1
                        If nConf <= 50 Then
                            LogLine well, "IMPORT", DateText(CLng(ThisWorkbook.Worksheets(SH_DM).Range("A5").Value2) + idx - 1) & " " & Choose(k, "Rate", "IWHP", "Choke"), x, _
                                    "WARN: well and date repeated with a different value - later row kept (earlier value " & dstArr(idx, k) & ")"
                        End If
                    End If
                End If
                dstArr(idx, k) = x
                seen(idx, k) = 2
            Else
                If IsError(v) Then
                    nText = nText + 1
                ElseIf Len(SafeStr(v)) > 0 Then
                    nText = nText + 1
                End If
                If seen(idx, k) <> 2 Then
                    dstArr(idx, k) = Empty
                    seen(idx, k) = 1
                End If
            End If
        End If
    Next k
End Sub

' 05-Mar-2026 (built by hand: month names of Format$ follow the language of the PC)
Private Function DateText(ByVal dn As Long) As String
    DateText = Two(Day(CDate(dn))) & "-" & Mid$("JanFebMarAprMayJunJulAugSepOctNovDec", 3 * Month(CDate(dn)) - 2, 3) & "-" & Year(CDate(dn))
End Function

' Day number of a status-file date (real date, date serial or date text); -1 if none.
' ambiguous = True: text such as 05/03/2026, read as day/month/year.
Private Function DateNum(ByVal d As Variant, ByRef ambiguous As Boolean) As Long
    DateNum = -1
    ambiguous = False
    If IsError(d) Or IsEmpty(d) Or IsNull(d) Then Exit Function
    If VarType(d) = vbBoolean Then Exit Function
    If VarType(d) = vbDate Then
        DateNum = CLng(Int(CDbl(d)))
    ElseIf IsNum(d) Then
        If d > 0 And d < 200000 Then DateNum = CLng(Int(CDbl(d)))
    ElseIf VarType(d) = vbString Then
        DateNum = TextDate(CStr(d), ambiguous)
    End If
End Function

' "31/01/2026", "31.1.26", "2026-01-31 00:00", "31-Jan-2026", "Jan 31, 2026" -> day number; -1 if it is no date.
Private Function TextDate(ByVal s As String, ByRef ambiguous As Boolean) As Long
    Dim p(1 To 3) As String, n As Long, i As Long, ch As String, prev As String, y As Long, m As Long, dd As Long, k As Long, dt As Date
    TextDate = -1
    s = UCase$(Trim$(Replace(s, Chr$(160), " ")))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            If prev <> "9" Then n = n + 1
            If n > 3 Then Exit For                         ' a time follows the date
            p(n) = p(n) & ch
            prev = "9"
        ElseIf ch >= "A" And ch <= "Z" Then
            If n = 3 Then Exit For                         ' "T00:00" after an ISO date
            If prev <> "A" Then n = n + 1
            If n > 3 Then Exit For
            p(n) = p(n) & ch
            prev = "A"
        ElseIf InStr(1, "/-., ", ch) > 0 Then
            prev = ""
        ElseIf ch = ":" And n >= 3 Then
            Exit For
        Else
            Exit Function
        End If
    Next i
    If n < 3 Then Exit Function
    For i = 1 To 2                                         ' a month name is in place 1 or 2
        If Len(p(i)) >= 3 And Left$(p(i), 1) >= "A" Then
            k = InStr(1, "JANFEBMARAPRMAYJUNJULAUGSEPOCTNOVDEC", Left$(p(i), 3))
            If k = 0 Or k Mod 3 <> 1 Then Exit Function
            m = (k + 2) \ 3
            p(i) = ""
        End If
    Next i
    For i = 1 To 3
        If Len(p(i)) > 4 Then Exit Function
        If Len(p(i)) > 0 And Not IsNumText(p(i)) Then Exit Function
    Next i
    If m > 0 Then
        dd = Val(p(1) & p(2))
        y = Val(p(3))
    ElseIf Len(p(1)) = 4 Then
        y = Val(p(1))
        m = Val(p(2))
        dd = Val(p(3))
    Else
        dd = Val(p(1))
        m = Val(p(2))
        y = Val(p(3))
        If m > 12 And dd <= 12 Then                        ' 03/25/2026 can only be month/day/year
            k = m
            m = dd
            dd = k
        ElseIf dd <= 12 And dd <> m Then
            ambiguous = True
        End If
    End If
    If y < 100 Then y = y + 2000
    If y < 1990 Or y > 2200 Or m < 1 Or m > 12 Or dd < 1 Or dd > 31 Then Exit Function
    dt = DateSerial(y, m, dd)
    If Day(dt) <> dd Then Exit Function                    ' 31/02/2026
    TextDate = CLng(Int(CDbl(dt)))
End Function

' Rate / IWHP / Choke cell -> number. Accepts numbers, numbers stored as text ("5892", " 476.6 ", "-1.5E3",
' "6,123.4") and, for IWHP (unitIwhp = unit of the column), a unit in the cell ("512 psi", "600.5 psia").
' IWHP comes back in psig. Not accepted: booleans, dates, errors, other text.
Private Function ImportNum(ByVal v As Variant, ByRef x As Double, ByVal unitIwhp As String) As Boolean
    Dim s As String, u As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbBoolean Or VarType(v) = vbDate Then Exit Function
    u = unitIwhp
    If VarType(v) = vbString Then
        s = LCase$(Trim$(Replace(CStr(v), Chr$(160), " ")))
        If Len(unitIwhp) > 0 Then
            If Right$(s, 4) = "psia" Or Right$(s, 4) = "psig" Then
                u = Right$(s, 4)
                s = Trim$(Left$(s, Len(s) - 4))
            ElseIf Right$(s, 3) = "psi" Then
                s = Trim$(Left$(s, Len(s) - 3))
            End If
        ElseIf Right$(s, 1) = "%" Then
            s = Trim$(Left$(s, Len(s) - 1))
        End If
        s = NoThousands(s)
        If StrictNumText(s) Then
            x = Val(s)
            ImportNum = True
        End If
    ElseIf IsNumeric(v) Then
        x = CDbl(v)
        ImportNum = True
    End If
    If ImportNum And u = "psia" Then x = Round(x - 14.696, 3)
End Function

' "6,123.4" -> "6123.4"; anything that is not a clean thousands pattern comes back unchanged.
Private Function NoThousands(ByVal s As String) As String
    Dim p As Long, body As String, i As Long
    NoThousands = s
    If InStr(1, s, ",") = 0 Then Exit Function
    p = InStr(1, s, ".")
    If p = 0 Then body = s Else body = Left$(s, p - 1)
    If InStr(1, Mid$(s, Len(body) + 1), ",") > 0 Then Exit Function
    If Left$(body, 1) = "-" Or Left$(body, 1) = "+" Then body = Mid$(body, 2)
    i = InStr(1, body, ",")
    If i < 2 Or i > 4 Then Exit Function
    Do While i <= Len(body)
        If Mid$(body, i, 1) <> "," Or Len(body) < i + 3 Then Exit Function
        If InStr(1, Mid$(body, i + 1, 3), ",") > 0 Then Exit Function
        i = i + 4
    Loop
    NoThousands = Replace(s, ",", "")
End Function

' [+-]digits[.digits][(e|E)[+-]digits], "." as decimal separator.
Private Function StrictNumText(ByVal s As String) As Boolean
    Dim i As Long, ch As String, nd As Long, ne As Long, seenDot As Boolean, seenE As Boolean
    s = Trim$(s)
    If Len(s) = 0 Then Exit Function
    i = 1
    If Left$(s, 1) = "+" Or Left$(s, 1) = "-" Then i = 2
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            If seenE Then ne = ne + 1 Else nd = nd + 1
        ElseIf ch = "." And Not seenDot And Not seenE Then
            seenDot = True
        ElseIf (ch = "e" Or ch = "E") And Not seenE And nd > 0 Then
            seenE = True
            If i < Len(s) Then
                If Mid$(s, i + 1, 1) = "+" Or Mid$(s, i + 1, 1) = "-" Then i = i + 1
            End If
        Else
            Exit Function
        End If
        i = i + 1
    Loop
    StrictNumText = (nd > 0 And (Not seenE Or ne > 0))
End Function

' Last data row and last column of Daily_Monitor and Plot.
Private Sub Layout(ByRef dmL As Long, ByRef dmC As Long, ByRef plL As Long, ByRef plC As Long)
    Dim dm As Worksheet, pl As Worksheet
    Set dm = ThisWorkbook.Worksheets(SH_DM)
    Set pl = ThisWorkbook.Worksheets(SH_PLOT)
    ShowAllRows dm
    ShowAllRows pl
    dmL = LastRow(dm, 1)
    dmC = LastCol(dm, 4)
    plL = LastRow(pl, 1)
    plC = LastCol(pl, 4)
End Sub

' Adds the days after the last Daily_Monitor date up to day number toDn, in
' Daily_Monitor and Plot (L / lastC / plL / plC from Layout). The rows are inserted
' inside the existing ranges, so the formulas and charts that use the whole range
' (Calibration, Plot, charts) grow with it; the new rows get the formulas of the row
' above and an empty Rate / IWHP. Returns the number of days added.
Private Function ExtendDays(ByVal toDn As Long, ByVal L As Long, ByVal lastC As Long, _
                            ByVal plL As Long, ByVal plC As Long) As Long
    Dim dm As Worksheet, pl As Worksheet, n As Long, dLast As Long
    Dim c As Long, k As Long, keep As Variant, isIn() As Boolean, dates() As Variant
    Set dm = ThisWorkbook.Worksheets(SH_DM)
    If L < 6 Or plL < 6 Then Exit Function
    dLast = CLng(Int(CDbl(dm.Cells(L, 1).Value)))
    n = toDn - dLast
    If n <= 0 Then Exit Function
    ReDim isIn(1 To lastC)                     ' input columns: Date and every Rate / IWHP / Choke
    isIn(1) = True
    For c = 2 To lastC
        Select Case SafeStr(dm.Cells(4, c).Value)
            Case "Rate", "IWHP", "Choke"
                isIn(c) = True
        End Select
    Next c
    keep = dm.Range(dm.Cells(L, 1), dm.Cells(L, lastC)).Value
    dm.Rows(L & ":" & (L + n - 1)).Insert
    dm.Range(dm.Cells(L - 1, 1), dm.Cells(L + n, lastC)).FillDown
    For c = 2 To lastC
        If isIn(c) Then
            dm.Range(dm.Cells(L + 1, c), dm.Cells(L + n, c)).ClearContents
            If IsEmpty(keep(1, c)) Then
                dm.Cells(L, c).ClearContents
            Else
                dm.Cells(L, c).Value = keep(1, c)
            End If
        End If
    Next c
    ReDim dates(1 To n + 1, 1 To 1)
    For k = 0 To n
        dates(k + 1, 1) = CDate(dLast + k)
    Next k
    dm.Range(dm.Cells(L, 1), dm.Cells(L + n, 1)).Value = dates

    Set pl = ThisWorkbook.Worksheets(SH_PLOT)
    pl.Rows(plL & ":" & (plL + n - 1)).Insert
    pl.Range(pl.Cells(plL - 1, 1), pl.Cells(plL + n, plC)).FillDown
    ExtendDays = n
End Function

' Adds empty days to Daily_Monitor / Plot up to today.
Public Sub ExtendDateRange()
    Const T As String = "Extend date range to today"
    Dim n As Long, dmL As Long, dmC As Long, plL As Long, plC As Long
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    Layout dmL, dmC, plL, plC
    n = ExtendDays(TodayNum(), dmL, dmC, plL, plC)
    LogLine "", "EXTEND", SH_DM, n, "OK"
done:
    EndMacro T & " (" & n & " day(s) added)"
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

' Column of the first cell of a well block, from the Daily_Monitor header array
' (row 1 of the array = sheet row 3 = well name, row 2 = sheet row 4 = "Rate").
' The exact name first, then the same well written differently (WellKey).
Private Function DmBlock(ByVal hdrArr As Variant, ByVal well As String) As Long
    Dim c As Long, k As Long, key As String
    If Len(well) = 0 Then Exit Function
    key = WellKey(well)
    For k = 1 To 2
        For c = 2 To UBound(hdrArr, 2)
            If SafeStr(hdrArr(2, c)) = "Rate" And Len(SafeStr(hdrArr(1, c))) > 0 Then
                If (k = 1 And UCase$(SafeStr(hdrArr(1, c))) = UCase$(well)) Or (k = 2 And WellKey(SafeStr(hdrArr(1, c))) = key) Then
                    DmBlock = c
                    Exit Function
                End If
            End If
        Next c
    Next k
End Function

' "RLIC-1", " rlic - 01 ", "RLIC1", "XX-1" -> "1"; "RLIC-015A" -> "15A"; another prefix stays: "ABC-1" -> "ABC1".
' XX- is the placeholder prefix used when this workbook was built.
Private Function WellKey(ByVal s As String) As String
    Dim i As Long, ch As String, t As String, pre As String
    s = UCase$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "0" And ch <= "9") Or (ch >= "A" And ch <= "Z") Then t = t & ch
    Next i
    i = 1
    Do While i <= Len(t)
        If Mid$(t, i, 1) >= "0" And Mid$(t, i, 1) <= "9" Then Exit Do
        i = i + 1
    Loop
    pre = Left$(t, i - 1)
    t = Mid$(t, i)
    If Len(t) = 0 Then
        WellKey = pre
        Exit Function
    End If
    Do While Len(t) > 1 And Left$(t, 1) = "0" And Mid$(t, 2, 1) >= "0" And Mid$(t, 2, 1) <= "9"
        t = Mid$(t, 2)
    Loop
    If pre = "RLIC" Or pre = "XX" Then pre = ""
    WellKey = pre & t
End Function

'------------------------------------------------------------------------------
Public Sub InstallButtons()
    ' Rounded, colour-coded action buttons on the Control sheet (from cell F4).
    ' Navy = the step-by-step workflow, teal = one-pass, violet = analysis, slate = data.
    Dim ws As Worksheet, shp As Object, i As Long, n As Long, L As Double, T As Double
    Dim macroNames As Variant, caps As Variant, colors As Variant, old() As String
    Set ws = ThisWorkbook.Worksheets(SH_CTRL)
    On Error Resume Next
    ws.Buttons.Delete                                   ' grey Forms buttons of earlier versions
    ReDim old(0 To 0)
    For Each shp In ws.Shapes
        If Left$(shp.Name, 5) = "RLIC_" Then
            n = n + 1
            ReDim Preserve old(0 To n)
            old(n) = shp.Name
        End If
    Next shp
    For i = 1 To n
        ws.Shapes(old(i)).Delete
    Next i
    On Error GoTo 0
    macroNames = Array("CreateFilesFromTemplate", "PushInputs", "PullInputs", "RunAtTestIWHP", _
                       "CalibratePI", "PushCalibrateAll", "WHPSensitivity", "RunOtherDates", "RunSRIT", "RunLimits", "RunFriction", "ImportStatusData", "ExtendDateRange")
    caps = Array("1   Create files from template", "2   Push inputs  (APPROVED wells)", _
                 "3   Pull inputs  (PROSPER -> Readback)", "4   Run at test IWHP", _
                 "5   Calibrate PI to test rate", "Push + calibrate  (APPROVED, Run = Y)", _
                 "WHP sensitivity  (selected well)", "PROSPER at other dates  (Run = Y)", "SRIT in PROSPER  (Run = Y)", "Limits in PROSPER  (Run = Y)", "Friction in PROSPER  (Run = Y)", "Import status data", "Extend date range to today")
    colors = Array(RGB(23, 55, 94), RGB(23, 55, 94), RGB(23, 55, 94), RGB(23, 55, 94), RGB(23, 55, 94), _
                   RGB(15, 118, 110), RGB(124, 58, 237), RGB(124, 58, 237), RGB(124, 58, 237), RGB(124, 58, 237), RGB(124, 58, 237), RGB(71, 85, 105), RGB(71, 85, 105))
    L = ws.Range("F4").Left
    T = ws.Range("F4").Top
    For i = LBound(macroNames) To UBound(macroNames)
        Set shp = ws.Shapes.AddShape(5, L, T + i * 34 + IIf(i >= 5, 10, 0), 270, 28)   ' 5 = rounded rectangle
        shp.Name = "RLIC_" & macroNames(i)
        shp.OnAction = macroNames(i)
        shp.Placement = 3                               ' free floating: not resized with cells
        shp.Fill.ForeColor.RGB = colors(i)
        shp.Line.Visible = 0
        On Error Resume Next
        shp.Shadow.Visible = 0
        shp.Adjustments.Item(1) = 0.25
        On Error GoTo 0
        With shp.TextFrame
            .Characters.Text = caps(i)
            .Characters.Font.Name = "Arial"
            .Characters.Font.Size = 10
            .Characters.Font.Bold = True
            .Characters.Font.Color = RGB(255, 255, 255)
            .HorizontalAlignment = -4131                ' left
            .VerticalAlignment = -4108                  ' centre
            .MarginLeft = 12
        End With
    Next i
    MsgBox "Buttons installed on the Control sheet (RLIC PROSPER link V9).", vbInformation
End Sub

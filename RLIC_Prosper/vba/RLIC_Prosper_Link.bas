Attribute VB_Name = "RLIC_Prosper_Link"
'==============================================================================
' RLIC injector well model  -  Excel <-> PROSPER link via Petex OpenServer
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
'   CreateFilesFromTemplate - copies the template .Out for each missing well file
'   PushInputs              - Excel -> PROSPER (PUSH rows)
'   PullInputs              - PROSPER -> Prosper_Readback (PULL rows)
'   RunAtTestIWHP           - sets RUN rows, runs the System calc, reads RESULT rows
'   CalibratePI             - tunes the PI tag until the PROSPER rate = test rate
'   WHPSensitivity          - runs PROSPER at the IWHP cases on Sensitivity!J2:N2
'   PushCalibrateAll        - PushInputs + CalibratePI for every Run = Y well
'   ImportStatusData        - reloads Daily_Monitor from an RLIC status workbook
'==============================================================================
Option Explicit

Private Server As Object
Private gErrors As Long

Private Const SH_CTRL As String = "Control"
Private Const SH_WELLS As String = "Wells"
Private Const SH_CAL As String = "Calibration"
Private Const SH_MAP As String = "Prosper_Map"
Private Const SH_RES As String = "Prosper_Results"
Private Const SH_RB As String = "Prosper_Readback"
Private Const SH_LOG As String = "Log"
Private Const SH_DM As String = "Daily_Monitor"
Private Const SH_SENS As String = "Sensitivity"

Private Const MAP_FIRST As Long = 6
Private Const MAP_LAST As Long = 200

'------------------------------------------------------------------------------
' Control settings
'------------------------------------------------------------------------------
Private Function Ctl(ByVal r As Long) As String
    Ctl = Trim$(CStr(ThisWorkbook.Worksheets(SH_CTRL).Cells(r, 3).Value))
End Function
Private Function Folder() As String
    Folder = Ctl(5)
    If Right$(Folder, 1) = "\" Then Folder = Left$(Folder, Len(Folder) - 1)
End Function
Private Function TimeoutSec() As Double
    TimeoutSec = Val(Ctl(19))
    If TimeoutSec <= 0 Then TimeoutSec = 300
End Function

'------------------------------------------------------------------------------
' Logging
'------------------------------------------------------------------------------
Private Sub LogLine(ByVal well As String, ByVal action As String, ByVal tag As String, _
                    ByVal v As Variant, ByVal status As String)
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Worksheets(SH_LOG)
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If r < 4 Then r = 4
    ws.Cells(r, 1).Value = Now
    ws.Cells(r, 1).NumberFormat = "dd-mmm-yyyy hh:mm:ss"
    ws.Cells(r, 2).Value = well
    ws.Cells(r, 3).Value = action
    ws.Cells(r, 4).Value = tag
    ws.Cells(r, 5).Value = v
    ws.Cells(r, 6).Value = status
    If status <> "OK" Then gErrors = gErrors + 1
End Sub

Private Sub SetStatus(ByVal msg As String)
    ThisWorkbook.Worksheets(SH_CTRL).Range("C23").Value = Format$(Now, "dd-mmm-yyyy hh:mm") & "  " & msg
    Application.StatusBar = msg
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
    MsgBox "Could not create OpenServer object (PX32.OpenServer.1)." & vbCrLf & _
           "Check that PROSPER / IPM and OpenServer are installed and licensed." & vbCrLf & Err.Description, vbCritical
    Connect = False
End Function

Private Sub Disconnect()
    Set Server = Nothing
    Application.StatusBar = False
End Sub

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
    LogLine well, "CMD", cmd, "", "VBA error: " & Err.Description
    DoCmd = False
End Function

' Long command (open file, calculation): asynchronous with IsBusy polling,
' falls back to DoCommand if the async interface is not available.
Private Function DoSlowCmd(ByVal cmd As String, ByVal well As String) As Boolean
    Dim lErr As Long, app As String, t0 As Date
    app = GetAppName(cmd)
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
        If (Now - t0) * 86400# > TimeoutSec() Then
            LogLine well, "CMD", cmd, "", "Timeout after " & TimeoutSec() & " s"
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
    LogLine well, "CMD", cmd, "", "VBA error: " & Err.Description
    DoSlowCmd = False
End Function

Private Function DoSet(ByVal tag As String, ByVal v As Variant, ByVal well As String) As Boolean
    Dim lErr As Long, s As String
    On Error GoTo fail
    If IsNumeric(v) And Not IsEmpty(v) And VarType(v) <> vbString Then
        s = Trim$(Str$(CDbl(v)))          ' Str$ always uses "." as decimal separator
    Else
        s = CStr(v)
    End If
    lErr = Server.SetValue(tag, s)
    lErr = Server.GetLastError(GetAppName(tag))
    If lErr > 0 Then
        LogLine well, "SET", tag, s, ErrText(lErr)
        DoSet = False
    Else
        LogLine well, "SET", tag, s, "OK"
        DoSet = True
    End If
    Exit Function
fail:
    LogLine well, "SET", tag, s, "VBA error: " & Err.Description
    DoSet = False
End Function

Private Function DoGet(ByVal tag As String, ByVal well As String, ByRef ok As Boolean) As String
    Dim lErr As Long, s As String
    On Error GoTo fail
    s = Server.GetValue(tag)
    lErr = Server.GetLastError(GetAppName(tag))
    If lErr > 0 Then
        LogLine well, "GET", tag, "", ErrText(lErr)
        ok = False
    Else
        LogLine well, "GET", tag, s, "OK"
        ok = True
    End If
    DoGet = s
    Exit Function
fail:
    LogLine well, "GET", tag, "", "VBA error: " & Err.Description
    ok = False
End Function

Private Function ToNum(ByVal s As String) As Variant
    s = Trim$(s)
    If Len(s) = 0 Then
        ToNum = Empty
    ElseIf IsNumeric(Replace(s, ".", Application.International(xlDecimalSeparator))) Then
        ToNum = Val(s)                     ' Val always reads "." as decimal separator
    Else
        ToNum = s
    End If
End Function

'------------------------------------------------------------------------------
' Workbook field access (key rows: Wells/Calibration row 5, Prosper_Results row 4)
'------------------------------------------------------------------------------
Private Function KeyRow(ByVal sh As String) As Long
    If sh = SH_RES Then KeyRow = 4 Else KeyRow = 5
End Function

Private Function KeyCol(ByVal sh As String, ByVal key As String) As Long
    Dim ws As Worksheet, c As Long, lastC As Long, kr As Long
    Set ws = ThisWorkbook.Worksheets(sh)
    kr = KeyRow(sh)
    lastC = ws.Cells(kr, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastC
        If UCase$(Trim$(CStr(ws.Cells(kr, c).Value))) = UCase$(key) Then
            KeyCol = c
            Exit Function
        End If
    Next c
    KeyCol = 0
End Function

Private Function WellRow(ByVal sh As String, ByVal well As String) As Long
    Dim ws As Worksheet, wc As Long, r As Long, lastR As Long
    Set ws = ThisWorkbook.Worksheets(sh)
    wc = KeyCol(sh, "WELL")
    If wc = 0 Then Exit Function
    lastR = ws.Cells(ws.Rows.Count, wc).End(xlUp).Row
    For r = KeyRow(sh) + 1 To lastR
        If UCase$(Trim$(CStr(ws.Cells(r, wc).Value))) = UCase$(well) Then
            WellRow = r
            Exit Function
        End If
    Next r
    WellRow = 0
End Function

Private Function GetField(ByVal sh As String, ByVal key As String, ByVal well As String, ByRef ok As Boolean, _
                          Optional ByVal quiet As Boolean = False) As Variant
    Dim r As Long, c As Long, v As Variant
    ok = False
    r = WellRow(sh, well)
    c = KeyCol(sh, key)
    If r = 0 Or c = 0 Then
        LogLine well, "FIELD", sh & "!" & key, "", "Field or well not found"
        Exit Function
    End If
    v = ThisWorkbook.Worksheets(sh).Cells(r, c).Value
    If IsError(v) Then
        LogLine well, "FIELD", sh & "!" & key, "", "Cell holds an error value"
        Exit Function
    End If
    If IsEmpty(v) Or CStr(v) = "" Or CStr(v) = "n/a" Then
        If Not quiet Then LogLine well, "FIELD", sh & "!" & key, "", "Cell is blank / n/a - not sent"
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
        LogLine well, "FIELD", sh & "!" & key, v, "Field or well not found - not written"
        Exit Sub
    End If
    ThisWorkbook.Worksheets(sh).Cells(r, c).Value = v
End Sub

Private Function WellType(ByVal well As String) As String
    Dim ok As Boolean, t As String
    t = UCase$(CStr(GetField(SH_WELLS, "TYPE", well, ok)))
    If InStr(1, t, "GAS") > 0 Then WellType = "GAS" Else WellType = "WATER"
End Function

Private Function RunWells() As Collection
    Dim ws As Worksheet, wc As Long, rc As Long, r As Long, col As New Collection
    Set ws = ThisWorkbook.Worksheets(SH_WELLS)
    wc = KeyCol(SH_WELLS, "WELL")
    rc = KeyCol(SH_WELLS, "RUN")
    r = KeyRow(SH_WELLS) + 1
    Do While Len(Trim$(CStr(ws.Cells(r, wc).Value))) > 0
        If UCase$(Trim$(CStr(ws.Cells(r, rc).Value))) = "Y" Then col.Add Trim$(CStr(ws.Cells(r, wc).Value))
        r = r + 1
    Loop
    Set RunWells = col
End Function

Private Function WellFile(ByVal well As String) As String
    Dim ok As Boolean, f As String
    f = CStr(GetField(SH_WELLS, "PROSPER_FILE", well, ok))
    If InStr(1, f, ":") > 0 Or Left$(f, 2) = "\\" Then
        WellFile = f
    Else
        WellFile = Folder() & "\" & f
    End If
End Function

'------------------------------------------------------------------------------
' Prosper_Map access
'------------------------------------------------------------------------------
Private Function MapApplies(ByVal applies As String, ByVal wtype As String) As Boolean
    applies = UCase$(Trim$(applies))
    MapApplies = (applies = "ALL" Or applies = wtype)
End Function

' Find the tag for a key / direction / well type. Returns "" if not active.
Private Function MapTag(ByVal key As String, ByVal direction As String, ByVal wtype As String, _
                        Optional ByRef sh As String, Optional ByRef fld As String) As String
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Worksheets(SH_MAP)
    For r = MAP_FIRST To MAP_LAST
        If UCase$(Trim$(CStr(ws.Cells(r, 1).Value))) = "Y" _
           And UCase$(Trim$(CStr(ws.Cells(r, 2).Value))) = UCase$(direction) _
           And UCase$(Trim$(CStr(ws.Cells(r, 4).Value))) = UCase$(key) _
           And MapApplies(CStr(ws.Cells(r, 3).Value), wtype) Then
            sh = Trim$(CStr(ws.Cells(r, 5).Value))
            fld = Trim$(CStr(ws.Cells(r, 6).Value))
            MapTag = Trim$(CStr(ws.Cells(r, 7).Value))
            Exit Function
        End If
    Next r
    MapTag = ""
End Function

' Apply every active map row of one direction for a well.
' PUSH / RUN : Excel field -> SetValue.   RESULT : GetValue -> Excel field.
Private Function ApplyMap(ByVal direction As String, ByVal well As String) As Boolean
    Dim ws As Worksheet, r As Long, wtype As String, tag As String, sh As String, fld As String
    Dim v As Variant, ok As Boolean, s As String, allOk As Boolean
    Set ws = ThisWorkbook.Worksheets(SH_MAP)
    wtype = WellType(well)
    allOk = True
    For r = MAP_FIRST To MAP_LAST
        If UCase$(Trim$(CStr(ws.Cells(r, 1).Value))) = "Y" _
           And UCase$(Trim$(CStr(ws.Cells(r, 2).Value))) = direction _
           And MapApplies(CStr(ws.Cells(r, 3).Value), wtype) Then
            sh = Trim$(CStr(ws.Cells(r, 5).Value))
            fld = Trim$(CStr(ws.Cells(r, 6).Value))
            tag = Trim$(CStr(ws.Cells(r, 7).Value))
            If Len(tag) = 0 Or Left$(tag, 1) = "(" Then GoTo nxt
            Select Case direction
                Case "PUSH", "RUN"
                    v = GetField(sh, fld, well, ok)
                    If ok Then
                        If Not DoSet(tag, v, well) Then allOk = False
                    End If
                Case "RESULT"
                    s = DoGet(tag, well, ok)
                    If ok Then SetField sh, fld, well, ToNum(s) Else allOk = False
            End Select
        End If
nxt:
    Next r
    ApplyMap = allOk
End Function

Private Function OpenWell(ByVal well As String) As Boolean
    Dim f As String
    f = WellFile(well)
    If Len(Dir$(f)) = 0 Then
        LogLine well, "OPEN", f, "", "File not found"
        OpenWell = False
        Exit Function
    End If
    OpenWell = DoSlowCmd(Replace(Ctl(7), "{file}", f), well)
End Function

Private Sub SaveWellIfWanted(ByVal well As String)
    If UCase$(Ctl(10)) = "Y" Then DoSlowCmd Replace(Ctl(8), "{file}", WellFile(well)), well
End Sub

Private Function RunCalc(ByVal well As String) As Boolean
    RunCalc = DoSlowCmd(Ctl(9), well)
End Function

Private Sub WriteResult(ByVal well As String, ByVal action As String, ByVal status As String)
    SetField SH_RES, "RUN_TIME", well, Now
    SetField SH_RES, "ACTION", well, action
    SetField SH_RES, "STATUS", well, status
End Sub

' Read the current PI from PROSPER into Prosper_Results (uses the PUSH row of the knob key).
Private Sub ReadPI(ByVal well As String)
    Dim tag As String, ok As Boolean, s As String
    tag = MapTag(Ctl(12), "PUSH", WellType(well))
    If Len(tag) = 0 Or Left$(tag, 1) = "(" Then Exit Sub
    s = DoGet(tag, well, ok)
    If ok Then SetField SH_RES, "PR_PI", well, ToNum(s)
End Sub

Private Sub Begin(ByVal title As String)
    gErrors = 0
    Application.ScreenUpdating = False
    SetStatus title & " ..."
End Sub

Private Sub Finish(ByVal title As String)
    Application.ScreenUpdating = True
    Application.Calculate
    If gErrors = 0 Then
        SetStatus title & " - completed, no errors."
    Else
        SetStatus title & " - completed with " & gErrors & " error(s). See Log sheet."
    End If
    Disconnect
    MsgBox ThisWorkbook.Worksheets(SH_CTRL).Range("C23").Value, IIf(gErrors = 0, vbInformation, vbExclamation)
End Sub

'==============================================================================
' PUBLIC MACROS
'==============================================================================
Public Sub PushInputs()
    Dim w As Variant, ok As Boolean
    If Not Connect() Then Exit Sub
    Begin "Push inputs"
    For Each w In RunWells()
        SetStatus "Push inputs: " & w
        If OpenWell(CStr(w)) Then
            ok = ApplyMap("PUSH", CStr(w))
            SaveWellIfWanted CStr(w)
            WriteResult CStr(w), "PUSH", IIf(ok, "Inputs pushed", "Push finished with errors - see Log")
        Else
            WriteResult CStr(w), "PUSH", "Could not open PROSPER file"
        End If
    Next w
    Finish "Push inputs"
End Sub

Public Sub PullInputs()
    Dim w As Variant, ws As Worksheet, mp As Worksheet, r As Long, out As Long
    Dim wtype As String, tag As String, sh As String, fld As String, s As String, ok As Boolean
    Dim xv As Variant, pv As Variant, okF As Boolean
    If Not Connect() Then Exit Sub
    Begin "Pull inputs"
    Set ws = ThisWorkbook.Worksheets(SH_RB)
    Set mp = ThisWorkbook.Worksheets(SH_MAP)
    ws.Range("A4:G" & Application.Max(4, ws.Rows.Count)).ClearContents
    out = 4
    For Each w In RunWells()
        SetStatus "Pull inputs: " & w
        If OpenWell(CStr(w)) Then
            wtype = WellType(CStr(w))
            For r = MAP_FIRST To MAP_LAST
                If UCase$(Trim$(CStr(mp.Cells(r, 1).Value))) = "Y" _
                   And UCase$(Trim$(CStr(mp.Cells(r, 2).Value))) = "PULL" _
                   And MapApplies(CStr(mp.Cells(r, 3).Value), wtype) Then
                    sh = Trim$(CStr(mp.Cells(r, 5).Value))
                    fld = Trim$(CStr(mp.Cells(r, 6).Value))
                    tag = Trim$(CStr(mp.Cells(r, 7).Value))
                    If Len(tag) > 0 And Left$(tag, 1) <> "(" Then
                        s = DoGet(tag, CStr(w), ok)
                        pv = ToNum(s)
                        xv = GetField(sh, fld, CStr(w), okF)
                        ws.Cells(out, 1).Value = w
                        ws.Cells(out, 2).Value = mp.Cells(r, 4).Value
                        ws.Cells(out, 3).Value = tag
                        ws.Cells(out, 4).Value = IIf(ok, pv, "GET FAILED")
                        ws.Cells(out, 5).Value = IIf(okF, xv, "")
                        If ok And okF Then
                            If IsNumeric(pv) And IsNumeric(xv) Then ws.Cells(out, 6).Value = pv - xv
                        End If
                        ws.Cells(out, 7).Value = Now
                        ws.Cells(out, 7).NumberFormat = "dd-mmm-yyyy hh:mm"
                        out = out + 1
                        ' Optional overwrite of Excel inputs (Wells sheet only; Calibration holds formulas)
                        If ok And UCase$(Ctl(20)) = "Y" And sh = SH_WELLS Then SetField sh, fld, CStr(w), pv
                    End If
                End If
            Next r
            WriteResult CStr(w), "PULL", "Inputs read back to Prosper_Readback"
        Else
            WriteResult CStr(w), "PULL", "Could not open PROSPER file"
        End If
    Next w
    Finish "Pull inputs"
End Sub

Public Sub RunAtTestIWHP()
    Dim w As Variant, ok As Boolean
    If Not Connect() Then Exit Sub
    Begin "Run at test IWHP"
    For Each w In RunWells()
        SetStatus "Run at test IWHP: " & w
        If OpenWell(CStr(w)) Then
            ok = ApplyMap("RUN", CStr(w))
            If ok Then ok = RunCalc(CStr(w))
            If ok Then ok = ApplyMap("RESULT", CStr(w))
            ReadPI CStr(w)
            SetField SH_RES, "ITER", CStr(w), Empty
            SetField SH_RES, "ERR", CStr(w), Empty
            WriteResult CStr(w), "RUN", IIf(ok, "System calc OK", "Run finished with errors - see Log")
        Else
            WriteResult CStr(w), "RUN", "Could not open PROSPER file"
        End If
    Next w
    Finish "Run at test IWHP"
End Sub

' Secant search on the PI tag so that the PROSPER rate at test IWHP equals the test rate.
Private Function CalibrateOne(ByVal well As String) As String
    Dim wtype As String, piTag As String, rateTag As String, target As Variant
    Dim ok As Boolean, x0 As Double, x1 As Double, x2 As Double, f0 As Double, f1 As Double
    Dim q As Double, it As Long, maxIt As Long, tol As Double, s As String, v As Variant

    wtype = WellType(well)
    piTag = MapTag(Ctl(12), "PUSH", wtype)
    rateTag = MapTag(Ctl(13), "RESULT", wtype)
    If Len(piTag) = 0 Or Left$(piTag, 1) = "(" Or Len(rateTag) = 0 Then
        CalibrateOne = "No active PI / rate tag for " & wtype & " wells in Prosper_Map"
        Exit Function
    End If
    target = GetField(SH_CAL, Ctl(11), well, ok)
    If Not ok Or Not IsNumeric(target) Then
        CalibrateOne = "No test rate (check calibration window / QC)"
        Exit Function
    End If
    If target <= 0 Then
        CalibrateOne = "Test rate <= 0"
        Exit Function
    End If
    maxIt = CLng(Val(Ctl(15)))
    tol = Val(Ctl(14))
    If maxIt < 2 Then maxIt = 15
    If tol <= 0 Then tol = 0.002

    If Not ApplyMap("RUN", well) Then
        CalibrateOne = "Could not set run conditions"
        Exit Function
    End If

    ' Starting PI: native calibrated value if available, otherwise the value in PROSPER
    v = GetField(SH_CAL, "II_CAL", well, ok, True)
    If ok And IsNumeric(v) Then
        x0 = CDbl(v)
    Else
        s = DoGet(piTag, well, ok)
        x0 = Val(s)
    End If
    If x0 <= 0 Then x0 = 1

    ' Evaluate f(x0)
    If Not DoSet(piTag, x0, well) Then CalibrateOne = "Could not set PI": Exit Function
    If Not RunCalc(well) Then CalibrateOne = "Calc failed": Exit Function
    q = Val(DoGet(rateTag, well, ok))
    If Not ok Then CalibrateOne = "Could not read rate": Exit Function
    f0 = q / target - 1
    it = 1
    If Abs(f0) <= tol Then x1 = x0: f1 = f0: GoTo done
    ' First step: rate is roughly proportional to PI
    If q > 0 Then x1 = x0 * target / q Else x1 = x0 * 2

    Do
        If Not DoSet(piTag, x1, well) Then CalibrateOne = "Could not set PI": Exit Function
        If Not RunCalc(well) Then CalibrateOne = "Calc failed": Exit Function
        q = Val(DoGet(rateTag, well, ok))
        If Not ok Then CalibrateOne = "Could not read rate": Exit Function
        f1 = q / target - 1
        it = it + 1
        If Abs(f1) <= tol Or it >= maxIt Then Exit Do
        If f1 = f0 Then Exit Do
        x2 = x1 - f1 * (x1 - x0) / (f1 - f0)
        If x2 <= 0 Then x2 = x1 / 2
        x0 = x1: f0 = f1: x1 = x2
    Loop
done:
    SetField SH_RES, "PR_PI", well, x1
    SetField SH_RES, "ITER", well, it
    SetField SH_RES, "ERR", well, f1
    ApplyMap "RESULT", well
    SaveWellIfWanted well
    If Abs(f1) <= tol Then
        CalibrateOne = "Calibrated: PI = " & Format$(x1, "0.000") & " in " & it & " runs"
    Else
        CalibrateOne = "NOT converged after " & it & " runs (error " & Format$(f1, "0.0%") & ")"
        gErrors = gErrors + 1
    End If
End Function

Public Sub CalibratePI()
    Dim w As Variant, msg As String
    If Not Connect() Then Exit Sub
    Begin "Calibrate PI"
    For Each w In RunWells()
        SetStatus "Calibrate PI: " & w
        If OpenWell(CStr(w)) Then
            msg = CalibrateOne(CStr(w))
        Else
            msg = "Could not open PROSPER file"
        End If
        WriteResult CStr(w), "CALIBRATE", msg
    Next w
    Finish "Calibrate PI"
End Sub

Public Sub PushCalibrateAll()
    Dim w As Variant, msg As String
    If Not Connect() Then Exit Sub
    Begin "Push + calibrate"
    For Each w In RunWells()
        SetStatus "Push + calibrate: " & w
        If OpenWell(CStr(w)) Then
            If Not ApplyMap("PUSH", CStr(w)) Then LogLine CStr(w), "PUSH", "", "", "Some inputs not pushed"
            msg = CalibrateOne(CStr(w))
        Else
            msg = "Could not open PROSPER file"
        End If
        WriteResult CStr(w), "PUSH+CALIBRATE", msg
    Next w
    Finish "Push + calibrate"
End Sub

' Runs PROSPER for the selected well at each IWHP on Sensitivity!J2:N2 and
' writes rate / BHP next to the native operating points.
Public Sub WHPSensitivity()
    Dim ws As Worksheet, well As String, wtype As String, r As Long, hdrRow As Long
    Dim whpTag As String, rateTag As String, bhpTag As String, ok As Boolean, okR As Boolean
    Dim whp As Variant, i As Long
    If Not Connect() Then Exit Sub
    Begin "WHP sensitivity"
    Set ws = ThisWorkbook.Worksheets(SH_SENS)
    well = Ctl(18)
    wtype = WellType(well)
    whpTag = MapTag("IWHP", "RUN", wtype)
    rateTag = MapTag("RATE", "RESULT", wtype)
    bhpTag = MapTag("BHP", "RESULT", wtype)
    For r = 30 To 80
        If CStr(ws.Cells(r, 4).Value) = "IWHP (psig)" Then hdrRow = r: Exit For
    Next r
    If hdrRow = 0 Or Len(whpTag) = 0 Or Len(rateTag) = 0 Then
        LogLine well, "SENS", "", "", "Sensitivity table or IWHP / RATE tag not found"
    ElseIf OpenWell(well) Then
        ApplyMap "RUN", well          ' sets test IWHP and temperature first
        For i = 1 To 5
            r = hdrRow + i
            whp = ws.Cells(r, 4).Value
            ws.Cells(r, 7).ClearContents
            ws.Cells(r, 8).ClearContents
            If IsNumeric(whp) Then
                If DoSet(whpTag, whp, well) Then
                    If RunCalc(well) Then
                        ws.Cells(r, 7).Value = Val(DoGet(rateTag, well, okR))
                        If Len(bhpTag) > 0 Then ws.Cells(r, 8).Value = Val(DoGet(bhpTag, well, ok))
                    End If
                End If
            End If
        Next i
    End If
    Finish "WHP sensitivity (" & well & ")"
End Sub

Public Sub CreateFilesFromTemplate()
    Dim w As Variant, tpl As String, f As String, n As Long
    tpl = Ctl(6)
    If Len(Dir$(tpl)) = 0 Then
        MsgBox "Template not found: " & tpl, vbExclamation
        Exit Sub
    End If
    gErrors = 0
    For Each w In RunWells()
        f = WellFile(CStr(w))
        If Len(Dir$(f)) = 0 Then
            On Error Resume Next
            FileCopy tpl, f
            If Err.Number <> 0 Then
                LogLine CStr(w), "COPY", f, "", "Copy failed: " & Err.Description
            Else
                LogLine CStr(w), "COPY", f, "", "OK"
                n = n + 1
            End If
            On Error GoTo 0
        End If
    Next w
    SetStatus "Created " & n & " PROSPER file(s) from template."
    MsgBox ThisWorkbook.Worksheets(SH_CTRL).Range("C23").Value, vbInformation
End Sub

'------------------------------------------------------------------------------
' Re-import an RLIC status workbook (sheets with blocks Well|Date|Rate|IWHP|Choke|Remarks,
' header on row 2, data from row 3) into Daily_Monitor by well name and date.
'------------------------------------------------------------------------------
Public Sub ImportStatusData()
    Dim fn As Variant, src As Workbook, sws As Worksheet, dm As Worksheet
    Dim c As Long, lastC As Long, r As Long, wname As String, blk As Long
    Dim d0 As Date, d As Variant, dr As Long, lastDm As Long, n As Long, missing As String
    fn = Application.GetOpenFilename("Excel files (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls", , "Select RLIC status workbook")
    If VarType(fn) = vbBoolean Then Exit Sub
    Application.ScreenUpdating = False
    Set dm = ThisWorkbook.Worksheets(SH_DM)
    d0 = dm.Range("A5").Value
    lastDm = dm.Cells(dm.Rows.Count, 1).End(xlUp).Row
    Set src = Workbooks.Open(fn, ReadOnly:=True)
    For Each sws In src.Worksheets
        lastC = sws.Cells(2, sws.Columns.Count).End(xlToLeft).Column
        For c = 1 To lastC
            If Trim$(CStr(sws.Cells(2, c).Value)) = "Well" Then
                wname = Trim$(CStr(sws.Cells(3, c).Value))
                blk = DmBlock(dm, wname)
                If blk = 0 Then
                    missing = missing & " " & wname
                Else
                    dm.Range(dm.Cells(5, blk), dm.Cells(lastDm, blk + 1)).ClearContents
                    r = 3
                    Do While Len(Trim$(CStr(sws.Cells(r, c).Value))) > 0
                        d = sws.Cells(r, c + 1).Value
                        If IsDate(d) Then
                            dr = 5 + CLng(Int(CDate(d)) - CLng(d0))
                            If dr >= 5 And dr <= lastDm Then
                                If IsNumeric(sws.Cells(r, c + 2).Value) And Not IsEmpty(sws.Cells(r, c + 2).Value) Then _
                                    dm.Cells(dr, blk).Value = sws.Cells(r, c + 2).Value
                                If IsNumeric(sws.Cells(r, c + 3).Value) And Not IsEmpty(sws.Cells(r, c + 3).Value) Then _
                                    dm.Cells(dr, blk + 1).Value = sws.Cells(r, c + 3).Value
                                n = n + 1
                            End If
                        End If
                        r = r + 1
                    Loop
                End If
            End If
        Next c
    Next sws
    src.Close SaveChanges:=False
    Application.ScreenUpdating = True
    Application.Calculate
    SetStatus "Imported " & n & " daily rows." & IIf(Len(missing) > 0, " Wells not in Daily_Monitor:" & missing, "") & _
              " Dates outside " & Format$(d0, "dd-mmm-yyyy") & " .. " & Format$(dm.Cells(lastDm, 1).Value, "dd-mmm-yyyy") & " are ignored."
    MsgBox ThisWorkbook.Worksheets(SH_CTRL).Range("C23").Value, vbInformation
End Sub

Private Function DmBlock(ByVal dm As Worksheet, ByVal well As String) As Long
    Dim c As Long, lastC As Long
    lastC = dm.Cells(4, dm.Columns.Count).End(xlToLeft).Column
    For c = 2 To lastC
        If UCase$(Trim$(CStr(dm.Cells(3, c).Value))) = UCase$(well) Then DmBlock = c: Exit Function
    Next c
End Function

'------------------------------------------------------------------------------
Public Sub InstallButtons()
    Dim ws As Worksheet, b As Object, i As Long, L As Double, T As Double
    Dim macroNames As Variant, caps As Variant
    Set ws = ThisWorkbook.Worksheets(SH_CTRL)
    ws.Buttons.Delete
    macroNames = Array("CreateFilesFromTemplate", "PushInputs", "PullInputs", "RunAtTestIWHP", _
                  "CalibratePI", "PushCalibrateAll", "WHPSensitivity", "ImportStatusData")
    caps = Array("1. Create files from template", "2. Push inputs  (Excel -> PROSPER)", _
                 "3. Pull inputs  (PROSPER -> Readback)", "4. Run at test IWHP", _
                 "5. Calibrate PI to test rate", "Push + calibrate (all Run = Y)", _
                 "WHP sensitivity (selected well)", "Import status data")
    L = ws.Range("F4").Left
    T = ws.Range("F4").Top
    For i = LBound(macroNames) To UBound(macroNames)
        Set b = ws.Buttons.Add(L, T + i * 30, 240, 24)
        b.OnAction = "'" & ThisWorkbook.Name & "'!" & macroNames(i)
        b.Caption = caps(i)
    Next i
    MsgBox "Buttons installed on the Control sheet.", vbInformation
End Sub

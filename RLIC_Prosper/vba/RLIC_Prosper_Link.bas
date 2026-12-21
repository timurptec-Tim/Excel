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
'   PushInputs              - Excel -> PROSPER (PUSH rows), saves if Control!C10 = Y
'   PullInputs              - PROSPER -> Prosper_Readback (PULL rows)
'   RunAtTestIWHP           - sets RUN rows, runs the System calc, reads RESULT rows
'   CalibratePI             - tunes the PI tag until the PROSPER rate = test rate
'   PushCalibrateAll        - PushInputs + CalibratePI in one pass per well
'   WHPSensitivity          - runs PROSPER at the IWHP cases on Sensitivity!J2:N2
'   ImportStatusData        - loads an RLIC status workbook into Daily_Monitor
'
' Every time a .Out file is opened, the Excel inputs are re-pushed when
' Control!C21 = Y. Unsaved pushes are therefore never lost when the next macro
' reopens the file.
'==============================================================================
Option Explicit

Private Server As Object
Private gErrors As Long
Private gWarnings As Long
Private gBusy As Boolean
Private gAbort As Boolean
Private gCalcMode As Long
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
    IsNumText = (digits > 0)
End Function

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
    Folder = Ctl(5)
    If Right$(Folder, 1) = "\" Then Folder = Left$(Folder, Len(Folder) - 1)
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
    NextLogRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If NextLogRow < 4 Then NextLogRow = 4
End Function

' Keep the Log sheet bounded: above 50,000 entries, keep the newest 20,000.
' Also fixes the next free Log row for this macro run.
Private Sub TrimLog()
    Dim ws As Worksheet, lastR As Long
    Set ws = ThisWorkbook.Worksheets(SH_LOG)
    lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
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
    gCalcMode = Application.Calculation
    Application.Calculate                       ' make sure every value read is current
    Application.Calculation = xlCalculationManual
    TrimLog
    Application.ScreenUpdating = False
    SetStatus title & " ..."
    StartMacro = True
End Function

Private Sub EndMacro(ByVal title As String)
    Dim msg As String
    On Error Resume Next
    Set Server = Nothing
    Application.Calculation = gCalcMode
    Application.Calculate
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
    LogLine well, "CMD", cmd, "", "VBA error: " & Err.Description
    DoSlowCmd = False
End Function

Private Function DoSet(ByVal tag As String, ByVal v As Variant, ByVal well As String) As Boolean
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
    ok = False
    On Error GoTo fail
    s = CStr(Server.GetValue(tag))
    lErr = Server.GetLastError(GetAppName(tag))
    If lErr > 0 Then
        LogLine well, "GET", tag, "", ErrText(lErr)
    Else
        LogLine well, "GET", tag, s, "OK"
        ok = True
    End If
    DoGet = s
    Exit Function
fail:
    LogLine well, "GET", tag, "", "VBA error: " & Err.Description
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
    Dim ws As Worksheet, c As Long, lastC As Long, kr As Long
    If Not SheetExists(sh) Then Exit Function
    Set ws = ThisWorkbook.Worksheets(sh)
    kr = KeyRow(sh)
    lastC = ws.Cells(kr, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastC
        If UCase$(SafeStr(ws.Cells(kr, c).Value)) = UCase$(key) Then
            KeyCol = c
            Exit Function
        End If
    Next c
End Function

Private Function WellRow(ByVal sh As String, ByVal well As String) As Long
    Dim ws As Worksheet, wc As Long, r As Long, lastR As Long
    wc = KeyCol(sh, "WELL")
    If wc = 0 Then Exit Function
    Set ws = ThisWorkbook.Worksheets(sh)
    lastR = ws.Cells(ws.Rows.Count, wc).End(xlUp).Row
    For r = KeyRow(sh) + 1 To lastR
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
    ElseIf InStr(1, f, ":") > 0 Or Left$(f, 2) = "\\" Then
        WellFile = f
    Else
        WellFile = Folder() & "\" & f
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

' Apply every active map row of one direction for a well.
' PUSH / RUN : Excel field -> SetValue.   RESULT : GetValue -> Excel field.
' Returns False if any value was missing or any call failed.
Private Function ApplyMap(ByVal direction As String, ByVal well As String) As Boolean
    Dim ws As Worksheet, r As Long, wtype As String, tag As String, sh As String, fld As String
    Dim v As Variant, ok As Boolean, s As String, allOk As Boolean
    Set ws = ThisWorkbook.Worksheets(SH_MAP)
    wtype = WellType(well)
    allOk = True
    For r = MAP_FIRST To MAP_LAST
        If UCase$(SafeStr(ws.Cells(r, 1).Value)) = "Y" _
           And UCase$(SafeStr(ws.Cells(r, 2).Value)) = direction Then
            If MapApplies(SafeStr(ws.Cells(r, 3).Value), wtype) Then
                sh = SafeStr(ws.Cells(r, 5).Value)
                fld = SafeStr(ws.Cells(r, 6).Value)
                tag = SafeStr(ws.Cells(r, 7).Value)
                If TagUsable(tag) Then
                    Select Case direction
                        Case "PUSH", "RUN"
                            v = GetField(sh, fld, well, ok)
                            If ok Then
                                If Not DoSet(tag, v, well) Then allOk = False
                            Else
                                allOk = False
                            End If
                        Case "RESULT"
                            s = DoGet(tag, well, ok)
                            If ok Then
                                SetField sh, fld, well, ToNum(s)
                            Else
                                allOk = False
                            End If
                    End Select
                End If
            End If
        End If
    Next r
    ApplyMap = allOk
End Function

Private Function OpenWell(ByVal well As String) As Boolean
    Dim f As String
    f = WellFile(well)
    If Len(f) = 0 Then
        LogLine well, "OPEN", "", "", "No PROSPER file name on Wells sheet"
        Exit Function
    End If
    If Not FileExists(f) Then
        LogLine well, "OPEN", f, "", "File not found"
        Exit Function
    End If
    OpenWell = DoSlowCmd(Replace(Ctl(7), "{file}", f), well)
End Function

' Open the well file and (Control!C21 = Y) re-push the Excel inputs.
Private Function PrepareWell(ByVal well As String) As Boolean
    If Not OpenWell(well) Then Exit Function
    If UCase$(Ctl(21)) = "Y" Then
        If Not ApplyMap("PUSH", well) Then LogLine well, "PUSH", "", "", "WARN: some inputs were not pushed"
    End If
    PrepareWell = Not gAbort
End Function

Private Function SaveWell(ByVal well As String) As Boolean
    SaveWell = DoSlowCmd(Replace(Ctl(8), "{file}", WellFile(well)), well)
End Function

Private Function RunCalc(ByVal well As String) As Boolean
    RunCalc = DoSlowCmd(Ctl(9), well)
End Function

Private Sub WriteResult(ByVal well As String, ByVal action As String, ByVal status As String)
    SetField SH_RES, "RUN_TIME", well, Now
    SetField SH_RES, "ACTION", well, action
    SetField SH_RES, "STATUS", well, status
End Sub

' Clear the per-run result fields (not PR_PI, which feeds Calibration!PI_PUSH).
Private Sub ClearRunResults(ByVal well As String)
    SetField SH_RES, "PR_RATE", well, Empty
    SetField SH_RES, "PR_BHP", well, Empty
    SetField SH_RES, "ITER", well, Empty
    SetField SH_RES, "ERR", well, Empty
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
            If OpenWell(CStr(w)) Then
                ok = ApplyMap("PUSH", CStr(w))
                msg = IIf(ok, "Inputs pushed", "Push finished with missing values / errors - see Log")
                If UCase$(Ctl(10)) = "Y" Then
                    If Not SaveWell(CStr(w)) Then msg = msg & "; SAVE FAILED"
                Else
                    msg = msg & " (not saved - PROSPER memory only, Control!C10 = N)"
                End If
                WriteResult CStr(w), "PUSH", msg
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
    ws.Range(ws.Cells(4, 1), ws.Cells(Application.Max(4, ws.Cells(ws.Rows.Count, 1).End(xlUp).Row), 7)).ClearContents
    out = 4
    If Connect() Then
        For Each w In RunWells()
            If gAbort Then Exit For
            SetStatus T & ": " & w
            If OpenWell(CStr(w)) Then
                wtype = WellType(CStr(w))
                For r = MAP_FIRST To MAP_LAST
                    If UCase$(SafeStr(mp.Cells(r, 1).Value)) = "Y" _
                       And UCase$(SafeStr(mp.Cells(r, 2).Value)) = "PULL" Then
                        If MapApplies(SafeStr(mp.Cells(r, 3).Value), wtype) Then
                            sh = SafeStr(mp.Cells(r, 5).Value)
                            fld = SafeStr(mp.Cells(r, 6).Value)
                            tag = SafeStr(mp.Cells(r, 7).Value)
                            If TagUsable(tag) Then
                                s = DoGet(tag, CStr(w), ok)
                                pv = ToNum(s)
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
                                ' Optional overwrite of Excel inputs (Wells sheet only; Calibration holds formulas)
                                If ok And UCase$(Ctl(20)) = "Y" And sh = SH_WELLS Then SetField sh, fld, CStr(w), pv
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
                If Not ApplyMap("RUN", CStr(w)) Then
                    msg = "Run conditions missing (test IWHP / temperature) - calculation skipped"
                    LogLine CStr(w), "RUN", "", "", msg
                ElseIf Not RunCalc(CStr(w)) Then
                    msg = "System calculation failed - see Log"
                ElseIf Not ApplyMap("RESULT", CStr(w)) Then
                    msg = "Calculation done but some results could not be read - see Log"
                Else
                    msg = "System calc OK"
                End If
                ReadPI CStr(w)
                WriteResult CStr(w), "RUN", msg
            Else
                WriteResult CStr(w), "RUN", "Could not open / prepare PROSPER file"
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
' kept in PROSPER and saved; otherwise the original PI is restored.
' Returns a status message; failures are logged as errors, skips as warnings.
Private Function CalibrateOne(ByVal well As String) As String
    Dim wtype As String, piTag As String, rateTag As String, target As Variant, v As Variant
    Dim ok As Boolean, x0 As Double, x1 As Double, x2 As Double, f0 As Double, f1 As Double
    Dim xBest As Double, fBest As Double, piOrig As Double, haveOrig As Boolean
    Dim it As Long, maxIt As Long, tol As Double, msg As String, converged As Boolean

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
        CalibrateOne = CalFail(well, "No test rate (check calibration window / QC)")
        Exit Function
    End If
    If Not IsNum(target) Then
        CalibrateOne = CalFail(well, "Test rate is not a number")
        Exit Function
    End If
    If target <= 0 Then
        CalibrateOne = CalFail(well, "Test rate <= 0")
        Exit Function
    End If
    maxIt = CLng(CtlNum(15, 15))
    If maxIt < 2 Then maxIt = 2
    tol = CtlNum(14, 0.002)

    If Not ApplyMap("RUN", well) Then
        CalibrateOne = CalFail(well, "Run conditions missing (test IWHP / temperature)")
        Exit Function
    End If

    ' PI currently in PROSPER (restored if calibration does not converge)
    piOrig = DoGetNum(piTag, well, haveOrig)

    ' Starting PI: native calibrated value if available, otherwise the PROSPER value
    v = GetField(SH_CAL, "II_CAL", well, ok, True)
    If ok And IsNum(v) Then
        x0 = CDbl(v)
    ElseIf haveOrig Then
        x0 = piOrig
    End If
    If x0 <= 0 Then x0 = 1

    If Not EvalAtPI(well, piTag, rateTag, x0, target, f0) Then
        CalibrateOne = CalFail(well, "PROSPER evaluation failed at start PI")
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
                CalibrateOne = CalFail(well, "PROSPER evaluation failed during iteration " & it + 1)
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
                CalibrateOne = CalFail(well, "PROSPER evaluation failed at best PI")
                GoTo restore
            End If
        End If
        ApplyMap "RESULT", well
        SetField SH_RES, "PR_PI", well, xBest
        SetField SH_RES, "ITER", well, it
        SetField SH_RES, "ERR", well, fBest
        msg = "Calibrated: PI = " & Format$(xBest, "0.000") & " in " & it & " runs"
        If UCase$(Ctl(10)) = "Y" Then
            If Not SaveWell(well) Then msg = msg & "; SAVE FAILED"
        Else
            msg = msg & " (not saved, Control!C10 = N)"
        End If
        CalibrateOne = msg
        Exit Function
    End If
    SetField SH_RES, "ITER", well, it
    SetField SH_RES, "ERR", well, fBest
    CalibrateOne = CalFail(well, "NOT converged after " & it & " runs (best PI " & Format$(xBest, "0.000") & _
                    ", rate error " & Format$(fBest, "0.0%") & "). Original PI restored, file not saved." & _
                    " Check that the test rate is reachable at the test IWHP.")
restore:
    If haveOrig Then
        If DoSet(piTag, piOrig, well) Then
            SetField SH_RES, "PR_PI", well, piOrig
            If RunCalc(well) Then ApplyMap "RESULT", well
        End If
    End If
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
    Dim w As Variant
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    If Connect() Then
        For Each w In RunWells()
            If gAbort Then Exit For
            SetStatus T & ": " & w
            ClearRunResults CStr(w)
            If PrepareWell(CStr(w)) Then
                WriteResult CStr(w), "CALIBRATE", CalibrateOne(CStr(w))
            Else
                WriteResult CStr(w), "CALIBRATE", "Could not open / prepare PROSPER file"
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
    Dim w As Variant
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    If Connect() Then
        For Each w In RunWells()
            If gAbort Then Exit For
            SetStatus T & ": " & w
            ClearRunResults CStr(w)
            If OpenWell(CStr(w)) Then
                If Not ApplyMap("PUSH", CStr(w)) Then LogLine CStr(w), "PUSH", "", "", "WARN: some inputs were not pushed"
                WriteResult CStr(w), "PUSH+CALIBRATE", CalibrateOne(CStr(w))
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
    Dim whp As Variant, i As Long, q As Double, b As Double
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
        For i = 1 To 5
            ws.Cells(hdrRow + i, 7).ClearContents
            ws.Cells(hdrRow + i, 8).ClearContents
        Next i
        If PrepareWell(well) Then
            If Not ApplyMap("RUN", well) Then LogLine well, "SENS", "", "", "WARN: some run conditions not set"
            For i = 1 To 5
                If gAbort Then Exit For
                r = hdrRow + i
                whp = ws.Cells(r, 4).Value
                If IsNum(whp) Then
                    If DoSet(whpTag, whp, well) Then
                        If RunCalc(well) Then
                            q = DoGetNum(rateTag, well, ok)
                            If ok Then ws.Cells(r, 7).Value = q
                            If Len(bhpTag) > 0 Then
                                b = DoGetNum(bhpTag, well, ok)
                                If ok Then ws.Cells(r, 8).Value = b
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    End If
done:
    EndMacro T & " (" & well & ")"
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

Public Sub CreateFilesFromTemplate()
    Const T As String = "Create files from template"
    Dim w As Variant, tpl As String, f As String, n As Long
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail
    tpl = Ctl(6)
    If Not FileExists(tpl) Then
        LogLine "", "COPY", tpl, "", "Template not found"
    Else
        For Each w In RunWells()
            f = WellFile(CStr(w))
            If Len(f) = 0 Then
                LogLine CStr(w), "COPY", "", "", "No PROSPER file name on Wells sheet"
            ElseIf Not FileExists(f) Then
                On Error Resume Next
                FileCopy tpl, f
                If Err.Number <> 0 Then
                    LogLine CStr(w), "COPY", f, "", "Copy failed: " & Err.Description
                    Err.Clear
                Else
                    LogLine CStr(w), "COPY", f, "", "OK"
                    n = n + 1
                End If
                On Error GoTo fail
            End If
        Next w
        LogLine "", "COPY", tpl, n, "OK"
    End If
done:
    EndMacro T & " (" & n & " file(s) created)"
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

'------------------------------------------------------------------------------
' Load an RLIC status workbook into Daily_Monitor.
' Source layout: on each sheet, row 2 holds block headers Well|Date|Rate|IWHP|...,
' data from row 3. The source is read into memory and closed before Daily_Monitor
' is touched. Only the dates present in the file are overwritten (a blank rate /
' IWHP for an imported date clears that cell); other dates keep their values.
' Dates outside the Daily_Monitor date range are counted and ignored.
'------------------------------------------------------------------------------
Public Sub ImportStatusData()
    Const T As String = "Import status data"
    Dim fn As Variant, src As Workbook, sws As Worksheet, dm As Worksheet
    Dim c As Long, lastC As Long, lastR As Long, r As Long, wname As String, blk As Long
    Dim d0 As Long, nDays As Long, lastDm As Long, idx As Long, dn As Long, dmLastC As Long
    Dim hdrArr As Variant, srcArr As Variant, dstArr As Variant, d As Variant, rv As Variant, pv As Variant
    Dim blocks As New Collection, item As Variant, clears As Collection, k As Variant
    Dim nRows As Long, nOut As Long, nBlocks As Long, missing As String
    fn = Application.GetOpenFilename("Excel files (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls", , "Select RLIC status workbook")
    If VarType(fn) = vbBoolean Then Exit Sub
    If Not StartMacro(T) Then Exit Sub
    On Error GoTo fail

    ' 1. Daily_Monitor layout (read before any other workbook is opened)
    Set dm = ThisWorkbook.Worksheets(SH_DM)
    d0 = CLng(dm.Range("A5").Value)
    lastDm = dm.Cells(dm.Rows.Count, 1).End(xlUp).Row
    nDays = lastDm - 4
    dmLastC = dm.Cells(4, dm.Columns.Count).End(xlToLeft).Column
    hdrArr = dm.Range(dm.Cells(3, 1), dm.Cells(4, dmLastC)).Value

    ' 2. Read every Well block of the source into memory, then close it
    Set src = Workbooks.Open(CStr(fn), ReadOnly:=True)
    For Each sws In src.Worksheets
        lastC = sws.Cells(2, sws.Columns.Count).End(xlToLeft).Column
        For c = 1 To lastC
            If SafeStr(sws.Cells(2, c).Value) = "Well" Then
                lastR = sws.Cells(sws.Rows.Count, c + 1).End(xlUp).Row
                If lastR >= 3 Then
                    blocks.Add Array(sws.Name & " col " & c, sws.Range(sws.Cells(3, c), sws.Cells(lastR, c + 3)).Value)
                End If
            End If
        Next c
    Next sws
    src.Close SaveChanges:=False
    Set src = Nothing

    ' 3. Merge each block into Daily_Monitor
    For Each item In blocks
        srcArr = item(1)
        wname = ""
        For r = 1 To UBound(srcArr, 1)
            wname = SafeStr(srcArr(r, 1))
            If Len(wname) > 0 Then Exit For
        Next r
        If Len(wname) = 0 Then
            LogLine "", "IMPORT", CStr(item(0)), "", "WARN: block has no well name - skipped"
        Else
            blk = DmBlock(hdrArr, wname)
            If blk = 0 Then
                missing = missing & " " & wname
            Else
                nBlocks = nBlocks + 1
                Set clears = New Collection
                dstArr = dm.Range(dm.Cells(5, blk), dm.Cells(lastDm, blk + 1)).Value
                For r = 1 To UBound(srcArr, 1)
                    If SafeStr(srcArr(r, 1)) = "" Or UCase$(SafeStr(srcArr(r, 1))) = UCase$(wname) Then
                        d = srcArr(r, 2)
                        dn = -1
                        If IsError(d) Or IsEmpty(d) Then
                            dn = -1
                        ElseIf IsDate(d) Then
                            dn = CLng(Int(CDbl(CDate(d))))
                        ElseIf IsNum(d) Then
                            dn = CLng(Int(CDbl(d)))
                        End If
                        If dn > 0 Then
                            idx = dn - d0 + 1
                            If idx >= 1 And idx <= nDays Then
                                rv = srcArr(r, 3)
                                pv = srcArr(r, 4)
                                If IsNum(rv) Then
                                    dstArr(idx, 1) = rv
                                Else
                                    dstArr(idx, 1) = Empty
                                    clears.Add Array(idx, 0)
                                End If
                                If IsNum(pv) Then
                                    dstArr(idx, 2) = pv
                                Else
                                    dstArr(idx, 2) = Empty
                                    clears.Add Array(idx, 1)
                                End If
                                nRows = nRows + 1
                            Else
                                nOut = nOut + 1
                            End If
                        End If
                    End If
                Next r
                dm.Range(dm.Cells(5, blk), dm.Cells(lastDm, blk + 1)).Value = dstArr
                For Each k In clears                ' blank source values: make sure the cell is empty
                    dm.Cells(4 + k(0), blk + k(1)).ClearContents
                Next k
                LogLine wname, "IMPORT", CStr(item(0)), "", "OK"
            End If
        End If
    Next item
    If Len(missing) > 0 Then LogLine "", "IMPORT", "", "", "WARN: wells not in Daily_Monitor:" & missing
    If nOut > 0 Then LogLine "", "IMPORT", "", nOut, "WARN: rows outside the Daily_Monitor date range were ignored"
done:
    On Error Resume Next
    If Not src Is Nothing Then src.Close SaveChanges:=False
    On Error GoTo 0
    EndMacro T & " (" & nBlocks & " well block(s), " & nRows & " daily rows)"
    Exit Sub
fail:
    RuntimeFail T
    Resume done
End Sub

' Column of the first cell of a well block, from the Daily_Monitor header array
' (row 1 of the array = sheet row 3 = well name, row 2 = sheet row 4 = "Rate").
Private Function DmBlock(ByVal hdrArr As Variant, ByVal well As String) As Long
    Dim c As Long
    If Len(well) = 0 Then Exit Function
    For c = 2 To UBound(hdrArr, 2)
        If UCase$(SafeStr(hdrArr(1, c))) = UCase$(well) And SafeStr(hdrArr(2, c)) = "Rate" Then
            DmBlock = c
            Exit Function
        End If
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
        b.OnAction = macroNames(i)
        b.Caption = caps(i)
    Next i
    MsgBox "Buttons installed on the Control sheet.", vbInformation
End Sub

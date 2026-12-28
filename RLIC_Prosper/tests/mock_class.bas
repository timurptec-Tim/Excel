Option VBASupport 1
Option ClassModule
Option Explicit
' Mock of Petex OpenServer: key/value store + simple water injector physics on CALC.
Private ks(2000) As String
Private vs(2000) As String
Private n As Long
Private lastErr As Long
Private busyLeft As Long
Public NoAsync As Boolean
Public FailCalcFor As String
Private curFile As String

Private Function FindK(ByVal k As String) As Long
    Dim i As Long
    For i = 0 To n - 1
        If ks(i) = k Then
            FindK = i
            Exit Function
        End If
    Next i
    FindK = -1
End Function
Private Sub SetKV(ByVal k As String, ByVal v As String)
    Dim i As Long
    i = FindK(k)
    If i < 0 Then
        ks(n) = k
        vs(n) = v
        n = n + 1
    Else
        vs(i) = v
    End If
End Sub
Private Function GetKV(ByVal k As String) As String
    Dim i As Long
    i = FindK(k)
    If i >= 0 Then GetKV = vs(i)
End Function
Private Sub Defaults()
    n = 0
    SetKV "PROSPER.SIN.IPR.Single.Pindex", "10"
    SetKV "PROSPER.SIN.IPR.Single.Pres", "2000"
    SetKV "PROSPER.SIN.IPR.Single.Tres", "160"
    SetKV "PROSPER.SIN.IPR.Single.Wc", "100"
    SetKV "PROSPER.PVT.Input.WatSal", "35000"
    SetKV "PROSPER.SIN.EQP.Devn.Data[1].Md", "4000"
    SetKV "PROSPER.SIN.EQP.Devn.Data[1].Tvd", "4100"
    SetKV "PROSPER.SIN.EQP.Down.Data[1].TID", "3.958"
    SetKV "PROSPER.ANL.SYS.Pres", "500"
    SetKV "PROSPER.SIN.EQP.Down.Data[1].TIR", "0.0006"
    SetKV "PROSPER.OUT.SYS.Results[0].Sol.Text", "No Solution"
    SetKV "PROSPER.OUT.SYS.Results[0].Sol.NoValue", "3.4E+35"
    SetKV "PROSPER.TEST.Empty", ""
End Sub
Public Function SetValue(ByVal tag As Variant, ByVal v As Variant) As Long
    If InStr(1, CStr(tag), "BADTAG") > 0 Then
        lastErr = 7
    Else
        SetKV CStr(tag), CStr(v)
        lastErr = 0
    End If
    SetValue = 0
End Function
Public Function GetValue(ByVal tag As Variant) As String
    Dim i As Long
    i = FindK(CStr(tag))
    If i < 0 Then
        lastErr = 2
        GetValue = ""
    Else
        lastErr = 0
        GetValue = vs(i)
    End If
End Function
Public Function GetLastError(ByVal app As Variant) As Long
    GetLastError = lastErr
End Function
Public Function GetErrorDescription(ByVal e As Variant) As String
    GetErrorDescription = "Mock error " & e
End Function
Public Function DoCommand(ByVal cmd As Variant) As Long
    Dim c As String
    c = CStr(cmd)
    lastErr = 0
    If InStr(1, c, "PROSPER.OPENFILE(") = 1 Then
        curFile = Mid(c, 19, Len(c) - 20)
        Defaults
        LoadState curFile
        DoCommand = 0
    ElseIf InStr(1, c, "PROSPER.SAVEFILE(") = 1 Then
        TS_Save Mid(c, 19, Len(c) - 20), Serialize()
        Dim fh As Integer                       ' touch the real file, as PROSPER would
        fh = FreeFile
        Open Mid(c, 19, Len(c) - 20) For Output As #fh
        Print #fh, "mock saved"
        Close #fh
        DoCommand = 0
    ElseIf c = "PROSPER.ANL.SYS.CALC" Then
        If FailCalcFor = "ESC" Then Err.Raise 18          ' as when Esc is pressed (Application.EnableCancelKey = xlErrorHandler)
        If Len(FailCalcFor) > 0 And InStr(1, curFile, FailCalcFor) > 0 Then
            DoCommand = 9
            lastErr = 9
        Else
            DoCalc
            DoCommand = 0
        End If
    Else
        DoCommand = 5
        lastErr = 5
    End If
End Function
Public Function DoCommandAsync(ByVal cmd As Variant) As Long
    If NoAsync Then Err.Raise 438, , "Object doesn't support this property or method"
    busyLeft = 3
    DoCommandAsync = DoCommand(cmd)
End Function
Public Function IsBusy(ByVal app As Variant) As Boolean
    If busyLeft > 0 Then
        busyLeft = busyLeft - 1
        IsBusy = True
    Else
        IsBusy = False
    End If
End Function
Private Sub DoCalc()
    Dim pin As Double, pres As Double, whp As Double, ph As Double, k As Double, a As Double, q As Double
    pin = Val(GetKV("PROSPER.SIN.IPR.Single.Pindex"))
    pres = Val(GetKV("PROSPER.SIN.IPR.Single.Pres"))
    whp = Val(GetKV("PROSPER.ANL.SYS.Pres"))
    ph = 63.8252 / 144 * Val(GetKV("PROSPER.SIN.EQP.Devn.Data[1].Tvd"))
    k = 0.0000009
    ' friction follows the roughness (Swamee-Jain at Re = 300,000); 0.0000009 at 0.0006 in
    Dim e As Double
    e = Val(GetKV("PROSPER.SIN.EQP.Down.Data[1].TIR"))
    If e <> 0.0006 And e > 0 Then k = k * (Log(0.0006 / 14.6446 + 5.74 / 300000 ^ 0.9) / Log(e / 14.6446 + 5.74 / 300000 ^ 0.9)) ^ 2
    a = whp + ph - pres
    If a <= 0 Then
        q = 0
    Else
        q = (Sqr(1 + 4 * pin * pin * k * a) - 1) / (2 * pin * k)
    End If
    SetKV "PROSPER.OUT.SYS.Results[0].Sol.LiqRate", Trim(Str(q))
    SetKV "PROSPER.OUT.SYS.Results[0].Sol.GasRate", Trim(Str(q / 300))
    SetKV "PROSPER.OUT.SYS.Results[0].Sol.BHP", Trim(Str(whp + ph - k * q * q))
End Sub

Private Function Serialize() As String
    Dim i As Long, out As String
    For i = 0 To n - 1
        out = out & ks(i) & Chr(1) & vs(i) & Chr(2)
    Next i
    Serialize = out
End Function
Private Sub LoadState(ByVal f As String)
    Dim s As String, parts, kv, i As Long
    s = TS_Load(f)
    If Len(s) = 0 Then Exit Sub
    parts = Split(s, Chr(2))
    For i = LBound(parts) To UBound(parts)
        If Len(parts(i)) > 0 Then
            kv = Split(parts(i), Chr(1))
            SetKV kv(0), kv(1)
        End If
    Next i
End Sub

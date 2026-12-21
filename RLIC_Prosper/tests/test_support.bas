Option VBASupport 1
Option Explicit
Public gNoAsync As Boolean
Public gFailCalc As String
Public gImportFile As String
Public gMsgs As String
Public gFiles(100) As String
Public gData(100) As String
Public gNF As Long

Public Function MakeMock() As Object
    Dim m As New MockOpenServer
    m.NoAsync = gNoAsync
    m.FailCalcFor = gFailCalc
    Set MakeMock = m
End Function
Public Sub TestMsg(Optional a, Optional b, Optional c)
    gMsgs = gMsgs & CStr(a) & " || "
End Sub
Public Sub TS_Save(ByVal f As String, ByVal d As String)
    Dim i As Long
    For i = 0 To gNF - 1
        If gFiles(i) = f Then
            gData(i) = d
            Exit Sub
        End If
    Next i
    gFiles(gNF) = f
    gData(gNF) = d
    gNF = gNF + 1
End Sub
Public Function TS_Load(ByVal f As String) As String
    Dim i As Long
    For i = 0 To gNF - 1
        If gFiles(i) = f Then
            TS_Load = gData(i)
            Exit Function
        End If
    Next i
End Function
Public Function TS_GetMsgs() As String
    TS_GetMsgs = gMsgs
    gMsgs = ""
End Function
Public Sub TS_Set(ByVal noAsync As Boolean, ByVal failCalc As String, ByVal importFile As String)
    gNoAsync = noAsync
    gFailCalc = failCalc
    gImportFile = importFile
End Sub
Public Sub TS_Reset()
    gNF = 0
End Sub
Public Function TS_Probe(ByVal k As Long) As String
    On Error GoTo bad
    Select Case k
        Case 1: TS_Probe = CStr(ThisWorkbook.Worksheets("Control").Cells(5, 3).Value)
        Case 2: Dim o As Object: Set o = MakeMock(): TS_Probe = CStr(o.DoCommand("PROSPER.ANL.SYS.CALC"))
        Case 3: TS_Probe = CStr(Application.International(xlDecimalSeparator))
        Case 4: TS_Probe = Dir$(ThisWorkbook.Worksheets("Control").Cells(5, 3).Value & "/XX-1.Out")
        Case 5: TS_Probe = CStr(ThisWorkbook.Worksheets("Wells").Cells(Rows.Count, 2).End(xlUp).Row)
    End Select
    Exit Function
bad:
    TS_Probe = "ERR " & Err.Number & " " & Err.Description
End Function
Public Function TS_Calc() As String
    TS_Calc = CStr(Application.Calculation) & " auto=" & CStr(xlCalculationAutomatic) & " manual=" & CStr(xlCalculationManual)
End Function
Public Sub TS_SetAuto()
    Application.Calculation = xlCalculationAutomatic
End Sub
Public Function TS_Dm() As String
    Dim dm As Object
    Set dm = ThisWorkbook.Worksheets("Daily_Monitor")
    TS_Dm = "[" & CStr(dm.Cells(3, 2).Value) & "] [" & CStr(dm.Cells(4, 2).Value) & "] cols=" & dm.Columns.Count & _
            " lastC=" & dm.Cells(4, dm.Columns.Count).End(xlToLeft).Column & " lastC3=" & dm.Cells(4, 200).End(xlToLeft).Column
End Function

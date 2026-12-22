Attribute VB_Name = "modModel"
Option Explicit
' Builds the Power Pivot data model (English-named source tables), relationships and DAX measures.
' Run once: BuildModel.  Re-run safe only after deleting the model (Data > Manage Data Model) and sheets M_*.

Private Function MkTable(ByVal nm As String, ByVal hdr As Variant, ByVal arr As Variant, ByVal n As Long) As ListObject
    Dim ws As Worksheet, i As Long, lo As ListObject
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("S_" & nm).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = "S_" & nm
    For i = 0 To UBound(hdr): ws.Cells(1, i + 1).Value = hdr(i): Next
    If n > 0 Then ws.Range("A2").Resize(n, UBound(hdr) + 1).Value = arr
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(n + 1, UBound(hdr) + 1), , xlYes)
    lo.Name = nm
    ws.Visible = xlSheetHidden
    Set MkTable = lo
End Function

Private Sub AddToModel(ByVal tn As String)
    ThisWorkbook.Connections.Add2 "WorksheetConnection_" & tn, "", "WORKSHEET;" & ThisWorkbook.FullName, tn, 7, True, False
End Sub

Private Sub meas(ByVal tbl As String, ByVal nm As String, ByVal f As String, Optional ByVal pct As Boolean = False)
    Dim m As Model, fmt As Object
    Set m = ThisWorkbook.Model
    If pct Then
        Set fmt = m.ModelFormatPercentageNumber(2)
    Else
        Set fmt = m.ModelFormatDecimalNumber(True, 2)
    End If
    On Error Resume Next
    m.ModelMeasures.Item(nm).Delete
    On Error GoTo 0
    m.ModelMeasures.Add nm, m.ModelTables(tbl), f, fmt
End Sub

Public Sub BuildModel()
    On Error GoTo fail
    Dim m As Model
    Dim p As ListObject, c As ListObject, a As Variant, r As Long, n As Long
    Dim o() As Variant, d As Object, mk As Variant, YM As String, i As Long
    Application.ScreenUpdating = False
    Set p = lo("tbl_Payroll")
    n = p.ListRows.Count
    a = p.DataBodyRange.Value
    ReDim o(1 To n, 1 To 14)
    Set d = CreateObject("Scripting.Dictionary")
    For r = 1 To n
        YM = Trim$(CStr(a(r, 1))): If Len(YM) = 7 Then d(YM) = 1
        o(r, 1) = YM: o(r, 2) = a(r, 2): o(r, 3) = a(r, 4): o(r, 4) = a(r, 6)
        o(r, 5) = a(r, 10): o(r, 6) = a(r, 17): o(r, 7) = a(r, 18): o(r, 8) = a(r, 19)
        o(r, 9) = a(r, 20): o(r, 10) = a(r, 21): o(r, 11) = a(r, 23): o(r, 12) = a(r, 25): o(r, 13) = a(r, 26): o(r, 14) = a(r, 24)
    Next
    MkTable "tM_Pay", Array("MonthKey", "Code", "Dept", "PayMethod", "WorkDays", "PaidDays", "Earned", "OTHours", "OTValue", "Bonus", "Penalty", "Loan", "Net", "Deduct"), o, n
    ThisWorkbook.Worksheets("S_tM_Pay").Range("A2").Resize(n, 1).NumberFormat = "@"
    ThisWorkbook.Worksheets("S_tM_Pay").Range("A2").Resize(n, 1).Value = ThisWorkbook.Worksheets("S_tM_Pay").Range("A2").Resize(n, 1).Value
    ' ---- cost fact
    Set c = lo("tbl_CostAlloc")
    n = c.ListRows.Count
    a = c.DataBodyRange.Value
    ReDim o(1 To n, 1 To 8)
    For r = 1 To n
        YM = Trim$(CStr(a(r, 1))): If Len(YM) = 7 Then d(YM) = 1
        o(r, 1) = YM: o(r, 2) = a(r, 2): o(r, 3) = a(r, 3): o(r, 4) = a(r, 4)
        o(r, 5) = a(r, 5): o(r, 6) = a(r, 6): o(r, 7) = a(r, 8): o(r, 8) = a(r, 10)
    Next
    MkTable "tM_Cost", Array("MonthKey", "Dept", "CostCenter", "Project", "WorkDays", "OTHours", "OTCost", "TotalCost"), o, n
    ' ---- month calendar
    mk = d.Keys
    n = d.Count
    ReDim o(1 To n, 1 To 5)
    For i = 1 To n
        o(i, 1) = mk(i - 1)
        o(i, 2) = DateSerial(CInt(Left$(mk(i - 1), 4)), CInt(Right$(mk(i - 1), 2)), 1)
        o(i, 3) = CInt(Left$(mk(i - 1), 4))
        o(i, 4) = CInt(Right$(mk(i - 1), 2))
        o(i, 5) = CInt(Left$(mk(i - 1), 4)) * 12 + CInt(Right$(mk(i - 1), 2))
    Next
    MkTable "tM_Cal", Array("MonthKey", "MonthStart", "Year", "MonthNo", "MonthIdx"), o, n
    With ThisWorkbook.Worksheets("S_tM_Cal")
        .Range("A2").Resize(n, 1).NumberFormat = "@"
        .Range("A2").Resize(n, 1).Value = .Range("A2").Resize(n, 1).Value
        .Range("B2").Resize(n, 1).NumberFormat = "yyyy-mm-dd"
    End With
    ' ---- load into model
    AddToModel "tM_Cal": AddToModel "tM_Pay": AddToModel "tM_Cost"
    Set m = ThisWorkbook.Model
    m.ModelRelationships.Add m.ModelTables("tM_Pay").ModelTableColumns("MonthKey"), m.ModelTables("tM_Cal").ModelTableColumns("MonthKey")
    m.ModelRelationships.Add m.ModelTables("tM_Cost").ModelTableColumns("MonthKey"), m.ModelTables("tM_Cal").ModelTableColumns("MonthKey")
    FinishModel
    Exit Sub
fail:
    Application.ScreenUpdating = True
    Ask "BuildModel error " & Err.Number & ": " & Err.Description
End Sub

Public Sub FinishModel()
    On Error GoTo fail
    Dim m As Model, d As Object, mk As Variant, i As Long
    Set m = ThisWorkbook.Model
    ' ---- measures
    meas "tM_Pay", "Net Pay", "SUM(tM_Pay[Net])"
    meas "tM_Pay", "Earned Wages", "SUM(tM_Pay[Earned])"
    meas "tM_Pay", "OT Value", "SUM(tM_Pay[OTValue])"
    meas "tM_Pay", "OT Hours", "SUM(tM_Pay[OTHours])"
    meas "tM_Pay", "Bonus Total", "SUM(tM_Pay[Bonus])"
    meas "tM_Pay", "Penalties", "SUM(tM_Pay[Penalty])"
    meas "tM_Pay", "Loan Deductions", "SUM(tM_Pay[Loan])"
    meas "tM_Pay", "Other Deductions", "SUM(tM_Pay[Deduct])"
    meas "tM_Pay", "Paid Days", "SUM(tM_Pay[PaidDays])"
    meas "tM_Pay", "Workers", "DISTINCTCOUNT(tM_Pay[Code])"
    meas "tM_Pay", "Avg Net Per Worker", "DIVIDE([Net Pay],[Workers])"
    meas "tM_Pay", "OT Share", "DIVIDE([OT Value],[Earned Wages]+[OT Value])", True
    meas "tM_Pay", "Net Pay Prev Month", "CALCULATE([Net Pay],FILTER(ALL(tM_Cal),tM_Cal[MonthIdx]=MAX(tM_Cal[MonthIdx])-1))"
    meas "tM_Pay", "Net Pay MoM %", "IF(HASONEVALUE(tM_Cal[MonthKey])&&[Net Pay Prev Month]>0,DIVIDE([Net Pay]-[Net Pay Prev Month],[Net Pay Prev Month]),BLANK())", True
    meas "tM_Pay", "Net Pay YTD", "CALCULATE([Net Pay],FILTER(ALL(tM_Cal),tM_Cal[Year]=MAX(tM_Cal[Year])&&tM_Cal[MonthIdx]<=MAX(tM_Cal[MonthIdx])))"
    meas "tM_Cost", "Project Cost", "SUM(tM_Cost[TotalCost])"
    meas "tM_Cost", "Project OT Cost", "SUM(tM_Cost[OTCost])"
    meas "tM_Cost", "Project Work Days", "SUM(tM_Cost[WorkDays])"
    meas "tM_Cost", "Cost Per Work Day", "DIVIDE([Project Cost],[Project Work Days])"
    meas "tM_Cost", "Active Projects", "DISTINCTCOUNT(tM_Cost[CostCenter])"
    ' ---- reconciliation sheet using cube functions
    Dim ws As Worksheet, nm As String, n As Long
    n = ThisWorkbook.Worksheets("S_tM_Cal").ListObjects(1).ListRows.Count
    mk = ThisWorkbook.Worksheets("S_tM_Cal").ListObjects(1).ListColumns(1).DataBodyRange.Value
    If Not IsArray(mk) Then Dim one1(1 To 1, 1 To 1) As Variant: one1(1, 1) = mk: mk = one1   ' a single month comes back as one value, not an array
    On Error Resume Next
    Application.DisplayAlerts = False: ThisWorkbook.Worksheets("M_Check").Delete: Application.DisplayAlerts = True
    On Error GoTo fail
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = "M_Check"
    ws.Range("A1:F1").Value = Array("Month", "Model Net Pay", "Payroll Net", "Diff", "Model Project Cost", "Sheet Project Cost")
    For i = 1 To n
        ws.Cells(i + 1, 1).NumberFormat = "@": ws.Cells(i + 1, 1).Value = mk(i, 1)
        ws.Cells(i + 1, 2).Formula = "=CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[Net Pay]"",""[tM_Cal].[MonthKey].&["" & A" & (i + 1) & " & ""]"")"
        ws.Cells(i + 1, 3).Formula = "=SUMPRODUCT((INDEX(tbl_Payroll,0,1)=A" & (i + 1) & ")*INDEX(tbl_Payroll,0,26))"
        ws.Cells(i + 1, 4).Formula = "=ROUND(B" & (i + 1) & "-C" & (i + 1) & ",2)"
        ws.Cells(i + 1, 5).Formula = "=CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[Project Cost]"",""[tM_Cal].[MonthKey].&["" & A" & (i + 1) & " & ""]"")"
        ws.Cells(i + 1, 6).Formula = "=SUMPRODUCT((INDEX(tbl_CostAlloc,0,1)=A" & (i + 1) & ")*INDEX(tbl_CostAlloc,0,10))"
    Next
    ws.Columns("A:F").ColumnWidth = 20
    ws.Range("B:F").NumberFormat = "#,##0.00"
    Application.ScreenUpdating = True
    Ask "Model built: " & ThisWorkbook.Model.ModelMeasures.Count & " measures. See sheet M_Check."
    Exit Sub
fail:
    Application.ScreenUpdating = True
    Ask "BuildModel error " & Err.Number & ": " & Err.Description
End Sub

' ---------- monthly refresh (replaces BuildModel for everyday use; keeps measures, relationships, pivots and slicers)
Private Sub PutTable(ByVal nm As String, ByVal arr As Variant, ByVal n As Long, ByVal nC As Long)
    Dim tb As ListObject, ws As Worksheet, r0 As Long, c0 As Long, oldN As Long
    Set tb = lo(nm): Set ws = tb.Parent
    r0 = tb.HeaderRowRange.Row: c0 = tb.HeaderRowRange.Column: oldN = tb.ListRows.Count
    If oldN > n Then ws.Range(ws.Cells(r0 + n + 1, c0), ws.Cells(r0 + oldN, c0 + nC - 1)).ClearContents
    tb.Resize ws.Range(ws.Cells(r0, c0), ws.Cells(r0 + n, c0 + nC - 1))
    ws.Range(ws.Cells(r0 + 1, c0), ws.Cells(r0 + n, c0)).NumberFormat = "@"
    ws.Range(ws.Cells(r0 + 1, c0), ws.Cells(r0 + n, c0 + nC - 1)).Value = arr
End Sub

Private Function MapOf(ByVal nm As String, ByVal kCol As Long, ByVal vCol As Long) As Object
    Dim d As Object, v As Variant, i As Long
    Set d = CreateObject("Scripting.Dictionary")
    v = lo(nm).DataBodyRange.Value
    For i = 1 To UBound(v, 1): d(CStr(v(i, kCol))) = v(i, vCol): Next i
    Set MapOf = d
End Function

' Rewrites the model source tables from payroll, costs and the daily log (every month), refreshes the model, rebuilds M_Check.
Public Sub RefreshModelData()
    Dim a As Variant, o() As Variant, r As Long, n As Long, mk As Object, k As Variant, i As Long, j As Long, t As String, tn As Variant
    Dim wDep As Object, wJob As Object, dNm As Object, sNm As Object, cNm As Object, pd As Object, wkD As Object, ty As String, cc As String
    Dim ws As Worksheet, ks() As String
    BeginEdit
    Set mk = CreateObject("Scripting.Dictionary")
    ' payroll
    a = lo("tbl_Payroll").DataBodyRange.Value: ReDim o(1 To UBound(a, 1), 1 To 14): n = 0
    For r = 1 To UBound(a, 1)
        If Len(CStr(a(r, 1))) = 7 Then
            n = n + 1: mk(CStr(a(r, 1))) = 1
            i = 0
            For Each k In Array(1, 2, 4, 6, 10, 17, 18, 19, 20, 21, 23, 25, 26, 24)
                i = i + 1: o(n, i) = a(r, k)
            Next k
        End If
    Next r
    PutTable "tM_Pay", o, n, 14
    ' project cost
    a = lo("tbl_CostAlloc").DataBodyRange.Value: ReDim o(1 To UBound(a, 1), 1 To 8): n = 0
    For r = 1 To UBound(a, 1)
        If Len(CStr(a(r, 1))) = 7 Then
            n = n + 1: i = 0
            For Each k In Array(1, 2, 3, 4, 5, 6, 8, 10)
                i = i + 1: o(n, i) = a(r, k)
            Next k
        End If
    Next r
    PutTable "tM_Cost", o, n, 8
    ' daily log (months that have a payroll register)
    Set wDep = MapOf("tbl_Workers", 1, 6): Set wJob = MapOf("tbl_Workers", 1, 8): Set dNm = MapOf("tbl_Departments", 1, 2)
    Set sNm = MapOf("tbl_Supervisors", 1, 2): Set cNm = MapOf("tbl_CostCenters", 1, 2)
    Set pd = MapOf("tbl_DayTypes", 1, 2): Set wkD = MapOf("tbl_DayTypes", 1, 3)
    a = lo("tbl_DailyLog").DataBodyRange.Value: ReDim o(1 To UBound(a, 1), 1 To 15): n = 0
    For r = 1 To UBound(a, 1)
        If mk.Exists(CStr(a(r, 3))) Then
            n = n + 1: ty = CStr(a(r, 5)): cc = CStr(a(r, 6))
            o(n, 1) = CStr(a(r, 3)): o(n, 2) = CLng(a(r, 2)): o(n, 3) = a(r, 4)
            o(n, 4) = dNm(CStr(wDep(CStr(a(r, 4))))): o(n, 5) = wJob(CStr(a(r, 4)))
            o(n, 6) = a(r, 8): o(n, 7) = sNm(CStr(a(r, 8)))
            If Len(cc) > 0 Then o(n, 8) = cc: o(n, 9) = cNm(cc)
            o(n, 10) = ty
            o(n, 11) = Val(wkD(ty)): o(n, 12) = IIf(ty = UI("ar06"), 1, 0)
            o(n, 13) = IIf(Val(pd(ty)) = 1 And Val(wkD(ty)) = 0, 1, 0)
            o(n, 14) = o(n, 11) + o(n, 12): o(n, 15) = Val(a(r, 7))
        End If
    Next r
    PutTable "tM_Daily", o, n, 15
    ' calendar, oldest month first
    n = mk.Count: ReDim ks(1 To n): i = 0
    For Each k In mk.Keys: i = i + 1: ks(i) = CStr(k): Next k
    For i = 1 To n - 1: For j = i + 1 To n
        If ks(j) < ks(i) Then t = ks(i): ks(i) = ks(j): ks(j) = t
    Next j: Next i
    ReDim o(1 To n, 1 To 5)
    For i = 1 To n
        o(i, 1) = ks(i): o(i, 3) = CLng(Left$(ks(i), 4)): o(i, 4) = CLng(Right$(ks(i), 2))
        o(i, 2) = CLng(DateSerial(o(i, 3), o(i, 4), 1)): o(i, 5) = o(i, 3) * 12 + o(i, 4)
    Next i
    PutTable "tM_Cal", o, n, 5
    lo("tM_Cal").ListColumns(2).DataBodyRange.NumberFormat = "yyyy-mm-dd"
    lo("tM_Daily").ListColumns(2).DataBodyRange.NumberFormat = "yyyy-mm-dd"
    For Each tn In Array("tM_Cal", "tM_Pay", "tM_Cost", "tM_Daily")
        ThisWorkbook.Connections("WorksheetConnection_" & tn).Refresh
    Next tn
    ' M_Check: one row per month, both differences must be 0
    Set ws = ThisWorkbook.Worksheets("M_Check")
    ws.Range("A1:G1").Value = Array("Month", "Model Net Pay", "Payroll Net", "Diff", "Model Project Cost", "Sheet Project Cost", "Cost Diff")
    ws.Range("A2:G60").ClearContents
    For i = 1 To n
        r = i + 1
        ws.Cells(r, 1).NumberFormat = "@": ws.Cells(r, 1).Value = ks(i)
        ws.Cells(r, 2).Formula = "=CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[Net Pay]"",""[tM_Cal].[MonthKey].&[""&A" & r & "&""]"")"
        ws.Cells(r, 3).Formula = "=SUMPRODUCT((INDEX(tbl_Payroll,0,1)=A" & r & ")*INDEX(tbl_Payroll,0,26))"
        ws.Cells(r, 4).Formula = "=ROUND(B" & r & "-C" & r & ",2)"
        ws.Cells(r, 5).Formula = "=CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[Project Cost]"",""[tM_Cal].[MonthKey].&[""&A" & r & "&""]"")"
        ws.Cells(r, 6).Formula = "=SUMPRODUCT((INDEX(tbl_CostAlloc,0,1)=A" & r & ")*INDEX(tbl_CostAlloc,0,10))"
        ws.Cells(r, 7).Formula = "=ROUND(E" & r & "-F" & r & ",2)"
    Next i
    ws.Range("B2:G60").NumberFormat = "#,##0.00": ws.Columns("G").ColumnWidth = 20
    EndEdit
End Sub

' Payroll, costs and payment files for one month (stays open), without message boxes. Returns the messages.
Public Function RunMonth(ByVal YM As String) As String
    SetSilent True
    On Error GoTo fail
    BeginEdit
    CalcPayroll YM: CalcCosts YM: CalcPay YM: ExportPay YM
    EndEdit
    RunMonth = SilentLog()
    SetSilent False
    Exit Function
fail:
    RunMonth = SilentLog() & "ERROR " & Err.Number & ": " & Err.Description
    Application.ScreenUpdating = True: Application.Calculation = xlCalculationAutomatic
    EndEdit
    SetSilent False
End Function

' Home button: payroll, costs, payment files (tables + CSV), model and dashboards for the current month, one step, one message at the end.
Public Sub Nav_UpdateMonth()
    Dim YM As String, msg As String, was As Boolean, ws As Worksheet, r As Long, ok As Boolean, back As Object
    was = gSilent
    Set back = ActiveSheet
    YM = CStr(Setting("CurrentMonth"))
    If IsMonthClosed(YM) Then Ask UI("msgClosed") & YM: Exit Sub
    ' a month without attendance would give every worker a zero net: stop before touching anything
    If Application.WorksheetFunction.CountIfs(lo("tbl_DailyLog").ListColumns(2).DataBodyRange, ">=" & CLng(DateSerial(CInt(Left$(YM, 4)), CInt(Right$(YM, 2)), 1)), _
        lo("tbl_DailyLog").ListColumns(2).DataBodyRange, "<" & CLng(DateSerial(CInt(Left$(YM, 4)), CInt(Right$(YM, 2)) + 1, 1))) = 0 Then Ask GT("umNoLog") & " " & YM: Exit Sub
    On Error GoTo fail
    Application.StatusBar = GT("umBusy") & " " & YM
    msg = RunMonth(YM)
    gSilent = was
    If InStr(msg, "ERROR ") > 0 Then Application.StatusBar = False: Ask msg: Exit Sub
    RefreshModelData
    RefreshMonthButtons
    Application.CalculateUntilAsyncQueriesDone
    back.Activate
    Set ws = ThisWorkbook.Worksheets("M_Check")
    For r = 2 To 60
        If CStr(ws.Cells(r, 1).Value) = YM Then
            If Not IsError(ws.Cells(r, 4).Value) And Not IsError(ws.Cells(r, 7).Value) Then ok = (ws.Cells(r, 4).Value = 0 And ws.Cells(r, 7).Value = 0)
            Exit For
        End If
    Next r
    Application.StatusBar = False
    Ask GT("umDone") & " " & YM & vbLf & GT("rvNet") & ": " & Format$(ws.Cells(r, 3).Value, "#,##0.00") & vbLf & GT("gdProjCost") & ": " & Format$(ws.Cells(r, 6).Value, "#,##0.00") & vbLf & GT(IIf(ok, "umOk", "umDiff"))
    Exit Sub
fail:
    msg = "Error " & Err.Number & ": " & Err.Description
    Application.StatusBar = False
    Application.EnableEvents = True: Application.Calculation = xlCalculationAutomatic
    EndEdit
    gSilent = was
    Ask msg
End Sub



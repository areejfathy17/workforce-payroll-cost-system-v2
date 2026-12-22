Attribute VB_Name = "modDashGold"
Option Explicit
Private stp As String
Private mU As Object
Public gQuiet As Boolean, gLastMsg As String

' Messages go through here so an unattended rebuild (BuildAllDash) never waits behind a hidden window.
Private Sub Say(ByVal t As String)
    gLastMsg = gLastMsg & t & vbLf
    If Not gQuiet Then Ask t
End Sub

Public Sub SayDash(ByVal t As String)
    Say t
End Sub

' Rebuild all dashboards without any message box; returns what would have been shown.
Public Function BuildAllDash() As String
    gQuiet = True: gLastMsg = "": Set mU = Nothing
    BuildModelDash
    If InStr(gLastMsg, " error ") = 0 Then BuildOpsDash
    If InStr(gLastMsg, " error ") = 0 Then BuildPayReview
    If InStr(gLastMsg, " error ") = 0 Then DashSheet("mgmt").Activate
    gQuiet = False
    BuildAllDash = gLastMsg
End Function

' Traffic-light colouring of a rate card. Limits are the editable cells on the settings sheet.
' green: below lo, yellow: lo to hi, red: above hi
Private Sub Traffic(ByVal ws As Worksheet, ByVal col As Long, ByVal lo As String, ByVal hi As String)
    Dim v As String, r As Range, i As Long, f As Variant, cF As Variant, cB As Variant, mk As Variant
    v = ws.Cells(6, col).Address
    ws.Cells(6, col).Formula = Replace(ws.Cells(6, col).Formula, "),0)", "),""-"")")   ' an error must not look green
    Set r = ws.Range(ws.Cells(5, col), ws.Cells(8, col + 1))
    f = Array("=AND(ISNUMBER(" & v & ")," & v & "<" & lo & ")", "=AND(ISNUMBER(" & v & ")," & v & ">=" & lo & "," & v & "<=" & hi & ")", "=AND(ISNUMBER(" & v & ")," & v & ">" & hi & ")")
    cF = Array(RGB(129, 199, 132), RGB(255, 213, 79), RGB(239, 128, 128))
    cB = Array(RGB(33, 56, 36), RGB(66, 56, 20), RGB(74, 33, 33))
    mk = Array(ChrW(10003), "!", ChrW(9650))
    r.FormatConditions.Delete
    For i = 0 To 2
        With r.FormatConditions.Add(Type:=xlExpression, Formula1:=f(i))
            .Font.Color = cF(i): .Interior.Color = cB(i): .StopIfTrue = False
        End With
        With ws.Cells(6, col).FormatConditions.Add(Type:=xlExpression, Formula1:=f(i))
            .NumberFormat = "0.0%"" " & mk(i) & """": .StopIfTrue = False
        End With
    Next i
End Sub

' Monthly trend: money lines on one chart, overtime hours on its own chart beside it (different unit, no double axis).
' Follows the department filter; always shows every month in the model.
Private Sub Trend(ByVal ws As Worksheet, ByVal wp As Worksheet, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single)
    Dim r As Long, k As Long, ms As Variant, sh As Shape, s As Series, w1 As Single
    ms = Array("Net Pay", "Project Cost", "OT Hours")
    wp.Range("AS3:AV3").Value = Array("Month", G("gdNet"), G("gdProjCost"), G("gdOT"))
    wp.Range("AS3:AV3").Font.Bold = True
    For r = 4 To 15
        wp.Cells(r, 45).Formula2 = "=IFERROR(INDEX(SORT(INDEX(tM_Cal,0,1))," & (r - 3) & "),"""")"
        For k = 0 To 2
            wp.Cells(r, 46 + k).Formula = "=IF($AS" & r & "="""","""",N(IFERROR(CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[" & ms(k) & "]"",""[tM_Cal].[MonthKey].&[""&$AS" & r & "&""]"",Slicer_Dept),0)))"
        Next k
    Next r
    w1 = (w - 12) * 0.62
    For k = 1 To 2
        If k = 1 Then Set sh = ws.Shapes.AddChart2(-1, xlLineMarkers, l, t, w1, h) Else Set sh = ws.Shapes.AddChart2(-1, xlLineMarkers, l + w1 + 12, t, w - w1 - 12, h)
        sh.Name = IIf(k = 1, "chTrendMoney", "chTrendOT")
        With sh.Chart
            Do While .SeriesCollection.Count > 0: .SeriesCollection(1).Delete: Loop
            If k = 1 Then
                Set s = .SeriesCollection.NewSeries: s.Name = "='" & wp.Name & "'!$AT$3": StyleLine s, RGB(230, 176, 60), xlLabelPositionBelow, "#,##0.0,""K"""
                Set s = .SeriesCollection.NewSeries: s.Name = "='" & wp.Name & "'!$AU$3": StyleLine s, RGB(210, 210, 210), xlLabelPositionAbove, "#,##0.0,""K"""
                .HasLegend = True: .Legend.Position = xlLegendPositionTop: .Legend.Font.Color = RGB(200, 200, 200)
            Else
                Set s = .SeriesCollection.NewSeries: s.Name = "='" & wp.Name & "'!$AV$3": StyleLine s, RGB(224, 146, 60), xlLabelPositionAbove, "#,##0"
                .HasLegend = False
            End If
            .HasTitle = True: .ChartTitle.text = G(IIf(k = 1, "trMoney", "trOT")): .ChartTitle.Font.Color = RGB(245, 245, 245)
            .ChartArea.Format.Fill.ForeColor.RGB = RGB(43, 43, 43): .ChartArea.Format.Line.Visible = msoFalse
            .PlotArea.Format.Fill.Visible = msoFalse
        End With
    Next k
    UpdateTrend
    For k = 1 To 2
        With ws.Shapes(IIf(k = 1, "chTrendMoney", "chTrendOT")).Chart
            .Axes(xlCategory).CategoryType = xlCategoryScale
            .Axes(xlCategory).TickLabels.Font.Color = RGB(200, 200, 200)
            .Axes(xlCategory).Format.Line.ForeColor.RGB = RGB(70, 70, 70)
            .Axes(xlValue).TickLabels.Font.Color = RGB(160, 160, 160)
            .Axes(xlValue).TickLabels.NumberFormat = IIf(k = 1, "#,##0,""K""", "#,##0")
            .Axes(xlValue).HasMajorGridlines = True
            .Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = RGB(70, 70, 70)
            If k = 2 Then .Axes(xlValue).MinimumScale = 0
        End With
    Next k
End Sub

Private Sub StyleLine(ByVal s As Series, ByVal clr As Long, ByVal pos As Long, ByVal fmt As String)
    s.Values = Array(1): s.ChartType = xlLineMarkers
    s.Format.Line.ForeColor.RGB = clr: s.Format.Line.Weight = 2.25
    s.MarkerStyle = xlMarkerStyleCircle: s.MarkerSize = 8: s.MarkerBackgroundColor = clr: s.MarkerForegroundColor = clr
    s.HasDataLabels = True: s.DataLabels.Position = pos: s.DataLabels.NumberFormat = fmt
    s.DataLabels.Font.Color = clr: s.DataLabels.Font.Bold = True
End Sub

' Points the trend charts at the months that exist now (called after a new month is loaded).
Public Sub UpdateTrend()
    Dim ws As Worksheet, wp As Worksheet, n As Long, x As Range
    Set ws = DashSheet("mgmt")
    If ws Is Nothing Then Exit Sub
    Set wp = ThisWorkbook.Worksheets("Dashboard_Pivots")
    n = lo("tM_Cal").ListRows.Count: If n > 12 Then n = 12
    Set x = wp.Range("AS4").Resize(n, 1)
    With ws.Shapes("chTrendMoney").Chart
        .SeriesCollection(1).Values = x.Offset(0, 1): .SeriesCollection(1).XValues = x
        .SeriesCollection(2).Values = x.Offset(0, 2): .SeriesCollection(2).XValues = x
    End With
    With ws.Shapes("chTrendOT").Chart
        .SeriesCollection(1).Values = x.Offset(0, 3): .SeriesCollection(1).XValues = x
    End With
End Sub

' Net pay waterfall. Helper cells sit on the hidden pivot sheet and follow the month / department filters.
' The steps are tiny next to total wages, so bars are drawn above a computed floor (value axis hidden, noted in the title).
Private Sub Waterfall(ByVal ws As Worksheet, ByVal wp As Worksheet, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single)
    Dim i As Long, r As Long, ms As Variant, cp As Variant, sg As Variant, sh As Shape, s As Series, cl As Variant, k As Long
    ms = Array("Earned Wages", "OT Value", "Bonus Total", "Penalties", "Other Deductions", "Loan Deductions", "Net Pay")
    cp = Array("wfEarned", "wfOT", "wfBonus", "wfPenalty", "wfDed", "wfLoans", "gdNet")
    sg = Array(1, 1, 1, -1, -1, -1, 1)
    wp.Range("AH3:AP3").Value = Array("Step", "Value", "From", "To", "Base", "Total", "Up", "Down", "Label")
    wp.Range("AH3:AP3").Font.Bold = True
    For i = 0 To 6
        r = 4 + i
        wp.Cells(r, 34).Value = G(cp(i))
        wp.Cells(r, 35).Formula = "=" & IIf(sg(i) < 0, "-", "") & "N(IFERROR(CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[" & ms(i) & "]"",Slicer_MonthKey,Slicer_Dept),0))"
        If i = 0 Or i = 6 Then wp.Cells(r, 36).Value = 0 Else wp.Cells(r, 36).Formula = "=AK" & (r - 1)
        wp.Cells(r, 37).Formula = "=AJ" & r & "+AI" & r
        If i = 0 Or i = 6 Then
            wp.Cells(r, 38).Value = 0
            wp.Cells(r, 39).Formula = "=AK" & r & "-$AI$12"
        Else
            wp.Cells(r, 38).Formula = "=MIN(AJ" & r & ",AK" & r & ")-$AI$12"
            wp.Cells(r, 40).Formula = "=MAX(AI" & r & ",0)"
            wp.Cells(r, 41).Formula = "=MAX(-AI" & r & ",0)"
        End If
        wp.Cells(r, 42).Formula = "=TEXT(AI" & r & ",""" & IIf(i = 0 Or i = 6, "#,##0", "+#,##0;-#,##0;0") & """)"
    Next i
    wp.Range("AH11").Value = "Unexplained (must be 0)": wp.Range("AI11").Formula = "=ROUND(AK9-AI10,2)"
    wp.Range("AH12").Value = "Floor": wp.Range("AI12").Formula = "=MAX(0,MIN(AK4:AK10)-0.6*(MAX(AK4:AK10)-MIN(AK4:AK10)))"
    Set sh = ws.Shapes.AddChart2(-1, xlColumnStacked, l, t, w, h)
    sh.Name = "chWaterfall"
    With sh.Chart
        Do While .SeriesCollection.Count > 0: .SeriesCollection(1).Delete: Loop
        cl = Array(0, RGB(230, 176, 60), RGB(129, 199, 132), RGB(239, 128, 128))
        For k = 0 To 3
            Set s = .SeriesCollection.NewSeries
            s.Name = "=" & "'" & wp.Name & "'!" & wp.Cells(3, 38 + k).Address
            s.Values = wp.Range(wp.Cells(4, 38 + k), wp.Cells(10, 38 + k))
            s.XValues = wp.Range("AH4:AH10")
            If k = 0 Then s.Format.Fill.Visible = msoFalse Else s.Format.Fill.ForeColor.RGB = cl(k)
        Next k
        ' label carrier: zero-height line series on top of each bar
        Set s = .SeriesCollection.NewSeries
        s.Name = "lbl": s.XValues = wp.Range("AH4:AH10")
        wp.Range("AQ3").Value = "Top"
        For r = 4 To 10: wp.Cells(r, 43).Formula = "=MAX(AJ" & r & ",AK" & r & ")-$AI$12": Next r
        s.Values = wp.Range("AQ4:AQ10")
        s.ChartType = xlLine
        s.Format.Line.Visible = msoFalse: s.MarkerStyle = xlMarkerStyleNone
        s.HasDataLabels = True
        s.DataLabels.Format.TextFrame2.TextRange.InsertChartField msoChartFieldRange, "='" & wp.Name & "'!$AP$4:$AP$10"
        s.DataLabels.ShowRange = True: s.DataLabels.ShowValue = False
        s.DataLabels.Position = xlLabelPositionAbove
        s.DataLabels.Font.Color = RGB(245, 245, 245): s.DataLabels.Font.Size = 12: s.DataLabels.Font.Bold = True
        .HasLegend = False
        .HasTitle = True: .ChartTitle.text = G("wfTitle"): .ChartTitle.Font.Color = RGB(245, 245, 245)
        .ChartArea.Format.Fill.ForeColor.RGB = RGB(43, 43, 43): .ChartArea.Format.Line.Visible = msoFalse
        .PlotArea.Format.Fill.Visible = msoFalse
        .ChartGroups(1).GapWidth = 45
        .Axes(xlValue).MinimumScale = 0
        .Axes(xlValue).HasMajorGridlines = False
        .Axes(xlValue).TickLabelPosition = xlTickLabelPositionNone
        .Axes(xlCategory).ReversePlotOrder = True
        .Axes(xlCategory).TickLabels.Font.Color = RGB(200, 200, 200): .Axes(xlCategory).TickLabels.Font.Size = 11
        .Axes(xlCategory).Format.Line.ForeColor.RGB = RGB(70, 70, 70)
    End With
End Sub
Private Function LOx(ByVal n As String) As ListObject
    Dim w As Worksheet, o As ListObject
    For Each w In ThisWorkbook.Worksheets
        For Each o In w.ListObjects
            If o.Name = n Then Set LOx = o: Exit Function
        Next o
    Next w
End Function

' Arabic captions come from ui-text\ui_gold.txt (UTF-8), loaded into a dictionary (Arabic cannot live in VBA source).
Private Function G(ByVal key As String) As String
    Dim st As Object, lines() As String, i As Long, p As Long
    If mU Is Nothing Then
        Set mU = CreateObject("Scripting.Dictionary")
        Set st = CreateObject("ADODB.Stream")
        st.Type = 2: st.Charset = "utf-8": st.Open
        st.LoadFromFile ThisWorkbook.path & "\..\ui-text\ui_gold.txt"
        lines = Split(Replace(st.ReadText, vbCr, ""), vbLf): st.Close
        For i = 0 To UBound(lines)
            p = InStr(lines(i), "|")
            If p > 1 Then mU(Left$(lines(i), p - 1)) = Mid$(lines(i), p + 1)
        Next i
    End If
    If mU.Exists(key) Then G = mU(key) Else G = key
End Function

Private Function cap(ByVal meas As String) As String
    Select Case meas
        Case "[Measures].[Net Pay]": cap = G("gdNet")
        Case "[Measures].[Project Cost]": cap = G("gdProjCost")
        Case "[Measures].[Project Work Days]": cap = G("gdWorkDays")
        Case "[Measures].[Project OT Cost]": cap = G("gdOTCost")
        Case "[Measures].[Cost Per Work Day]": cap = G("gdCostDay")
        Case Else: cap = meas
    End Select
End Function

' Dashboard built on the Power Pivot data model: pivot charts + slicers + CUBEVALUE KPI cards (all DAX measures).
' Run: BuildModelDash

Private Function PT(ByVal ws As Worksheet, ByVal nm As String, ByVal dest As Range, ByVal rowFld As String, ByVal meas As String) As PivotTable
    Dim pc As PivotCache, p As PivotTable
    stp = "cache " & nm
    Set pc = ThisWorkbook.PivotCaches.Create(SourceType:=xlExternal, SourceData:=ThisWorkbook.Model.DataModelConnection, Version:=xlPivotTableVersion15)
    stp = "pt " & nm
    Set p = pc.CreatePivotTable(TableDestination:=dest, tableName:=nm)
    stp = "row " & nm
    p.CubeFields(rowFld).Orientation = xlRowField
    stp = "data " & nm
    p.CubeFields(meas).Orientation = xlDataField
    On Error Resume Next
    p.DataFields(1).Caption = cap(meas)
    p.PivotFields(rowFld & "." & Mid$(rowFld, InStrRev(rowFld, "["))).AutoSort xlDescending, p.DataFields(1).Name
    On Error GoTo 0
    Set PT = p
End Function

Private Sub Chrt(ByVal ws As Worksheet, ByVal p As PivotTable, ByVal typ As Long, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal ttl As String, ByVal clr As Long)
    Dim sh As Shape
    Set sh = ws.Shapes.AddChart2(-1, typ, l, t, w, h)
    sh.Chart.SetSourceData p.TableRange1
    sh.Chart.HasTitle = True
    sh.Chart.ChartTitle.text = ttl
    sh.Chart.ChartTitle.Font.Color = RGB(245, 245, 245)
    sh.Chart.ChartArea.Format.Fill.ForeColor.RGB = RGB(43, 43, 43)
    sh.Chart.ChartArea.Format.Line.Visible = msoFalse
    sh.Chart.PlotArea.Format.Fill.Visible = msoFalse
    On Error Resume Next
    sh.Chart.ShowAllFieldButtons = False
    sh.Chart.Legend.Font.Color = RGB(160, 160, 160)
    sh.Chart.Axes(1).TickLabels.Font.Color = RGB(160, 160, 160)
    sh.Chart.Axes(2).TickLabels.Font.Color = RGB(160, 160, 160)
    sh.Chart.Axes(2).TickLabels.NumberFormat = "[>=1000]#,##0,""K"";#,##0"
    If typ = xlBarClustered Then sh.Chart.Axes(1).ReversePlotOrder = True
    sh.Chart.Axes(2).MajorGridlines.Format.Line.ForeColor.RGB = RGB(70, 70, 70)
    If typ <> xlDoughnut Then sh.Chart.SeriesCollection(1).Format.Fill.ForeColor.RGB = clr
    sh.Chart.SeriesCollection(1).HasDataLabels = True
    sh.Chart.SeriesCollection(1).DataLabels.Font.Color = RGB(245, 245, 245)
    sh.Chart.SeriesCollection(1).DataLabels.NumberFormat = "[>=1000]#,##0.0,""K"";#,##0"
    If typ = xlDoughnut Then
        sh.Chart.SeriesCollection(1).DataLabels.Font.Color = RGB(30, 30, 30): sh.Chart.SeriesCollection(1).DataLabels.Font.Bold = True
        sh.Chart.SeriesCollection(1).Points(1).Format.Fill.ForeColor.RGB = RGB(210, 210, 210)
        sh.Chart.SeriesCollection(1).Points(2).Format.Fill.ForeColor.RGB = RGB(230, 176, 60)
        sh.Chart.SeriesCollection(1).Points(3).Format.Fill.ForeColor.RGB = RGB(166, 106, 24)
        sh.Chart.SeriesCollection(1).Points(4).Format.Fill.ForeColor.RGB = RGB(255, 248, 225)
        sh.Chart.SeriesCollection(1).Points(5).Format.Fill.ForeColor.RGB = RGB(120, 120, 120)
    End If
End Sub

Private Sub Kpi(ByVal ws As Worksheet, ByVal col As Long, ByVal lbl As String, ByVal meas As String, ByVal fmt As String, ByVal clr As Long, ByVal subMeas As String, ByVal subPrefix As String, ByVal subFmt As String)
    Dim c As Range
    Set c = ws.Range(ws.Cells(5, col), ws.Cells(8, col + 1))
    c.Interior.Color = RGB(52, 52, 52)
    With ws.Range(ws.Cells(5, col), ws.Cells(5, col + 1)): .Merge: .Value = lbl: .Font.Color = RGB(160, 160, 160): .Font.Size = 11: .HorizontalAlignment = xlCenter: .Borders(xlEdgeTop).Color = clr: .Borders(xlEdgeTop).Weight = xlThick: End With
    With ws.Range(ws.Cells(6, col), ws.Cells(7, col + 1))
        .Merge
        .Formula = "=IFERROR(CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[" & meas & "]"",Slicer_MonthKey,Slicer_Dept),0)"
        .NumberFormat = fmt: .Font.Size = 22: .Font.Bold = True: .Font.Color = RGB(245, 245, 245): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    With ws.Range(ws.Cells(8, col), ws.Cells(8, col + 1))
        .Merge
        If subMeas <> "" Then .Formula = "=IFERROR(IF(ISNUMBER(CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[" & subMeas & "]"",Slicer_MonthKey,Slicer_Dept)),""" & subPrefix & " ""&TEXT(CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[" & subMeas & "]"",Slicer_MonthKey,Slicer_Dept),""" & subFmt & """),""""),"""")"
        .Font.Size = 9: .Font.Color = clr: .HorizontalAlignment = xlCenter
    End With
End Sub

Public Sub BuildModelDash()
    On Error GoTo fail
    Dim sd As SlicerCache, ws As Worksheet, wp As Worksheet, p1 As PivotTable, p2 As PivotTable, p3 As PivotTable, p4 As PivotTable, sc As SlicerCache, sl As Slicer, sh As Shape, src As Shape, x0 As Single, y0 As Single, i As Long, w As Worksheet
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("Dashboard_DAX").Delete
    ThisWorkbook.Worksheets("Dashboard_Pivots").Delete
    DelDash "mgmt"
    On Error GoTo fail
    Application.DisplayAlerts = True
    ' ---- pivot sheet (separate from the dashboard)
    Set wp = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("M_Check"))
    wp.Name = "Dashboard_Pivots"
    wp.Range("A1").Value = "Pivot tables (Power Pivot / DAX model) - feed the dashboard charts"
    wp.Range("A1").Font.Bold = True: wp.Range("A1").Font.Size = 14
    Set p1 = PT(wp, "pvDept", wp.Range("A4"), "[tM_Pay].[Dept]", "[Measures].[Net Pay]")
    Set p2 = PT(wp, "pvCostDept", wp.Range("E4"), "[tM_Cost].[Dept]", "[Measures].[Project Cost]")
    Set p3 = PT(wp, "pvTopProj", wp.Range("I4"), "[tM_Cost].[Project]", "[Measures].[Project Work Days]")
    Set p4 = PT(wp, "pvMethod", wp.Range("M4"), "[tM_Pay].[PayMethod]", "[Measures].[Net Pay]")
    On Error Resume Next
    p3.PivotFields("[tM_Cost].[Project].[Project]").AutoSort xlDescending, "[Measures].[Project Work Days]"
    p3.PivotFields("[tM_Cost].[Project].[Project]").PivotFilters.Add2 xlTopCount, p3.PivotFields("[Measures].[Project Work Days]"), 5
    On Error GoTo fail
    wp.Range("A3").Value = "Net Pay by Dept": wp.Range("E3").Value = "Project Cost by Dept": wp.Range("I3").Value = "Top 5 projects (work days)": wp.Range("M3").Value = "Net Pay by method"
    wp.Range("A3,E3,I3,M3").Font.Bold = True
    ' ---- dashboard
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("M_Check"))
    ws.Name = DashTabName("mgmt")
    MarkDash ws, "mgmt"
    ws.Cells.Interior.Color = RGB(30, 30, 30)
    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Color = RGB(245, 245, 245)
    ActiveWindow.DisplayGridlines = False
    ws.Columns("A:B").ColumnWidth = 1.5
    ws.Columns("C:N").ColumnWidth = 11
    ws.Rows(1).RowHeight = 12: ws.Rows(2).RowHeight = 34: ws.Rows(3).RowHeight = 44: ws.Rows(4).RowHeight = 10
    With ws.Range("C2:Q2")
        .Merge: .Value = G("gdTitleMgmt"): .Font.Size = 22: .Font.Bold = True: .Font.Color = RGB(230, 176, 60): .HorizontalAlignment = xlCenter
    End With
    x0 = ws.Range("C1").Left
    stp = "slicer"
    Set sc = ThisWorkbook.SlicerCaches.Add2(p1, "[tM_Cal].[MonthKey]")
    sc.PivotTables.AddPivotTable p2
    sc.PivotTables.AddPivotTable p3
    sc.PivotTables.AddPivotTable p4
    Set sl = sc.Slicers.Add(wp, , "slMonth", G("gdMonth"), wp.Range("A30").Top, 10, 400, 60)
    stp = "dept slicer"
    Set sd = ThisWorkbook.SlicerCaches.Add2(p1, "[tM_Dept].[Dept]", "Slicer_Dept")
    sd.PivotTables.AddPivotTable p2
    sd.PivotTables.AddPivotTable p3
    sd.PivotTables.AddPivotTable p4
    sd.Slicers.Add wp, , "slDept", G("gdDept"), wp.Range("A36").Top, 10, 400, 60
    On Error Resume Next
    sl.NumberOfColumns = 6
    sc.VisibleSlicerItemsList = Array("[tM_Cal].[MonthKey].&[" & CStr(Setting("CurrentMonth")) & "]")
    On Error GoTo fail
    ' selected month for the alerts and the review page: the filter's month, or CurrentMonth when more than one is shown
    wp.Range("AH14").Value = "Selected month": wp.Range("AI14").NumberFormat = "General"
    wp.Range("AI14").Formula2 = "=IFERROR(LET(x,CUBERANKEDMEMBER(""ThisWorkbookDataModel"",Slicer_MonthKey,1),IF(AND(CUBESETCOUNT(Slicer_MonthKey)=1,LEN(x)=7),x,CurrentMonth)),CurrentMonth)"
    ThisWorkbook.Names.Add Name:="SelMonth", RefersTo:="='" & wp.Name & "'!$AI$14"
    Kpi ws, 3, G("gdNet"), "Net Pay", "#,##0", RGB(210, 210, 210), "Net Pay MoM %", G("gdMoM"), ChrW(8206) & "+0.0%;" & ChrW(8206) & "-0.0%;0.0%"
    Kpi ws, 5, G("gdWorkers"), "Workers", "#,##0", RGB(230, 176, 60), "Avg Net Per Worker", G("gdAvgNet"), "#,##0"
    Kpi ws, 7, G("gdAbsRate"), "Absence Rate", "0.0%", RGB(255, 248, 225), "Absence Days", G("gdAbsDays"), "#,##0"
    Kpi ws, 9, G("gdWorkDays"), "Project Work Days", "#,##0", RGB(210, 210, 210), "Cost Per Work Day", G("gdCostPerDaySub"), "#,##0"
    Kpi ws, 11, G("gdOTShare"), "OT Share", "0.0%", RGB(166, 106, 24), "OT Hours", G("gdOT"), "#,##0"
    Kpi ws, 13, G("gdProjCost"), "Project Cost", "#,##0", RGB(120, 120, 120), "Loan Deductions", G("gdLoans"), "#,##0"
    stp = "thresholds"
    Traffic ws, 7, "thAbsGreen", "thAbsRed"
    Traffic ws, 11, "thOTGreen", "thOTRed"
    y0 = ws.Range("C10").Top
    stp = "charts"
    Dim cw As Single: cw = (ws.Range("C1:N1").Width - 12) / 2
    Chrt ws, p1, xlBarClustered, x0, y0, cw, 250, G("gdChNetDept"), RGB(210, 210, 210)
    Chrt ws, p2, xlBarClustered, x0 + cw + 12, y0, cw, 250, G("gdChCostDept"), RGB(230, 176, 60)
    Chrt ws, p3, xlBarClustered, x0, y0 + 262, cw, 250, G("gdChTop5"), RGB(255, 248, 225)
    Chrt ws, p4, xlDoughnut, x0 + cw + 12, y0 + 262, cw, 250, G("gdChMethod"), RGB(166, 106, 24)
    stp = "waterfall"
    Waterfall ws, wp, x0, y0 + 524, cw * 2 + 12, 250
    stp = "trend"
    Trend ws, wp, x0, y0 + 786, cw * 2 + 12, 230
    ' home button on the left
    For Each w In ThisWorkbook.Worksheets
        If w.Name <> ws.Name Then
            On Error Resume Next
            Set src = Nothing
            Set src = w.Shapes("btnHome")
            On Error GoTo fail
            If Not src Is Nothing Then Exit For
        End If
    Next w
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, 6, 6, 90, 24)
    sh.Name = "btnHome"
    sh.Fill.ForeColor.RGB = RGB(230, 176, 60): sh.Line.Visible = msoFalse
    If Not src Is Nothing Then sh.TextFrame2.TextRange.text = src.TextFrame2.TextRange.text Else sh.TextFrame2.TextRange.text = G("gdBtnHome")
    sh.TextFrame2.TextRange.Font.Size = 10: sh.TextFrame2.TextRange.Font.Bold = msoTrue
    sh.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(30, 30, 30)
    sh.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter: sh.TextFrame2.VerticalAnchor = msoAnchorMiddle
    sh.OnAction = "Nav_Home"
    BuildMonthButtons ws
    stp = "alerts"
    BuildAlerts ws
    ws.Move After:=shHome
    Set ws = DashSheet("mgmt")
    wp.Visible = xlSheetHidden
    ws.Tab.Color = RGB(230, 176, 60)
    ws.Activate
    FitDash ws
    Say G("gdDone")
    Exit Sub
fail:
    Application.DisplayAlerts = True
    Say "BuildModelDash [" & stp & "] error " & Err.Number & ": " & Err.Description
End Sub


Private Function PT2(ByVal nm As String, ByVal dest As Range, ByVal rowFld As String, ByVal meas As String) As PivotTable
    Dim pc As PivotCache, p As PivotTable
    Set pc = ThisWorkbook.PivotCaches.Create(SourceType:=xlExternal, SourceData:=ThisWorkbook.Model.DataModelConnection, Version:=xlPivotTableVersion15)
    Set p = pc.CreatePivotTable(TableDestination:=dest, tableName:=nm)
    p.CubeFields(rowFld).Orientation = xlRowField
    p.CubeFields(meas).Orientation = xlDataField
    On Error Resume Next
    p.DataFields(1).Caption = cap(meas)
    p.PivotFields(rowFld & "." & Mid$(rowFld, InStrRev(rowFld, "["))).AutoSort xlDescending, p.DataFields(1).Name
    On Error GoTo 0
    Set PT2 = p
End Function

' Operations & Projects dashboard (same gold theme), built on the same data model. Run AFTER BuildModelDash.
Public Sub BuildOpsDash()
    On Error GoTo fail
    Dim sd As SlicerCache, ws As Worksheet, wp As Worksheet, a As PivotTable, b As PivotTable, c As PivotTable, d As PivotTable, sc As SlicerCache, sl As Slicer, sh As Shape, x0 As Single, y0 As Single, cw As Single
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("Dashboard_Ops").Delete
    DelDash "ops"
    On Error GoTo fail
    Application.DisplayAlerts = True
    Set wp = ThisWorkbook.Worksheets("Dashboard_Pivots"): wp.Visible = xlSheetVisible
    Set a = PT2("pvOpsCost", wp.Range("Q4"), "[tM_Cost].[Project]", "[Measures].[Project Cost]")
    Set b = PT2("pvOpsOT", wp.Range("U4"), "[tM_Cost].[Project]", "[Measures].[Project OT Cost]")
    Set c = PT2("pvOpsDays", wp.Range("Y4"), "[tM_Cost].[Dept]", "[Measures].[Project Work Days]")
    Set d = PT2("pvOpsCPD", wp.Range("AC4"), "[tM_Cost].[Dept]", "[Measures].[Cost Per Work Day]")
    On Error Resume Next
    a.PivotFields("[tM_Cost].[Project].[Project]").PivotFilters.Add2 xlTopCount, a.PivotFields("[Measures].[Project Cost]"), 10
    b.PivotFields("[tM_Cost].[Project].[Project]").PivotFilters.Add2 xlTopCount, b.PivotFields("[Measures].[Project OT Cost]"), 10
    On Error GoTo fail
    Set ws = ThisWorkbook.Worksheets.Add(After:=DashSheet("mgmt"))
    ws.Name = DashTabName("ops")
    MarkDash ws, "ops"
    ws.Cells.Interior.Color = RGB(30, 30, 30)
    ws.Cells.Font.Name = "Segoe UI": ws.Cells.Font.Color = RGB(245, 245, 245)
    ActiveWindow.DisplayGridlines = False
    ws.Columns("A:B").ColumnWidth = 1.5: ws.Columns("C:N").ColumnWidth = 15: ws.Columns("O").ColumnWidth = 3
    ws.Rows(1).RowHeight = 12: ws.Rows(2).RowHeight = 34: ws.Rows(3).RowHeight = 44: ws.Rows(4).RowHeight = 10
    With ws.Range("C2:N2"): .Merge: .Value = G("gdTitleOps"): .Font.Size = 22: .Font.Bold = True: .Font.Color = RGB(230, 176, 60): .HorizontalAlignment = xlCenter: End With
    x0 = ws.Range("C1").Left
    Set sc = ThisWorkbook.SlicerCaches("Slicer_MonthKey")
    sc.PivotTables.AddPivotTable a: sc.PivotTables.AddPivotTable b: sc.PivotTables.AddPivotTable c: sc.PivotTables.AddPivotTable d
    Set sd = ThisWorkbook.SlicerCaches("Slicer_Dept")
    sd.PivotTables.AddPivotTable a: sd.PivotTables.AddPivotTable b: sd.PivotTables.AddPivotTable c: sd.PivotTables.AddPivotTable d
    On Error Resume Next
    sl.NumberOfColumns = 6
    sc.VisibleSlicerItemsList = Array("[tM_Cal].[MonthKey].&[" & CStr(Setting("CurrentMonth")) & "]")
    On Error GoTo fail
    Kpi ws, 3, G("gdWorkDays"), "Project Work Days", "#,##0", RGB(230, 176, 60), "", "", ""
    Kpi ws, 5, G("gdCostDay"), "Cost Per Work Day", "#,##0", RGB(210, 210, 210), "", "", ""
    Kpi ws, 7, G("gdOTCost"), "Project OT Cost", "#,##0", RGB(166, 106, 24), "OT Share", G("gdOTShare"), "0.0%"
    Kpi ws, 9, G("gdOT"), "OT Hours", "#,##0", RGB(230, 176, 60), "", "", ""
    Kpi ws, 11, G("gdProjCost"), "Project Cost", "#,##0", RGB(255, 248, 225), "", "", ""
    Kpi ws, 13, G("gdPaidDays"), "Paid Days", "#,##0", RGB(210, 210, 210), "", "", ""
    y0 = ws.Range("C10").Top
    cw = (ws.Range("C1:N1").Width - 12) / 2
    Chrt ws, a, xlBarClustered, x0, y0, cw, 260, G("gdChTop10Cost"), RGB(230, 176, 60)
    Chrt ws, b, xlBarClustered, x0 + cw + 12, y0, cw, 260, G("gdChTop10OT"), RGB(166, 106, 24)
    Chrt ws, c, xlColumnClustered, x0, y0 + 272, cw, 250, G("gdChDaysDept"), RGB(210, 210, 210)
    With ws.Shapes(ws.Shapes.Count).Chart: .Axes(2).TickLabels.NumberFormat = "#,##0": .SeriesCollection(1).DataLabels.NumberFormat = "#,##0": End With
    Chrt ws, d, xlColumnClustered, x0 + cw + 12, y0 + 272, cw, 250, G("gdChCPDDept"), RGB(255, 248, 225)
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, 6, 6, 90, 24)
    sh.Name = "btnHome": sh.Fill.ForeColor.RGB = RGB(230, 176, 60): sh.Line.Visible = msoFalse
    sh.TextFrame2.TextRange.text = G("gdBtnHome"): sh.TextFrame2.TextRange.Font.Size = 10: sh.TextFrame2.TextRange.Font.Bold = msoTrue
    sh.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(30, 30, 30)
    sh.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter: sh.TextFrame2.VerticalAnchor = msoAnchorMiddle
    sh.OnAction = "Nav_Home"
    BuildMonthButtons ws
    ws.Tab.Color = RGB(230, 176, 60)
    ws.Activate: FitDash ws
    wp.Visible = xlSheetHidden: Say G("gdDoneOps")
    Exit Sub
fail:
    Application.DisplayAlerts = True
    Say "BuildOpsDash error " & Err.Number & ": " & Err.Description
End Sub

' Move the Home button to the left side of every RTL sheet (RTL: Left is measured from the right edge)
Public Sub MoveHomeButtons()
    Dim ws As Worksheet, b As Shape, lc As Long, n As Long
    On Error Resume Next
    UnprotectAll
    On Error GoTo 0
    For Each ws In ThisWorkbook.Worksheets
        If ws.DisplayRightToLeft Then
            Set b = Nothing
            On Error Resume Next
            Set b = ws.Shapes("btnHome")
            On Error GoTo 0
            If Not b Is Nothing Then
                lc = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
                If lc < 8 Then lc = 8
                b.Left = ws.Range(ws.Cells(1, 1), ws.Cells(1, lc)).Width - b.Width - 4
                n = n + 1
            End If
        End If
    Next ws
    ProtectAll
    Say "Home button moved on " & n & " sheets"
End Sub


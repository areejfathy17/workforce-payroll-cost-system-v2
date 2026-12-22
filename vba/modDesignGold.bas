Attribute VB_Name = "modDesignGold"
Option Explicit
' Modern look: new home screen, dashboard (KPIs + charts), table styling.
' All Arabic text comes from tbl_UI (ui-text\ui_new.txt), never from source code.
Private mN As Object

Private Function cBg() As Long: cBg = RGB(30, 30, 30): End Function
Private Function cCard() As Long: cCard = RGB(43, 43, 43): End Function
Private Function cCard2() As Long: cCard2 = RGB(52, 52, 52): End Function
Private Function cLine() As Long: cLine = RGB(70, 70, 70): End Function
Private Function cTx() As Long: cTx = RGB(245, 245, 245): End Function
Private Function cMut() As Long: cMut = RGB(160, 160, 160): End Function
Private Function cTeal() As Long: cTeal = RGB(230, 176, 60): End Function
Private Function cBlue() As Long: cBlue = RGB(210, 210, 210): End Function
Private Function cAmber() As Long: cAmber = RGB(166, 106, 24): End Function
Private Function cVio() As Long: cVio = RGB(255, 248, 225): End Function
Private Function cRose() As Long: cRose = RGB(120, 120, 120): End Function

Private Function t(ByVal key As String) As String
    Dim tb As ListObject, v As Variant, i As Long
    If mN Is Nothing Then
        Set mN = CreateObject("Scripting.Dictionary")
        Set tb = lo("tbl_UI")
        v = tb.DataBodyRange.Value
        For i = 1 To UBound(v, 1)
            mN(CStr(v(i, 1))) = CStr(v(i, 2))
        Next i
    End If
    If mN.Exists(key) Then t = mN(key) Else t = key
End Function

' Entry point: run once after importing this module.
Public Sub RunDesign()
    On Error GoTo fail
    Set mN = Nothing
    BeginEdit
    LoadUI
    Set mN = Nothing
    BuildHome
    StyleTables
    EndEdit
    shHome.Activate
    Ask t("msgDesignDone")
    Exit Sub
fail:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    EndEdit
    Ask "Error " & Err.Number & ": " & Err.Description
End Sub

Private Sub LoadUI()
    Dim st As Object, txt As String, lines() As String, i As Long, p As Long, k As String, tb As ListObject, r As Long
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile ThisWorkbook.path & "\..\ui-text\ui_new.txt"
    txt = st.ReadText: st.Close
    txt = Replace(txt, vbCr, "")
    lines = Split(txt, vbLf)
    Set tb = lo("tbl_UI")
    For i = 0 To UBound(lines)
        p = InStr(lines(i), "|")
        If p > 1 Then
            k = Left$(lines(i), p - 1)
            r = FindRow(tb, k)
            If r = 0 Then tb.ListRows.Add: r = tb.ListRows.Count
            tb.DataBodyRange(r, 1).Value = k
            tb.DataBodyRange(r, 2).Value = Mid$(lines(i), p + 1)
        End If
    Next i
End Sub

Private Sub DelName(ByVal nm As String)
    On Error Resume Next
    ThisWorkbook.Names(nm).Delete
    On Error GoTo 0
End Sub

Private Sub DelSheet(ByVal nm As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    If Not ws Is Nothing Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If
End Sub

Private Sub Paint(ByVal ws As Worksheet, ByVal lastRow As Long)
    ws.Cells.Font.Name = "Segoe UI"
    ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, 15)).Interior.Color = cBg()
    ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, 15)).Font.Color = cTx()
    ws.Columns(1).ColumnWidth = 2
    ws.Range(ws.Columns(2), ws.Columns(13)).ColumnWidth = 13
    ws.Columns(14).ColumnWidth = 2
    ws.Columns(15).ColumnWidth = 2
    ws.DisplayRightToLeft = False
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.Zoom = 90
End Sub

Private Sub Card(ByVal ws As Worksheet, ByVal idx As Long, ByVal lbl As String, ByVal valF As String, ByVal fmt As String, ByVal subF As String, ByVal accent As Long)
    Dim c1 As Long: c1 = 11 - 3 * idx
    With ws.Range(ws.Cells(5, c1), ws.Cells(8, c1 + 2))
        .Interior.Color = cCard2()
        .Borders(xlEdgeTop).Color = accent: .Borders(xlEdgeTop).Weight = xlThick
        .Borders(xlEdgeLeft).Color = cBg(): .Borders(xlEdgeLeft).Weight = xlThick
        .Borders(xlEdgeRight).Color = cBg(): .Borders(xlEdgeRight).Weight = xlThick
    End With
    ws.Range(ws.Cells(5, c1), ws.Cells(5, c1 + 2)).Merge
    ws.Range(ws.Cells(6, c1), ws.Cells(7, c1 + 2)).Merge
    ws.Range(ws.Cells(8, c1), ws.Cells(8, c1 + 2)).Merge
    With ws.Cells(5, c1)
        .Value = lbl: .Font.Size = 11: .Font.Color = cMut(): .HorizontalAlignment = xlRight: .IndentLevel = 1: .ReadingOrder = xlRTL
    End With
    With ws.Cells(6, c1)
        .Formula = valF: .NumberFormat = fmt: .Font.Size = 26: .Font.Bold = True: .Font.Color = cTx()
        .HorizontalAlignment = xlRight: .VerticalAlignment = xlCenter: .IndentLevel = 1
    End With
    With ws.Cells(8, c1)
        .Formula = subF: .Font.Size = 10: .Font.Color = accent: .HorizontalAlignment = xlRight: .IndentLevel = 1: .ReadingOrder = xlRTL
    End With
End Sub

Private Sub HomeBtn(ByVal ws As Worksheet)
    Dim shp As Shape
    For Each shp In ws.Shapes
        If shp.Name = "btnHome" Then shp.Delete: Exit For
    Next shp
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("B1").Left, 4, 96, 22)
    shp.Name = "btnHome"
    shp.Fill.ForeColor.RGB = cTeal(): shp.Line.Visible = msoFalse
    shp.TextFrame2.TextRange.text = t("btnHome")
    shp.TextFrame2.TextRange.Font.Size = 10: shp.TextFrame2.TextRange.Font.Bold = msoTrue
    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(30, 30, 30)
    shp.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter: shp.TextFrame2.VerticalAnchor = msoAnchorMiddle
    shp.OnAction = "Nav_Home"
    shp.Placement = xlFreeFloating
End Sub

Private Sub BuildDashboard()
    Dim wd As Worksheet, wc As Worksheet, nmD As String, i As Long, Q As String, r As Long
    nmD = t("navDash")
    DelName "mP": DelName "dMonth": DelName "dDept": DelName "DashMonths"
    DelSheet nmD: DelSheet "DashCalc"
    Set wd = ThisWorkbook.Worksheets.Add(After:=shHome)
    wd.Name = nmD
    Set wc = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    wc.Name = "DashCalc"
    Q = "'" & nmD & "'!"
    ' --- filters (named cells)
    wd.Range("B2").NumberFormat = "@"
    wd.Range("B2").Value = CStr(Setting("CurrentMonth"))
    wd.Range("B3").Value = t("lblAll")
    ThisWorkbook.Names.Add Name:="dMonth", RefersTo:="=" & Q & "$B$2"
    ThisWorkbook.Names.Add Name:="dDept", RefersTo:="=" & Q & "$B$3"
    ' --- calc sheet
    wc.Range("A3").Value = "work": wc.Range("B3").Value = t("ar01")
    wc.Range("A4").Value = "all": wc.Range("B4").Value = t("lblAll")
    ThisWorkbook.Names.Add Name:="mP", RefersTo:="=(INDEX(tbl_Payroll,0,1)=dMonth)*(((dDept=DashCalc!$B$4)+(INDEX(tbl_Payroll,0,4)=dDept))>0)"
    wc.Range("B6").Formula = "=SUMPRODUCT(mP*INDEX(tbl_Payroll,0,26))"
    wc.Range("B7").Formula = "=SUMPRODUCT(mP*1)"
    wc.Range("B8").Formula = "=IFERROR(B6/B7,0)"
    wc.Range("B9").Formula = "=SUMPRODUCT(mP*INDEX(tbl_Payroll,0,10))"
    wc.Range("B10").Formula = "=SUMPRODUCT(mP*INDEX(tbl_Payroll,0,19))"
    wc.Range("B11").Formula = "=SUMPRODUCT(mP*(INDEX(tbl_Payroll,0,13)+INDEX(tbl_Payroll,0,14)+INDEX(tbl_Payroll,0,15)+INDEX(tbl_Payroll,0,16)))"
    wc.Range("D3").Formula = "=$B$4"
    For i = 1 To 5
        wc.Cells(3 + i, 4).Formula = "=E" & (2 + i)
    Next i
    For i = 1 To 5
        wc.Cells(2 + i, 5).Formula = "=IFERROR(INDEX(INDEX(tbl_Departments,0,2),ROWS(E$3:E" & (2 + i) & ")),"""")"
        wc.Cells(2 + i, 9).Formula = "=SUMPRODUCT((INDEX(tbl_Payroll,0,1)=dMonth)*(INDEX(tbl_Payroll,0,4)=E" & (2 + i) & ")*INDEX(tbl_Payroll,0,26))"
    Next i
    wc.Range("K3").Formula2 = "=SORTBY(HSTACK(E3:E7,I3:I7),I3:I7,-1)"
    wc.Range("G3").Formula2 = "=IFERROR(SORT(UNIQUE(INDEX(tbl_Payroll,0,1))),"""")"
    ThisWorkbook.Names.Add Name:="DashMonths", RefersTo:="=DashCalc!$G$3#"
    wc.Range("N3").Formula2 = "=LET(c,INDEX(tbl_CostCenters,0,2),k,MAP(INDEX(tbl_CostCenters,0,1),LAMBDA(x,SUMPRODUCT((INDEX(tbl_DailyLog,0,3)=dMonth)*(INDEX(tbl_DailyLog,0,6)=x)*(INDEX(tbl_DailyLog,0,5)=$B$3)))),TAKE(SORTBY(HSTACK(c,k),k,-1),5))"
    For i = 1 To 31
        wc.Cells(2 + i, 17).Value = i
        wc.Cells(2 + i, 18).Formula = "=IF(Q" & (2 + i) & ">DAY(EOMONTH(DATE(VALUE(LEFT(dMonth,4)),VALUE(RIGHT(dMonth,2)),1),0)),NA(),SUMPRODUCT((INDEX(tbl_DailyLog,0,2)=DATE(VALUE(LEFT(dMonth,4)),VALUE(RIGHT(dMonth,2)),Q" & (2 + i) & "))*(INDEX(tbl_DailyLog,0,5)=$B$3)))"
    Next i
    ' --- dashboard layout
    Paint wd, 46
    wd.Columns(2).ColumnWidth = 18
    wd.Rows(1).RowHeight = 30: wd.Rows(2).RowHeight = 34: wd.Rows(3).RowHeight = 24: wd.Rows(4).RowHeight = 10
    wd.Rows(5).RowHeight = 24: wd.Rows(6).RowHeight = 24: wd.Rows(7).RowHeight = 24: wd.Rows(8).RowHeight = 22: wd.Rows(9).RowHeight = 10
    wd.Range("D2:M2").Merge: wd.Range("D3:M3").Merge
    With wd.Range("D2")
        .Value = t("dashTitle"): .Font.Size = 22: .Font.Bold = True: .HorizontalAlignment = xlRight: .ReadingOrder = xlRTL
    End With
    With wd.Range("D3")
        .Value = t("dashSub"): .Font.Size = 11: .Font.Color = cMut(): .HorizontalAlignment = xlRight: .ReadingOrder = xlRTL
    End With
    wd.Range("C2").Value = t("lblMonthSel"): wd.Range("C3").Value = t("lblDeptSel")
    With wd.Range("C2:C3")
        .Font.Color = cMut(): .HorizontalAlignment = xlRight: .VerticalAlignment = xlCenter: .ReadingOrder = xlRTL
    End With
    With wd.Range("B2:B3")
        .Interior.Color = cCard2(): .Font.Color = cTeal(): .Font.Bold = True: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Locked = False: .Borders.Color = cTeal(): .Borders.Weight = xlThin
    End With
    With wd.Range("B2").Validation
        .Delete: .Add xlValidateList, xlValidAlertStop, xlBetween, "=DashMonths"
    End With
    With wd.Range("B3").Validation
        .Delete: .Add xlValidateList, xlValidAlertStop, xlBetween, "=DashCalc!$D$3:$D$8"
    End With
    Card wd, 0, t("kpiNet"), "=DashCalc!B6", "#,##0", "=""" & t("kpiAvg") & ": ""&TEXT(DashCalc!B8,""#,##0"")&""  |  " & t("kpiWorkers") & ": ""&DashCalc!B7", cTeal()
    Card wd, 1, t("kpiWorkDays"), "=DashCalc!B9", "#,##0", "=""" & t("kpiWorkDaysSub") & """", cBlue()
    Card wd, 2, t("kpiOT"), "=DashCalc!B10", "#,##0", "=""" & t("kpiOTSub") & """", cAmber()
    Card wd, 3, t("kpiUnpaid"), "=DashCalc!B11", "#,##0", "=""" & t("kpiUnpaidSub") & """", cRose()
    MkBar wd, wd.Range("B10:G26"), wc.Range("K3:L7"), t("chDept"), cBlue()
    MkDonut wd, wd.Range("H10:M26"), wc.Range("K3:L7"), t("chShare")
    MkBar2 wd, wd.Range("H28:M44"), wc.Range("N3:O7"), t("chTop"), cTeal()
    MkDaily wd, wd.Range("B28:G44"), wc, t("chDaily"), cVio()
    HomeBtn wd
    wc.Visible = xlSheetHidden
    wd.Tab.Color = cTeal()
End Sub

Private Function NewChart(ByVal ws As Worksheet, ByVal pos As Range, ByVal typ As Long, ByVal ttl As String) As Chart
    Dim co As ChartObject, ch As Chart
    Set co = ws.ChartObjects.Add(pos.Left + 4, pos.Top + 2, pos.Width - 8, pos.Height - 4)
    Set ch = co.Chart
    ch.ChartType = typ
    ch.ChartArea.Format.Fill.ForeColor.RGB = cCard()
    ch.ChartArea.Format.Line.Visible = msoFalse
    ch.PlotArea.Format.Fill.Visible = msoFalse
    ch.HasTitle = True
    ch.ChartTitle.text = ttl
    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = cTx()
    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Size = 13
    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Bold = msoTrue
    Set NewChart = ch
End Function

Private Sub StyleAxes(ByVal ch As Chart)
    On Error Resume Next
    ch.Axes(xlCategory).TickLabels.Font.Color = cMut()
    ch.Axes(xlCategory).Format.Line.ForeColor.RGB = cLine()
    ch.Axes(xlValue).TickLabels.Font.Color = cMut()
    ch.Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = cLine()
    ch.Axes(xlValue).Format.Line.Visible = msoFalse
End Sub

Private Sub MkBar(ByVal ws As Worksheet, ByVal pos As Range, ByVal src As Range, ByVal ttl As String, ByVal clr As Long)
    Dim ch As Chart
    Set ch = NewChart(ws, pos, xlBarClustered, ttl)
    ch.SetSourceData src, xlColumns
    ch.HasLegend = False
    ch.ChartGroups(1).GapWidth = 60
    With ch.SeriesCollection(1)
        .Format.Fill.ForeColor.RGB = clr
        .HasDataLabels = True
        .DataLabels.NumberFormat = "#,##0"
        .DataLabels.Font.Color = cTx()
    End With
    StyleAxes ch
    ch.Axes(xlCategory).ReversePlotOrder = True
End Sub

Private Sub MkBar2(ByVal ws As Worksheet, ByVal pos As Range, ByVal src As Range, ByVal ttl As String, ByVal clr As Long)
    MkBar ws, pos, src, ttl, clr
End Sub

Private Sub MkDonut(ByVal ws As Worksheet, ByVal pos As Range, ByVal src As Range, ByVal ttl As String)
    Dim ch As Chart, i As Long, cols As Variant
    cols = Array(cBlue(), cTeal(), cVio(), cAmber(), cRose())
    Set ch = NewChart(ws, pos, xlDoughnut, ttl)
    ch.SetSourceData src, xlColumns
    ch.HasLegend = True
    ch.Legend.Position = xlLegendPositionRight
    ch.Legend.Font.Color = cMut()
    ch.ChartGroups(1).DoughnutHoleSize = 60
    With ch.SeriesCollection(1)
        For i = 1 To .Points.Count
            .Points(i).Format.Fill.ForeColor.RGB = cols((i - 1) Mod 5)
            .Points(i).Format.Line.ForeColor.RGB = cCard()
        Next i
        .HasDataLabels = True
        .DataLabels.ShowPercentage = True
        .DataLabels.ShowValue = False
        .DataLabels.Font.Color = RGB(255, 255, 255)
        .DataLabels.Font.Bold = True
    End With
End Sub

Private Sub MkDaily(ByVal ws As Worksheet, ByVal pos As Range, ByVal wc As Worksheet, ByVal ttl As String, ByVal clr As Long)
    Dim ch As Chart
    Set ch = NewChart(ws, pos, xlColumnClustered, ttl)
    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop
    With ch.SeriesCollection.NewSeries
        .Values = wc.Range("R3:R33")
        .XValues = wc.Range("Q3:Q33")
        .Format.Fill.ForeColor.RGB = clr
    End With
    ch.HasLegend = False
    ch.ChartGroups(1).GapWidth = 40
    StyleAxes ch
End Sub

Private Sub BuildHome()
    Dim ws As Worksheet, shp As Shape, G As Long, k As Long, items As Variant, caps As Variant, acc As Variant, c1 As Long, x As Single, w As Single, y As Single
    Set ws = shHome
    For Each shp In ws.Shapes
        shp.Delete
    Next shp
    ws.Cells.Clear
    ws.Cells.UnMerge
    Paint ws, 40
    ws.Rows(1).RowHeight = 12: ws.Rows(2).RowHeight = 36: ws.Rows(3).RowHeight = 24: ws.Rows(4).RowHeight = 10
    ws.Rows(5).RowHeight = 24: ws.Rows(6).RowHeight = 24: ws.Rows(7).RowHeight = 24: ws.Rows(8).RowHeight = 22: ws.Rows(9).RowHeight = 14
    ws.Range("D2:M2").Merge: ws.Range("D3:M3").Merge
    With ws.Range("D2")
        .Value = t("homeTitle"): .Font.Size = 24: .Font.Bold = True: .HorizontalAlignment = xlRight: .ReadingOrder = xlRTL
    End With
    With ws.Range("D3")
        .Formula = "=CompanyName&"" - " & t("homeSub") & """": .Font.Size = 11: .Font.Color = cMut(): .HorizontalAlignment = xlRight: .ReadingOrder = xlRTL
    End With
    ws.Range("B2:C2").Merge: ws.Range("B3:C3").Merge
    With ws.Range("B2")
        .Formula = "=""" & t("lblMonth") & " ""&CurrentMonth": .Font.Size = 12: .Font.Bold = True: .Font.Color = cTeal(): .HorizontalAlignment = xlCenter
    End With
    ws.Range("B2:C2").Interior.Color = cCard2()
    Card ws, 0, t("homeKpiWorkers"), "=COUNTIF(INDEX(tbl_Workers,0,17),""<>" & t("ar12") & """)", "#,##0", "=""" & t("homeSubW") & " ""&COUNTA(INDEX(tbl_Departments,0,1))", cTeal()
    Card ws, 1, t("homeKpiNet"), "=SUMPRODUCT((INDEX(tbl_Payroll,0,1)=CurrentMonth)*INDEX(tbl_Payroll,0,26))", "#,##0", _
        "=IF(SUMPRODUCT((INDEX(tbl_MonthClose,0,1)=CurrentMonth)*(INDEX(tbl_MonthClose,0,2)=""" & t("stClosed") & """))>0,""" & t("stClosed") & """,""" & t("statusOpen") & """)", cBlue()
    Card ws, 2, t("homeKpiRej"), "=COUNTA(INDEX(tbl_ImportErrors,0,1))", "#,##0", "=""" & t("homeSubRej") & """", cAmber()
    Card ws, 3, t("homeKpiProj"), "=COUNTIF(INDEX(tbl_CostCenters,0,5),""<>" & t("stProjDone") & """)", "#,##0", "=""" & t("homeSubProj") & """", cVio()
    caps = Array("grpData", "grpDaily", "grpPay", "grpReports")
    acc = Array(cBlue(), cTeal(), cAmber(), cVio())
    items = Array( _
        Array("navWorkers|Nav_Workers", "navProjects|Nav_Projects", "navSupervisors|Nav_Supervisors"), _
        Array("navDaily|Nav_Daily", "navImport|Nav_Import", "navErrors|Nav_Errors"), _
        Array("navLoans|Nav_Loans", "navAdjust|Nav_Adjust", "navPayroll|Nav_Payroll", "navPay|Nav_Pay", "navPayExport|Nav_PayExport"), _
        Array("navDash|Nav_Dash", "navCost|Nav_Cost", "navAccr|Nav_Accr", "navJE|Nav_JE", "navClose|Nav_Close", "navSlip|Nav_Slip", "navAudit|Nav_Audit"))
    For G = 0 To 3
        c1 = 11 - 3 * G
        x = ws.Cells(1, c1).Left + 6
        w = ws.Cells(1, c1).Width * 0 + ws.Range(ws.Cells(1, c1), ws.Cells(1, c1 + 2)).Width - 12
        ws.Range(ws.Cells(10, c1), ws.Cells(10, c1 + 2)).Merge
        With ws.Cells(10, c1)
            .Value = t(caps(G)): .Font.Size = 13: .Font.Bold = True: .Font.Color = acc(G): .HorizontalAlignment = xlRight: .ReadingOrder = xlRTL: .IndentLevel = 1
        End With
        ws.Range(ws.Cells(10, c1), ws.Cells(10, c1 + 2)).Borders(xlEdgeBottom).Color = acc(G)
        ws.Range(ws.Cells(10, c1), ws.Cells(10, c1 + 2)).Borders(xlEdgeBottom).Weight = xlMedium
        For k = 0 To UBound(items(G))
            y = ws.Range("B12").Top + k * 50
            Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, 42)
            shp.Name = Split(items(G)(k), "|")(0)
            shp.Fill.ForeColor.RGB = cCard2()
            shp.Line.ForeColor.RGB = acc(G): shp.Line.Weight = 1
            shp.Adjustments(1) = 0.2
            With shp.TextFrame2
                .TextRange.text = t(Split(items(G)(k), "|")(0))
                .TextRange.Font.Size = 13: .TextRange.Font.Bold = msoTrue: .TextRange.Font.Name = "Segoe UI"
                .TextRange.Font.Fill.ForeColor.RGB = cTx()
                .TextRange.ParagraphFormat.Alignment = msoAlignCenter: .VerticalAnchor = msoAnchorMiddle
            End With
            shp.OnAction = Split(items(G)(k), "|")(1)
            shp.Placement = xlFreeFloating
        Next k
    Next G
    ws.Tab.Color = cBlue()
End Sub

Private Sub StyleTables()
    Dim ws As Worksheet, tb As ListObject
    For Each ws In ThisWorkbook.Worksheets
        If ws.CodeName <> "shSpec" Then
            For Each tb In ws.ListObjects
                If tb.Name <> "tbl_UI" And tb.Name <> "tbl_FormSpec" Then
                    On Error Resume Next
                    tb.TableStyle = "TableStyleMedium2"
                    tb.ShowTableStyleRowStripes = True
                    With tb.HeaderRowRange
                        .Interior.Color = RGB(43, 43, 43)
                        .Font.Color = RGB(255, 255, 255)
                        .Font.Bold = True
                        .HorizontalAlignment = xlCenter
                        .VerticalAlignment = xlCenter
                        .WrapText = True
                    End With
                    On Error GoTo 0
                End If
            Next tb
        End If
    Next ws
End Sub

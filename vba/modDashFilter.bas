Attribute VB_Name = "modDashFilter"
Option Explicit
' Dashboard helpers: Arabic sheet lookup (sheet-level name IsDashboard = "mgmt" / "ops"),
' gold month buttons that drive the hidden month slicer, and navigation.
' Arabic captions come from ui-text\ui_gold.txt (UTF-8); no Arabic in this source file.
Private mU As Object
Private mSilent As Boolean

Public Function GT(ByVal key As String) As String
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
    If mU.Exists(key) Then GT = mU(key) Else GT = key
End Function

Public Sub MarkDash(ByVal ws As Worksheet, ByVal kind As String)
    On Error Resume Next
    ws.Names("IsDashboard").Delete
    On Error GoTo 0
    ws.Names.Add Name:="IsDashboard", RefersTo:="=""" & kind & """", Visible:=False
End Sub

Public Function DashKind(ByVal ws As Worksheet) As String
    Dim v As String
    On Error Resume Next
    v = ws.Names("IsDashboard").RefersTo
    On Error GoTo 0
    DashKind = Replace(Replace(v, "=", ""), """", "")
End Function

Public Function IsDash(ByVal ws As Worksheet) As Boolean
    IsDash = (Len(DashKind(ws)) > 0)
End Function

Public Function DashSheet(ByVal kind As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If DashKind(ws) = kind Then Set DashSheet = ws: Exit Function
    Next ws
End Function

Public Sub DelDash(ByVal kind As String)
    Dim ws As Worksheet
    Set ws = DashSheet(kind)
    If Not ws Is Nothing Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If
End Sub

Public Function DashTabName(ByVal kind As String) As String
    Select Case kind
        Case "mgmt": DashTabName = GT("gdTabMgmt")
        Case "review": DashTabName = GT("rvTab")
        Case Else: DashTabName = GT("gdTabOps")
    End Select
End Function

Public Sub Nav_Dash()
    Dim ws As Worksheet
    Set ws = DashSheet("mgmt")
    If Not ws Is Nothing Then ws.Activate
End Sub

Public Sub Nav_DashOps()
    Dim ws As Worksheet
    Set ws = DashSheet("ops")
    If Not ws Is Nothing Then ws.Activate
End Sub

' ---------- gold filter buttons (month + department) that drive hidden slicers
Public Sub Nav_Review()
    Dim ws As Worksheet
    Set ws = DashSheet("review")
    If Not ws Is Nothing Then ws.Activate
End Sub

' last used column of each dashboard (for fitting the window and the PDF)
Private Function LastCol(ByVal ws As Worksheet) As Long
    Select Case DashKind(ws)
        Case "mgmt": LastCol = 18
        Case "review": LastCol = 14
        Case Else: LastCol = 15
    End Select
End Function

Private Function CacheOf(ByVal prefix As String) As SlicerCache
    On Error Resume Next
    If prefix = "fbM_" Then Set CacheOf = ThisWorkbook.SlicerCaches("Slicer_MonthKey") Else Set CacheOf = ThisWorkbook.SlicerCaches("Slicer_Dept")
End Function

Public Sub BuildMonthButtons(ByVal ws As Worksheet)
    Dim i As Long, y As Single, x0 As Single, xr As Single, b As Shape, back As Object, ev As Boolean
    ' Excel measures shape positions from another origin on a right-to-left sheet that is not active, so activate it first
    If ws.DisplayRightToLeft And Not ActiveSheet Is ws Then
        ev = Application.EnableEvents: Application.EnableEvents = False
        Set back = ActiveSheet: ws.Activate
    End If
    For i = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(i).Name Like "fbM_*" Or ws.Shapes(i).Name Like "fbD_*" Or ws.Shapes(i).Name Like "fbLabel*" Or ws.Shapes(i).Name = "btnPdf" Then ws.Shapes(i).Delete
    Next i
    Dim rv As Boolean: rv = (DashKind(ws) = "review")
    ws.Rows(3).RowHeight = IIf(rv, 40, 72)
    x0 = ws.Range("C3").Left
    y = ws.Range("C3").Top + 4
    BuildRow ws, "fbM_", GT("gdMonth"), GT("gdAllMonths"), x0, y, "SetMonthFilter"
    If Not rv Then If Not CacheOf("fbD_") Is Nothing Then BuildRow ws, "fbD_", GT("gdDept"), GT("gdAllDepts"), x0, y + 34, "SetDeptFilter"
    ' PDF button at the far end of the first row
    If rv Then xr = ws.Range("M3").Left + ws.Range("M3").Width - 110 Else xr = ws.Range("N3").Left + ws.Range("N3").Width - 110
    Set b = ws.Shapes.AddShape(msoShapeRoundedRectangle, xr, y, 110, 26)
    b.Name = "btnPdf": b.Line.ForeColor.RGB = RGB(230, 176, 60): b.Line.Weight = 1.25
    b.Fill.ForeColor.RGB = RGB(43, 43, 43): b.Shadow.Visible = msoFalse
    With b.TextFrame2
        .TextRange.text = GT("gdPdf"): .TextRange.ParagraphFormat.TextDirection = msoTextDirectionRightToLeft: .TextRange.Font.Size = 11: .TextRange.Font.Bold = msoTrue: .TextRange.Font.Name = "Segoe UI"
        .TextRange.Font.Fill.ForeColor.RGB = RGB(230, 176, 60)
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter: .VerticalAnchor = msoAnchorMiddle
    End With
    b.OnAction = "ExportDashPDF": b.Placement = xlFreeFloating
    ColorButtons ws, "fbM_"
    ColorButtons ws, "fbD_"
    If Not back Is Nothing Then back.Activate: Application.EnableEvents = ev
End Sub

Private Sub BuildRow(ByVal ws As Worksheet, ByVal prefix As String, ByVal lbl As String, ByVal allCap As String, ByVal x As Single, ByVal y As Single, ByVal macro As String)
    Dim sc As SlicerCache, si As SlicerItem, t As Shape, i As Long
    Set sc = CacheOf(prefix)
    Set t = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, 70, 26)
    t.Name = "fbLabel" & prefix: t.Fill.Visible = msoFalse: t.Line.Visible = msoFalse
    With t.TextFrame2
        .TextRange.text = lbl: .TextRange.Font.Size = 12: .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = RGB(160, 160, 160): .VerticalAnchor = msoAnchorMiddle
    End With
    x = x + 74
    If DashKind(ws) <> "review" Then AddBtn ws, prefix, 0, allCap, x, y, macro: x = x + 104   ' the review page shows one month at a time
    For Each si In sc.SlicerCacheLevels(1).SlicerItems
        i = i + 1
        If si.HasData And Len(si.Caption) > 0 Then
            AddBtn ws, prefix, i, si.Caption, x, y, macro
            x = x + 104
        End If
    Next si
End Sub

Private Sub AddBtn(ByVal ws As Worksheet, ByVal prefix As String, ByVal idx As Long, ByVal cap As String, ByVal x As Single, ByVal y As Single, ByVal macro As String)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y, 96, 26)
    shp.Name = prefix & idx
    shp.Line.Visible = msoFalse
    shp.Shadow.Visible = msoFalse
    With shp.TextFrame2
        .TextRange.text = cap: .TextRange.Font.Size = 11: .TextRange.Font.Bold = msoTrue: .TextRange.Font.Name = "Segoe UI"
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter: .VerticalAnchor = msoAnchorMiddle
        .MarginLeft = 2: .MarginRight = 2
    End With
    shp.OnAction = "'" & macro & " " & idx & "'"
    shp.Placement = xlFreeFloating
End Sub

Private Function SelectedIdx(ByVal prefix As String) As Long
    Dim sc As SlicerCache, si As SlicerItem, i As Long, n As Long, k As Long
    Set sc = CacheOf(prefix)
    If sc Is Nothing Then Exit Function
    If sc.FilterCleared Then SelectedIdx = 0: Exit Function
    For Each si In sc.SlicerCacheLevels(1).SlicerItems
        i = i + 1
        If si.Selected And si.HasData Then n = n + 1: k = i
    Next si
    If n = 1 Then SelectedIdx = k Else SelectedIdx = 0
End Function

Private Sub ColorButtons(ByVal ws As Worksheet, ByVal prefix As String)
    Dim shp As Shape, sel As Long
    sel = SelectedIdx(prefix)
    For Each shp In ws.Shapes
        If shp.Name Like prefix & "*" Then
            If CLng(Mid$(shp.Name, Len(prefix) + 1)) = sel Then
                shp.Fill.ForeColor.RGB = RGB(230, 176, 60)
                shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(30, 30, 30)
            Else
                shp.Fill.ForeColor.RGB = RGB(52, 52, 52)
                shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(217, 217, 217)
            End If
        End If
    Next shp
End Sub

Private Sub ApplyFilter(ByVal prefix As String, ByVal idx As Long)
    Dim sc As SlicerCache, ws As Worksheet
    Set sc = CacheOf(prefix)
    Application.ScreenUpdating = False
    If idx = 0 Then
        sc.ClearManualFilter
    Else
        sc.VisibleSlicerItemsList = Array(sc.SlicerCacheLevels(1).SlicerItems(idx).Name)
    End If
    For Each ws In ThisWorkbook.Worksheets
        If IsDash(ws) Then ColorButtons ws, prefix
    Next ws
    Application.ScreenUpdating = True
    Application.CalculateUntilAsyncQueriesDone
End Sub

Public Sub SetMonthFilter(ByVal idx As Long)
    ApplyFilter "fbM_", idx
End Sub

Public Sub SetDeptFilter(ByVal idx As Long)
    ApplyFilter "fbD_", idx
End Sub

' Run after a new month is loaded into the model: rebuilds the filter buttons on both dashboards.
Public Sub RefreshMonthButtons()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If IsDash(ws) Then BuildMonthButtons ws
    Next ws
    UpdateTrend
End Sub

' ---------- export the active dashboard to PDF (Exports folder)
Public Sub ExportDashPDF()
    Dim ws As Worksheet, shp As Shape, lastRow As Long, r As Long, dirp As String, f As String
    Set ws = ActiveSheet
    If Not IsDash(ws) Then Exit Sub
    For Each shp In ws.Shapes
        r = shp.BottomRightCell.Row
        If r > lastRow Then lastRow = r
    Next shp
    If DashKind(ws) = "review" Then lastRow = 46
    dirp = ThisWorkbook.path & "\Exports"
    If Len(Dir(dirp, vbDirectory)) = 0 Then MkDir dirp
    f = dirp & "\dashboard_" & DashKind(ws) & "_" & CStr(Setting("CurrentMonth")) & ".pdf"
    With ws.PageSetup
        .PrintArea = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow + 1, LastCol(ws))).Address
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHorizontally = True
    End With
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=f, Quality:=xlQualityStandard, IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=False
    If Not mSilent Then Ask GT("gdPdfDone") & vbLf & f
End Sub

' ---------- alerts panel on the management dashboard (month = the one picked in the filter; CurrentMonth when all are shown; reads tables only)
Public Sub BuildAlerts(ByVal ws As Worksheet)
    Dim r As Range, none As String, tk As String, last As Long, shp As Shape, a As Variant
    ws.Columns("O").ColumnWidth = 2: ws.Columns("P").ColumnWidth = 40: ws.Columns("Q").ColumnWidth = 11: ws.Columns("R").ColumnWidth = 3
    last = 46
    For Each shp In ws.Shapes
        If shp.HasChart Then If shp.BottomRightCell.Row > last Then last = shp.BottomRightCell.Row
    Next shp
    Set r = ws.Range("P5:Q" & last)
    r.Clear
    r.Interior.Color = RGB(43, 43, 43): r.Font.Name = "Segoe UI": r.Font.Color = RGB(235, 235, 235)
    r.HorizontalAlignment = xlRight: r.ReadingOrder = xlRTL
    r.Borders(xlEdgeTop).Color = RGB(230, 176, 60): r.Borders(xlEdgeTop).Weight = xlThick
    With ws.Range("P5"): .Value = GT("alTitle"): .Font.Size = 16: .Font.Bold = True: .Font.Color = RGB(230, 176, 60): End With
    With ws.Range("P6"): .Formula = "=""" & GT("alSub") & " ""&UNICHAR(8206)&SelMonth": .Font.Size = 9: .Font.Color = RGB(160, 160, 160): End With
    none = """" & GT("alNone") & """"
    tk = ",IF(COLUMNS(x)=1,x,TAKE(SORTBY(x,INDEX(x,0,2),-1),5)))"
    AlertHead ws, "P8", GT("alTopOT")
    ws.Range("P9").Formula2 = "=LET(t,tbl_Payroll,x,FILTER(HSTACK(INDEX(t,0,3),INDEX(t,0,19)),(INDEX(t,0,1)=SelMonth)*(INDEX(t,0,19)>0)," & none & ")" & tk
    AlertHead ws, "P15", GT("alNetNeg")
    ws.Range("P16").Formula2 = "=LET(t,tbl_Payroll,x,FILTER(HSTACK(INDEX(t,0,3),INDEX(t,0,26)),(INDEX(t,0,1)=SelMonth)*(INDEX(t,0,26)<=0)," & none & ")" & Replace(tk, ",-1),5", ",1),5")
    ws.Range("Q15").Formula = "=SUMPRODUCT((INDEX(tbl_Payroll,0,1)=SelMonth)*(INDEX(tbl_Payroll,0,26)<=0))"
    AlertHead ws, "P22", GT("alProjHigh")
    ws.Range("P23").Formula2 = "=LET(m,SelMonth,t,tbl_CostAlloc,p,UNIQUE(FILTER(INDEX(t,0,4),INDEX(t,0,1)=m,"""")),c,SUMIFS(INDEX(t,0,10),INDEX(t,0,4),p,INDEX(t,0,1),m),d,SUMIFS(INDEX(t,0,5),INDEX(t,0,4),p,INDEX(t,0,1),m),cpd,IFERROR(c/d,0),avg,IFERROR(SUM(c)/SUM(d),0),x,FILTER(HSTACK(p,cpd),(cpd>avg*1.2)*(d>0)," & none & ")" & tk
    AlertHead ws, "P29", GT("alSupOT")
    ws.Range("P30").Formula2 = "=LET(m,SelMonth,t,tbl_DailyLog,s,UNIQUE(FILTER(INDEX(t,0,8),INDEX(t,0,3)=m,"""")),o,SUMIFS(INDEX(t,0,7),INDEX(t,0,8),s,INDEX(t,0,3),m),avg,AVERAGE(o),nm,XLOOKUP(s,INDEX(tbl_Supervisors,0,1),INDEX(tbl_Supervisors,0,2),s),x,FILTER(HSTACK(nm,o),o>avg*1.25," & none & ")" & tk
    AlertHead ws, "P36", GT("alAbsent")
    ws.Range("P37").Formula2 = "=LET(t,tbl_Payroll,x,FILTER(HSTACK(INDEX(t,0,3),INDEX(t,0,13)),(INDEX(t,0,1)=SelMonth)*(INDEX(t,0,13)>3)," & none & ")" & tk
    AlertHead ws, "P43", GT("alRejected")
    ws.Range("Q43").Formula = "=COUNTA(INDEX(tbl_ImportErrors,0,1))"
    For Each a In Array("Q9:Q13", "Q16:Q20", "Q23:Q27", "Q30:Q34", "Q37:Q41", "Q15", "Q43")
        With ws.Range(a)
            .NumberFormat = "#,##0": .Font.Color = RGB(230, 176, 60): .Font.Bold = True: .HorizontalAlignment = xlCenter
        End With
    Next a
    For Each a In Array("Q15", "Q43")
        With ws.Range(a)
            .Font.Size = 13
            With .FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, Formula1:="=0"): .Font.Color = RGB(239, 128, 128): End With
        End With
    Next a
End Sub

' Scale the window so the dashboard fills its width on any screen.
Public Sub FitDash(ByVal ws As Worksheet)
    On Error Resume Next
    If Not ActiveSheet Is ws Then Exit Sub
    ActiveWindow.DisplayHeadings = False: ActiveWindow.DisplayGridlines = False
    ws.Range(ws.Cells(1, 1), ws.Cells(1, LastCol(ws))).Select
    ActiveWindow.Zoom = True
    If ActiveWindow.Zoom > 160 Then ActiveWindow.Zoom = 160
    ActiveWindow.ScrollRow = 1: ActiveWindow.ScrollColumn = 1
    ws.Range("A1").Select
End Sub

Private Sub AlertHead(ByVal ws As Worksheet, ByVal addr As String, ByVal txt As String)
    With ws.Range(addr)
        .Value = txt: .Font.Size = 10: .Font.Bold = True: .Font.Color = RGB(190, 190, 190): .WrapText = False
        .HorizontalAlignment = xlRight: .ReadingOrder = xlRTL
    End With
    With ws.Range(ws.Range(addr), ws.Range(addr).Offset(0, 1)).Borders(xlEdgeBottom)
        .Color = RGB(166, 106, 24): .Weight = xlThin
    End With
End Sub

' Export without the confirmation message (for unattended runs)
Public Sub ExportQuiet(ByVal kind As String)
    mSilent = True
    DashSheet(kind).Activate
    ExportDashPDF
    mSilent = False
End Sub


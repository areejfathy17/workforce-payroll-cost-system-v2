Attribute VB_Name = "modCost"
Option Explicit
' Project costing + accrual: allocates each worker's cost to cost centers by work days / OT hours,
' builds department x cost-center accrual matrix, reconciliation with payroll and a balanced journal entry.
Private mC As Object

Private Function u(ByVal key As String) As String
    Dim tb As ListObject, v As Variant, i As Long
    If mC Is Nothing Then
        Set mC = CreateObject("Scripting.Dictionary")
        Set tb = lo("tbl_UI")
        v = tb.DataBodyRange.Value
        For i = 1 To UBound(v, 1)
            mC(CStr(v(i, 1))) = CStr(v(i, 2))
        Next i
    End If
    If mC.Exists(key) Then u = mC(key) Else u = key
End Function

Private Sub LoadUIFile(ByVal fname As String)
    Dim st As Object, txt As String, lines() As String, i As Long, p As Long, k As String, tb As ListObject, r As Long
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile ThisWorkbook.path & "\..\ui-text\" & fname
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

Private Function SheetNamed(ByVal nm As String) As Worksheet
    On Error Resume Next
    Set SheetNamed = ThisWorkbook.Worksheets(nm)
End Function

Private Function MakeSheet(ByVal nm As String, ByVal title As String, ByVal tblName As String, ByVal hdrs As Variant, ByVal tabClr As Long) As Worksheet
    Dim ws As Worksheet, n As Long, i As Long, lo2 As ListObject
    Set ws = SheetNamed(nm)
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nm
    End If
    ws.DisplayRightToLeft = True
    ws.Tab.Color = tabClr
    ws.Cells.Font.Name = "Segoe UI"
    ws.Range("A1").Value = title: ws.Range("A1").Font.Size = 16: ws.Range("A1").Font.Bold = True
    If Not tblName = "" Then
        If lo(tblName) Is Nothing Then
            n = UBound(hdrs) + 1
            For i = 0 To n - 1
                ws.Cells(3, i + 1).Value = hdrs(i)
            Next i
            Set lo2 = ws.ListObjects.Add(xlSrcRange, ws.Range(ws.Cells(3, 1), ws.Cells(4, n)), , xlYes)
            lo2.Name = tblName
            lo2.TableStyle = "TableStyleMedium2"
            For i = 1 To n
                ws.Columns(i).ColumnWidth = 14
            Next i
        End If
    End If
    Set MakeSheet = ws
End Function

Private Sub BackBtn(ByVal ws As Worksheet)
    Dim shp As Shape
    For Each shp In ws.Shapes
        If shp.Name = "btnHome" Then shp.Delete: Exit For
    Next shp
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("A1").Left + 2, 2, 90, 22)
    shp.Name = "btnHome"
    shp.Fill.ForeColor.RGB = RGB(15, 118, 110): shp.Line.Visible = msoFalse
    shp.TextFrame2.TextRange.text = u("btnHome")
    shp.TextFrame2.TextRange.Font.Size = 10: shp.TextFrame2.TextRange.Font.Bold = msoTrue
    shp.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter: shp.TextFrame2.VerticalAnchor = msoAnchorMiddle
    shp.OnAction = "Nav_Home"
    shp.Placement = xlFreeFloating
End Sub

Public Sub SetupCosts()
    On Error GoTo fail
    Dim wa As Worksheet, wj As Worksheet, wk As Worksheet
    BeginEdit
    LoadUIFile "ui_cost.txt"
    Set mC = Nothing
    Set wk = MakeSheet(u("shCost"), u("tCost"), "tbl_CostAlloc", Array(u("hMonth"), u("hDept"), u("hCC"), u("hProj"), u("hDays"), u("hOTH"), u("hWages"), u("hOTc"), u("hAdj"), u("hTotal")), RGB(180, 83, 9))
    Set wj = MakeSheet(u("shJE"), u("tJE"), "tbl_Journal", Array(u("hMonth"), u("hAcct"), u("hCode"), u("hDebit"), u("hCredit")), RGB(71, 85, 105))
    Set wa = MakeSheet(u("shAccr"), u("tAccr"), "", Array(), RGB(180, 83, 9))
    ' reconciliation table lives on the cost sheet, to the right of the allocation table
    If lo("tbl_CostRecon") Is Nothing Then
        Dim h As Variant, i As Long, lr As ListObject
        h = Array(u("hMonth"), u("hPayCost"), u("hAlloc"), u("hDiff"), u("hDed"), u("hLoan"), u("hNet"), u("hCheck"))
        wk.Range("L2").Value = u("tblRecon"): wk.Range("L2").Font.Bold = True
        For i = 0 To UBound(h)
            wk.Cells(3, 12 + i).Value = h(i)
            wk.Columns(12 + i).ColumnWidth = 15
        Next i
        Set lr = wk.ListObjects.Add(xlSrcRange, wk.Range(wk.Cells(3, 12), wk.Cells(4, 19)), , xlYes)
        lr.Name = "tbl_CostRecon": lr.TableStyle = "TableStyleMedium2"
    End If
    BuildAccrualMatrix wa
    BackBtn wk: BackBtn wj: BackBtn wa
    AddHomeButtons
    StyleCost wk, wj
    EndEdit
    shHome.Activate
    Ask u("msgCostSetup")
    Exit Sub
fail:
    EndEdit
    Ask "Error " & Err.Number & ": " & Err.Description
End Sub

Private Sub StyleCost(ByVal wk As Worksheet, ByVal wj As Worksheet)
    lo("tbl_CostAlloc").ListColumns(4).DataBodyRange.ColumnWidth = 24
    wk.Columns(2).ColumnWidth = 16: wk.Columns(3).ColumnWidth = 12
    wj.Columns(2).ColumnWidth = 26
End Sub

Private Sub AddHomeButtons()
    Dim shp As Shape, items As Variant, i As Long, x As Single, y As Single
    items = Array(Array("navCost", "Nav_Cost"), Array("navAccr", "Nav_Accr"), Array("navJE", "Nav_JE"))
    For i = 0 To 2
        For Each shp In shHome.Shapes
            If shp.Name = items(i)(0) Then shp.Delete: Exit For
        Next shp
        x = shHome.Range("B6").Left + 3 * 215
        y = shHome.Range("B6").Top + 30 + (3 + i) * 52
        Set shp = shHome.Shapes.AddShape(msoShapeRoundedRectangle, x, y, 200, 42)
        shp.Name = items(i)(0)
        shp.Fill.ForeColor.RGB = RGB(71, 85, 105): shp.Line.Visible = msoFalse
        shp.Adjustments(1) = 0.18
        With shp.TextFrame2
            .TextRange.text = u(items(i)(0))
            .TextRange.Font.Size = 12: .TextRange.Font.Bold = msoTrue: .TextRange.Font.Name = "Segoe UI"
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter: .VerticalAnchor = msoAnchorMiddle
        End With
        shp.OnAction = items(i)(1)
    Next i
End Sub

Private Sub BuildAccrualMatrix(ByVal wa As Worksheet)
    Dim ccT As ListObject, dT As ListObject, nCC As Long, nD As Long, i As Long, j As Long, r0 As Long, f As String
    Set ccT = lo("tbl_CostCenters"): Set dT = lo("tbl_Departments")
    nCC = ccT.ListRows.Count: nD = dT.ListRows.Count
    wa.Cells.ClearContents
    wa.Cells.Interior.Pattern = xlNone
    wa.Range("A1").Value = u("tAccr"): wa.Range("A1").Font.Size = 16: wa.Range("A1").Font.Bold = True
    wa.Range("A2").Formula = "=""" & u("lblMonth") & " ""&CurrentMonth"
    wa.Range("A2").Font.Bold = True
    r0 = 4
    wa.Cells(r0, 1).Value = u("hCode"): wa.Cells(r0, 2).Value = u("hProj")
    For j = 1 To nD
        wa.Cells(r0, 2 + j).Formula = "=INDEX(tbl_Departments,ROWS($A$1:$A" & j & "),2)"
    Next j
    wa.Cells(r0, 3 + nD).Value = u("hTotal")
    For i = 1 To nCC + 1
        If i <= nCC Then
            wa.Cells(r0 + i, 1).Value = ccT.DataBodyRange(i, 1).Value
            wa.Cells(r0 + i, 2).Value = ccT.DataBodyRange(i, 2).Value
        Else
            wa.Cells(r0 + i, 1).Value = u("codeUnalloc")
            wa.Cells(r0 + i, 2).Value = u("projUnalloc")
        End If
        For j = 1 To nD
            wa.Cells(r0 + i, 2 + j).Formula = "=SUMPRODUCT((INDEX(tbl_CostAlloc,0,1)=CurrentMonth)*(INDEX(tbl_CostAlloc,0,3)=$A" & (r0 + i) & ")*(INDEX(tbl_CostAlloc,0,2)=" & wa.Cells(r0, 2 + j).Address(True, False) & ")*INDEX(tbl_CostAlloc,0,10))"
        Next j
        wa.Cells(r0 + i, 3 + nD).Formula = "=SUM(" & wa.Range(wa.Cells(r0 + i, 3), wa.Cells(r0 + i, 2 + nD)).Address(False, False) & ")"
    Next i
    wa.Cells(r0 + nCC + 2, 2).Value = u("hTotal")
    For j = 1 To nD + 1
        wa.Cells(r0 + nCC + 2, 2 + j).Formula = "=SUM(" & wa.Range(wa.Cells(r0 + 1, 2 + j), wa.Cells(r0 + nCC + 1, 2 + j)).Address(False, False) & ")"
    Next j
    With wa.Range(wa.Cells(r0, 1), wa.Cells(r0, 3 + nD))
        .Interior.Color = RGB(15, 23, 42): .Font.Color = RGB(255, 255, 255): .Font.Bold = True: .HorizontalAlignment = xlCenter
    End With
    wa.Range(wa.Cells(r0 + 1, 3), wa.Cells(r0 + nCC + 2, 3 + nD)).NumberFormat = "#,##0.00"
    With wa.Range(wa.Cells(r0 + nCC + 2, 1), wa.Cells(r0 + nCC + 2, 3 + nD))
        .Font.Bold = True: .Interior.Color = RGB(226, 232, 240)
    End With
    wa.Range(wa.Cells(r0 + 1, 3 + nD), wa.Cells(r0 + nCC + 1, 3 + nD)).Font.Bold = True
    wa.Range(wa.Cells(r0, 1), wa.Cells(r0 + nCC + 2, 3 + nD)).Borders.Color = RGB(203, 213, 225)
    wa.Columns(1).ColumnWidth = 13: wa.Columns(2).ColumnWidth = 30
    For j = 3 To 3 + nD
        wa.Columns(j).ColumnWidth = 15
    Next j
    ' reconciliation box
    Dim c As Long: c = 5 + nD
    wa.Cells(r0, c).Value = u("tblRecon"): wa.Cells(r0, c).Font.Bold = True
    wa.Cells(r0 + 1, c).Value = u("hPayCost"): wa.Cells(r0 + 1, c + 1).Formula = "=SUMPRODUCT((INDEX(tbl_CostRecon,0,1)=CurrentMonth)*INDEX(tbl_CostRecon,0,2))"
    wa.Cells(r0 + 2, c).Value = u("hAlloc"): wa.Cells(r0 + 2, c + 1).Formula = "=SUMPRODUCT((INDEX(tbl_CostRecon,0,1)=CurrentMonth)*INDEX(tbl_CostRecon,0,3))"
    wa.Cells(r0 + 3, c).Value = u("hDiff"): wa.Cells(r0 + 3, c + 1).Formula = "=" & wa.Cells(r0 + 1, c + 1).Address(False, False) & "-" & wa.Cells(r0 + 2, c + 1).Address(False, False)
    wa.Cells(r0 + 4, c).Value = u("hCheck"): wa.Cells(r0 + 4, c + 1).Formula = "=SUMPRODUCT((INDEX(tbl_CostRecon,0,1)=CurrentMonth)*INDEX(tbl_CostRecon,0,8))"
    wa.Range(wa.Cells(r0 + 1, c + 1), wa.Cells(r0 + 4, c + 1)).NumberFormat = "#,##0.00"
    wa.Columns(c).ColumnWidth = 30: wa.Columns(c + 1).ColumnWidth = 16
    wa.Range(wa.Cells(r0, c), wa.Cells(r0 + 4, c + 1)).Borders.Color = RGB(203, 213, 225)
End Sub

Private Sub ClearTable(ByVal tb As ListObject)
    If tb.DataBodyRange Is Nothing Then Exit Sub
    If tb.ListRows.Count > 1 Then tb.DataBodyRange.Offset(1, 0).Resize(tb.ListRows.Count - 1, tb.ListColumns.Count).Delete xlShiftUp
    tb.DataBodyRange.ClearContents
End Sub

' Replace rows of one month in a table, keep other months (month text in column 1)
Private Sub ReplaceMonth(ByVal tb As ListObject, ByVal YM As String, ByRef newRows As Collection, ByVal nC As Long)
    Dim old As Variant, keep As Collection, i As Long, j As Long, arr() As Variant, n As Long, rowv As Variant
    Set keep = New Collection
    If Not tb.DataBodyRange Is Nothing Then
        If Len(CStr(tb.DataBodyRange(1, 1).Value)) > 0 Or tb.ListRows.Count > 1 Then
            old = tb.DataBodyRange.Value
            For i = 1 To UBound(old, 1)
                If CStr(old(i, 1)) <> YM And Len(CStr(old(i, 1))) > 0 Then
                    ReDim rowv(1 To nC)
                    For j = 1 To nC: rowv(j) = old(i, j): Next j
                    keep.Add rowv
                End If
            Next i
        End If
    End If
    ClearTable tb
    n = keep.Count + newRows.Count
    If n = 0 Then Exit Sub
    ReDim arr(1 To n, 1 To nC)
    i = 0
    For Each rowv In keep
        i = i + 1
        For j = 1 To nC: arr(i, j) = rowv(j): Next j
    Next rowv
    For Each rowv In newRows
        i = i + 1
        For j = 1 To nC: arr(i, j) = rowv(j - 1): Next j
    Next rowv
    tb.Resize tb.HeaderRowRange.Resize(n + 1, nC)
    tb.ListColumns(1).DataBodyRange.NumberFormat = "@"
    tb.DataBodyRange.Value = arr
End Sub

Public Sub CalcCosts(Optional ByVal YM As String = "")
    Dim PT As ListObject, dT As ListObject, ccT As ListObject, deT As ListObject
    Dim pv As Variant, dv As Variant, i As Long, k As Variant, parts() As String
    Dim p As Object, d As Object, w As Object, WO As Object, r As Object, CCN As Object
    Dim a As Variant, wc As String, cc As String, key As String, share As Double, otMul As Double, unalloc As String
    Dim wk As String, rv As Variant
    If Len(YM) = 0 Then YM = CStr(Setting("CurrentMonth"))
    otMul = Setting("OTMultiplier")
    unalloc = u("codeUnalloc")
    Set PT = lo("tbl_Payroll"): Set dT = lo("tbl_DailyLog"): Set ccT = lo("tbl_CostCenters"): Set deT = lo("tbl_Departments")
    Set p = CreateObject("Scripting.Dictionary"): Set d = CreateObject("Scripting.Dictionary")
    Set w = CreateObject("Scripting.Dictionary"): Set r = CreateObject("Scripting.Dictionary"): Set CCN = CreateObject("Scripting.Dictionary")
    If PT.ListRows.Count > 0 Then
        pv = PT.DataBodyRange.Value
        For i = 1 To UBound(pv, 1)
            If CStr(pv(i, 1)) = YM Then
                p(CStr(pv(i, 2))) = Array(CStr(pv(i, 4)), Val(pv(i, 18)), Val(pv(i, 20)), Val(pv(i, 21)), Val(pv(i, 23)), Val(pv(i, 24)), Val(pv(i, 25)), Val(pv(i, 26)), Val(pv(i, 9)))
            End If
        Next i
    End If
    If p.Count = 0 Then Ask u("msgNoPayroll") & YM: Exit Sub
    wk = u("ar01")
    If dT.ListRows.Count > 0 Then
        dv = dT.DataBodyRange.Value
        For i = 1 To UBound(dv, 1)
            If CStr(dv(i, 3)) = YM And CStr(dv(i, 5)) = wk And Len(CStr(dv(i, 6))) > 0 Then
                wc = CStr(dv(i, 4)): cc = CStr(dv(i, 6)): key = wc & "|" & cc
                If Not d.Exists(key) Then d(key) = Array(0, 0#)
                a = d(key): a(0) = a(0) + 1: a(1) = a(1) + Val(dv(i, 7)): d(key) = a
                w(wc) = w(wc) + 1
            End If
        Next i
    End If
    For i = 1 To ccT.ListRows.Count
        CCN(CStr(ccT.DataBodyRange(i, 1).Value)) = CStr(ccT.DataBodyRange(i, 2).Value)
    Next i
    ' allocate: row array = (days, otH, wages, otCost, adj)
    For Each k In d.Keys
        parts = Split(CStr(k), "|"): wc = parts(0): cc = parts(1)
        If p.Exists(wc) Then
            a = p(wc): share = d(k)(0) / w(wc)
            key = a(0) & "|" & cc
            If Not r.Exists(key) Then r(key) = Array(0, 0#, 0#, 0#, 0#)
            rv = r(key)
            rv(0) = rv(0) + d(k)(0): rv(1) = rv(1) + d(k)(1)
            rv(2) = rv(2) + a(1) * share
            rv(3) = rv(3) + d(k)(1) * a(8) * otMul
            rv(4) = rv(4) + (a(3) - a(4)) * share
            r(key) = rv
        End If
    Next k
    For Each k In p.Keys
        If Not w.Exists(CStr(k)) Then
            a = p(k): key = a(0) & "|" & unalloc
            If Not r.Exists(key) Then r(key) = Array(0, 0#, 0#, 0#, 0#)
            rv = r(key)
            rv(2) = rv(2) + a(1): rv(3) = rv(3) + a(2): rv(4) = rv(4) + (a(3) - a(4))
            r(key) = rv
        End If
    Next k
    ' output rows in department / cost-center order
    Dim rowsA As Collection, rowsJ As Collection, rowsR As Collection, dn As String, cn As String, rw(1 To 10) As Variant, rr As Variant
    Dim ccTot As Object, totAlloc As Double, totPay As Double, totDed As Double, totLoan As Double, totNet As Double, j As Long, tot As Double
    Set rowsA = New Collection: Set rowsJ = New Collection: Set rowsR = New Collection: Set ccTot = CreateObject("Scripting.Dictionary")
    For i = 1 To deT.ListRows.Count
        dn = CStr(deT.DataBodyRange(i, 2).Value)
        For j = 0 To ccT.ListRows.Count
            If j = 0 Then cc = unalloc Else cc = CStr(ccT.DataBodyRange(j, 1).Value)
            key = dn & "|" & cc
            If r.Exists(key) Then
                rv = r(key)
                If cc = unalloc Then cn = u("projUnalloc") Else cn = CCN(cc)
                tot = Round(rv(2), 2) + Round(rv(3), 2) + Round(rv(4), 2)
                rr = Array(YM, dn, cc, cn, rv(0), rv(1), Round(rv(2), 2), Round(rv(3), 2), Round(rv(4), 2), tot)
                rowsA.Add rr
                ccTot(cc) = ccTot(cc) + tot
                totAlloc = totAlloc + tot
            End If
        Next j
    Next i
    For Each k In p.Keys
        a = p(k)
        totPay = totPay + a(1) + a(2) + a(3) - a(4)
        totDed = totDed + a(5): totLoan = totLoan + a(6): totNet = totNet + a(7)
    Next k
    totPay = Round(totPay, 2): totAlloc = Round(totAlloc, 2)
    rowsR.Add Array(YM, totPay, totAlloc, Round(totPay - totAlloc, 2), Round(totDed, 2), Round(totLoan, 2), Round(totNet, 2), Round(totPay - totDed - totLoan - totNet, 2))
    ' journal: Dr labor cost per cost center, Cr payable / deductions / loans / rounding
    Dim dr As Double, cr As Double, diff As Double
    For j = 0 To ccT.ListRows.Count
        If j = 0 Then cc = unalloc Else cc = CStr(ccT.DataBodyRange(j, 1).Value)
        If ccTot.Exists(cc) Then
            rowsJ.Add Array(YM, u("jeLabor") & " - " & IIf(cc = unalloc, u("projUnalloc"), CCN(cc)), cc, Round(ccTot(cc), 2), 0)
            dr = dr + Round(ccTot(cc), 2)
        End If
    Next j
    rowsJ.Add Array(YM, u("jeNetPay"), "", 0, Round(totNet, 2)): cr = cr + Round(totNet, 2)
    If totDed <> 0 Then rowsJ.Add Array(YM, u("jeDed"), "", 0, Round(totDed, 2)): cr = cr + Round(totDed, 2)
    If totLoan <> 0 Then rowsJ.Add Array(YM, u("jeLoan"), "", 0, Round(totLoan, 2)): cr = cr + Round(totLoan, 2)
    diff = Round(dr - cr, 2)
    If diff > 0 Then rowsJ.Add Array(YM, u("jeRound"), "", 0, diff)
    If diff < 0 Then rowsJ.Add Array(YM, u("jeRound"), "", -diff, 0)
    ReplaceMonth lo("tbl_CostAlloc"), YM, rowsA, 10
    ReplaceMonth lo("tbl_CostRecon"), YM, rowsR, 8
    ReplaceMonth lo("tbl_Journal"), YM, rowsJ, 5
    Dim tb As ListObject, tn As Variant
    For Each tn In Array("tbl_CostAlloc", "tbl_Journal", "tbl_CostRecon")
        Set tb = lo(CStr(tn))
        If Not tb.DataBodyRange Is Nothing Then
            Select Case tb.Name
                Case "tbl_CostAlloc": tb.ListColumns(7).DataBodyRange.Resize(, 4).NumberFormat = "#,##0.00"
                Case "tbl_Journal": tb.ListColumns(4).DataBodyRange.Resize(, 2).NumberFormat = "#,##0.00"
                Case "tbl_CostRecon": tb.ListColumns(2).DataBodyRange.Resize(, 7).NumberFormat = "#,##0.00"
            End Select
        End If
    Next tn
    Audit "tbl_CostAlloc", "Calc", YM, rowsA.Count & " rows, cost " & Format$(totAlloc, "#,##0.00")
    Ask u("msgCostDone") & YM & "  (" & Format$(totAlloc, "#,##0.00") & ")"
End Sub

Public Sub Nav_Cost()
    On Error GoTo fail
    BeginEdit
    CalcCosts
    EndEdit
    ThisWorkbook.Worksheets(u("shAccr")).Activate
    Exit Sub
fail:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    EndEdit
    Ask "Error " & Err.Number & ": " & Err.Description
End Sub

Public Sub Nav_Accr()
    ThisWorkbook.Worksheets(u("shAccr")).Activate
End Sub

Public Sub Nav_JE()
    ThisWorkbook.Worksheets(u("shJE")).Activate
End Sub

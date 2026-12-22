Attribute VB_Name = "modPay"
Option Explicit
' Payment outputs from the payroll register: bank transfer file, Vodafone wallet file, cash sheet with notes per worker.
Private mP As Object
Private Const DEN As String = "500,200,100,50,20,10,5,1"

' Cash notes as live formulas (greedy split, largest note first): each note column = INT((whole pounds - notes already taken) / note).
' Columns: 1 month, 2 code, 3 name, 4 amount, 5..12 notes (header = note value), 13 fraction (piasters, not paid in notes).
Public Sub ApplyCashFormulas()
    Dim tb As ListObject, c As Long, hr As Long, f As String
    Set tb = lo("tbl_PayCash")
    If tb.DataBodyRange Is Nothing Then Exit Sub
    hr = tb.HeaderRowRange.Row
    For c = 5 To 12
        If c = 5 Then
            f = "=INT(INT(RC4)/VALUE(R" & hr & "C))"
        Else
            f = "=INT((INT(RC4)-SUMPRODUCT(RC5:RC[-1]*VALUE(R" & hr & "C5:R" & hr & "C[-1])))/VALUE(R" & hr & "C))"
        End If
        tb.ListColumns(c).DataBodyRange.FormulaR1C1 = f
        tb.ListColumns(c).DataBodyRange.NumberFormat = "0"
    Next c
    tb.ListColumns(13).DataBodyRange.FormulaR1C1 = "=ROUND(RC4-INT(RC4),2)"
    tb.ListColumns(13).DataBodyRange.NumberFormat = "0.00"
End Sub

Private Function u(ByVal key As String) As String
    Dim tb As ListObject, v As Variant, i As Long
    If mP Is Nothing Then
        Set mP = CreateObject("Scripting.Dictionary")
        Set tb = lo("tbl_UI")
        v = tb.DataBodyRange.Value
        For i = 1 To UBound(v, 1)
            mP(CStr(v(i, 1))) = CStr(v(i, 2))
        Next i
    End If
    If mP.Exists(key) Then u = mP(key) Else u = key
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

Private Function MakeSheet(ByVal nm As String, ByVal title As String, ByVal tblName As String, ByVal hdrs As Variant, ByVal tabClr As Long) As Worksheet
    Dim ws As Worksheet, n As Long, i As Long, lo2 As ListObject
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nm
    End If
    ws.DisplayRightToLeft = True
    ws.Tab.Color = tabClr
    ws.Cells.Font.Name = "Segoe UI"
    ws.Range("A1").Value = title: ws.Range("A1").Font.Size = 16: ws.Range("A1").Font.Bold = True
    If lo(tblName) Is Nothing Then
        n = UBound(hdrs) + 1
        For i = 0 To n - 1
            ws.Cells(3, i + 1).Value = hdrs(i)
            ws.Columns(i + 1).ColumnWidth = 15
        Next i
        Set lo2 = ws.ListObjects.Add(xlSrcRange, ws.Range(ws.Cells(3, 1), ws.Cells(4, n)), , xlYes)
        lo2.Name = tblName
        lo2.TableStyle = "TableStyleMedium2"
    End If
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
    Set MakeSheet = ws
End Function

Public Sub SetupPay()
    On Error GoTo fail
    Dim shp As Shape, items As Variant, i As Long, x As Single, y As Single, d As Variant, hc() As Variant, k As Long, w As Worksheet
    BeginEdit
    LoadUIFile "ui_pay.txt"
    Set mP = Nothing
    MakeSheet u("shPaySum"), u("tPaySum"), "tbl_PaySum", Array(u("hMonth"), u("hItem"), u("hCount"), u("hAmount")), RGB(15, 118, 110)
    MakeSheet u("shBank"), u("tBank"), "tbl_PayBank", Array(u("hMonth"), u("hCodeW"), u("hName"), u("hNameEn"), u("hIdNo"), u("hAcctNo"), u("hAmount"), u("hNote")), RGB(31, 58, 95)
    MakeSheet u("shWallet"), u("tWallet"), "tbl_PayWallet", Array(u("hMonth"), u("hCodeW"), u("hName"), u("hWalletNo"), u("hAmount"), u("hNote")), RGB(185, 28, 28)
    ReDim hc(0 To 12)
    hc(0) = u("hMonth"): hc(1) = u("hCodeW"): hc(2) = u("hName"): hc(3) = u("hAmount")
    k = 4
    For Each d In Split(DEN, ",")
        hc(k) = CStr(d): k = k + 1
    Next d
    hc(12) = u("hFrac")
    Set w = MakeSheet(u("shCash"), u("tCash"), "tbl_PayCash", hc, RGB(180, 83, 9))
    items = Array(Array("navPay", "Nav_Pay"), Array("navPayExport", "Nav_PayExport"))
    For i = 0 To 1
        For Each shp In shHome.Shapes
            If shp.Name = items(i)(0) Then shp.Delete: Exit For
        Next shp
        x = shHome.Range("B6").Left + 2 * 215
        y = shHome.Range("B6").Top + 30 + (3 + i) * 52
        Set shp = shHome.Shapes.AddShape(msoShapeRoundedRectangle, x, y, 200, 42)
        shp.Name = items(i)(0)
        shp.Fill.ForeColor.RGB = RGB(180, 83, 9): shp.Line.Visible = msoFalse
        shp.Adjustments(1) = 0.18
        With shp.TextFrame2
            .TextRange.text = u(items(i)(0))
            .TextRange.Font.Size = 12: .TextRange.Font.Bold = msoTrue: .TextRange.Font.Name = "Segoe UI"
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter: .VerticalAnchor = msoAnchorMiddle
        End With
        shp.OnAction = items(i)(1)
    Next i
    EndEdit
    shHome.Activate
    Ask u("msgPaySetup")
    Exit Sub
fail:
    EndEdit
    Ask "Error " & Err.Number & ": " & Err.Description
End Sub

Private Sub ClearTable(ByVal tb As ListObject)
    If tb.DataBodyRange Is Nothing Then Exit Sub
    If tb.ListRows.Count > 1 Then tb.DataBodyRange.Offset(1, 0).Resize(tb.ListRows.Count - 1, tb.ListColumns.Count).Delete xlShiftUp
    tb.DataBodyRange.ClearContents
End Sub

Private Sub ReplaceMonth(ByVal tb As ListObject, ByVal YM As String, ByRef newRows As Collection, ByVal nC As Long)
    Dim old As Variant, keep As Collection, i As Long, j As Long, arr() As Variant, n As Long, rowv As Variant
    Set keep = New Collection
    If Not tb.DataBodyRange Is Nothing Then
        old = tb.DataBodyRange.Value
        For i = 1 To UBound(old, 1)
            If CStr(old(i, 1)) <> YM And Len(CStr(old(i, 1))) > 0 Then
                ReDim rowv(1 To nC)
                For j = 1 To nC: rowv(j) = old(i, j): Next j
                keep.Add rowv
            End If
        Next i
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

Public Sub CalcPay(Optional ByVal YM As String = "")
    Dim pv As Variant, wv As Variant, i As Long, w As Object, wc As String, m As String, net As Double
    Dim rb As Collection, rw As Collection, rc As Collection, rs As Collection, a As Variant
    Dim nB As Long, nW As Long, nC As Long, nX As Long, sB As Double, sW As Double, sc As Double, sX As Double, totNet As Double
    Dim notes() As Long, dens As Variant, k As Long, amt As Long, cnt As Long, fr As Double, rowC(0 To 12) As Variant, note As String, d As Variant
    If Len(YM) = 0 Then YM = CStr(Setting("CurrentMonth"))
    If lo("tbl_Payroll").ListRows.Count = 0 Then Ask u("msgNoPayroll") & YM: Exit Sub
    pv = lo("tbl_Payroll").DataBodyRange.Value
    wv = lo("tbl_Workers").DataBodyRange.Value
    Set w = CreateObject("Scripting.Dictionary")
    For i = 1 To UBound(wv, 1)
        w(CStr(wv(i, 1))) = Array(CStr(wv(i, 3)), CStr(wv(i, 4)), CStr(wv(i, 16)))
    Next i
    Set rb = New Collection: Set rw = New Collection: Set rc = New Collection: Set rs = New Collection
    dens = Split(DEN, ",")
    ReDim notes(0 To UBound(dens))
    For i = 1 To UBound(pv, 1)
        If CStr(pv(i, 1)) = YM Then
            wc = CStr(pv(i, 2)): m = CStr(pv(i, 6)): net = Round(Val(pv(i, 26)), 2)
            totNet = totNet + net
            If w.Exists(wc) Then a = w(wc) Else a = Array("", "", "")
            If net <= 0 Then
                nX = nX + 1: sX = sX + net
            ElseIf m = u("pmBank") Then
                note = "": If Len(Trim$(a(2))) = 0 Then note = u("noteNoAcct")
                rb.Add Array(YM, wc, CStr(pv(i, 3)), a(0), a(1), a(2), net, note)
                nB = nB + 1: sB = sB + net
            ElseIf m = u("pmWallet") Then
                note = "": If Len(Trim$(a(2))) = 0 Then note = u("noteNoWallet")
                rw.Add Array(YM, wc, CStr(pv(i, 3)), a(2), net, note)
                nW = nW + 1: sW = sW + net
            Else
                amt = Int(net): fr = Round(net - amt, 2)
                rowC(0) = YM: rowC(1) = wc: rowC(2) = CStr(pv(i, 3)): rowC(3) = net
                Dim leftAmt As Long: leftAmt = amt
                For k = 0 To UBound(dens)
                    cnt = leftAmt \ CLng(dens(k)): leftAmt = leftAmt - cnt * CLng(dens(k))
                    rowC(4 + k) = cnt: notes(k) = notes(k) + cnt
                Next k
                rowC(12) = fr
                rc.Add Array(rowC(0), rowC(1), rowC(2), rowC(3), rowC(4), rowC(5), rowC(6), rowC(7), rowC(8), rowC(9), rowC(10), rowC(11), rowC(12))
                nC = nC + 1: sc = sc + net
            End If
        End If
    Next i
    If totNet = 0 And nB + nW + nC + nX = 0 Then Ask u("msgNoPayroll") & YM: Exit Sub
    rs.Add Array(YM, u("pmBank"), nB, Round(sB, 2))
    rs.Add Array(YM, u("pmWallet"), nW, Round(sW, 2))
    rs.Add Array(YM, u("pmCash"), nC, Round(sc, 2))
    rs.Add Array(YM, u("itemNonPos"), nX, Round(sX, 2))
    rs.Add Array(YM, u("itemTotal"), nB + nW + nC + nX, Round(sB + sW + sc + sX, 2))
    rs.Add Array(YM, u("itemPayNet"), "", Round(totNet, 2))
    rs.Add Array(YM, u("itemDiff"), "", Round(totNet - (sB + sW + sc + sX), 2))
    For k = 0 To UBound(dens)
        rs.Add Array(YM, u("itemNotes") & " " & dens(k), notes(k), notes(k) * CLng(dens(k)))
    Next k
    ReplaceMonth lo("tbl_PayBank"), YM, rb, 8
    ReplaceMonth lo("tbl_PayWallet"), YM, rw, 6
    ReplaceMonth lo("tbl_PayCash"), YM, rc, 13
    ReplaceMonth lo("tbl_PaySum"), YM, rs, 4
    Dim tn As Variant, tb As ListObject
    For Each tn In Array("tbl_PayBank", "tbl_PayWallet", "tbl_PayCash", "tbl_PaySum")
        Set tb = lo(CStr(tn))
        If Not tb.DataBodyRange Is Nothing Then
            Select Case CStr(tn)
                Case "tbl_PayBank": tb.ListColumns(7).DataBodyRange.NumberFormat = "#,##0.00": tb.ListColumns(6).DataBodyRange.NumberFormat = "@"
                Case "tbl_PayWallet": tb.ListColumns(5).DataBodyRange.NumberFormat = "#,##0.00"
                Case "tbl_PayCash": tb.ListColumns(4).DataBodyRange.NumberFormat = "#,##0.00": tb.ListColumns(13).DataBodyRange.NumberFormat = "0.00": ApplyCashFormulas
                Case "tbl_PaySum": tb.ListColumns(4).DataBodyRange.NumberFormat = "#,##0.00"
            End Select
        End If
    Next tn
    Audit "tbl_PaySum", "Calc", YM, "bank " & nB & ", wallet " & nW & ", cash " & nC
    Ask u("msgPayDone") & YM & "  (" & nB & " / " & nW & " / " & nC & ")"
End Sub

Private Function Num(ByVal x As Double) As String
    Num = Replace(Format$(x, "0.00"), Application.International(xlDecimalSeparator), ".")
End Function

Private Sub WriteCsv(ByVal path As String, ByVal txt As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText txt
    st.SaveToFile path, 2
    st.Close
End Sub

Public Sub ExportPay(Optional ByVal forMonth As String = "")
    Dim YM As String, dirp As String, v As Variant, i As Long, s As String, n As Long
    YM = forMonth: If Len(YM) = 0 Then YM = CStr(Setting("CurrentMonth"))
    dirp = ThisWorkbook.path & "\Exports"
    If Len(Dir(dirp, vbDirectory)) = 0 Then MkDir dirp
    Dim tb As ListObject
    Set tb = lo("tbl_PayBank")
    s = "EmployeeCode,Name,NationalID,Account,Amount,Month" & vbCrLf
    If Not tb.DataBodyRange Is Nothing Then
        v = tb.DataBodyRange.Value
        For i = 1 To UBound(v, 1)
            If CStr(v(i, 1)) = YM Then
                s = s & v(i, 2) & "," & Replace(CStr(v(i, 4)), ",", " ") & "," & v(i, 5) & "," & v(i, 6) & "," & Num(CDbl(v(i, 7))) & "," & YM & vbCrLf: n = n + 1
            End If
        Next i
    End If
    WriteCsv dirp & "\bank_" & YM & ".csv", s
    Set tb = lo("tbl_PayWallet")
    s = "EmployeeCode,Name,Wallet,Amount,Month" & vbCrLf
    If Not tb.DataBodyRange Is Nothing Then
        v = tb.DataBodyRange.Value
        For i = 1 To UBound(v, 1)
            If CStr(v(i, 1)) = YM Then
                s = s & v(i, 2) & "," & Replace(CStr(v(i, 3)), ",", " ") & "," & v(i, 4) & "," & Num(CDbl(v(i, 5))) & "," & YM & vbCrLf: n = n + 1
            End If
        Next i
    End If
    WriteCsv dirp & "\vodafone_" & YM & ".csv", s
    Set tb = lo("tbl_PayCash")
    s = "EmployeeCode,Name,Amount,500,200,100,50,20,10,5,1,Fraction" & vbCrLf
    If Not tb.DataBodyRange Is Nothing Then
        v = tb.DataBodyRange.Value
        For i = 1 To UBound(v, 1)
            If CStr(v(i, 1)) = YM Then
                s = s & v(i, 2) & "," & Replace(CStr(v(i, 3)), ",", " ") & "," & Num(CDbl(v(i, 4))) & "," & v(i, 5) & "," & v(i, 6) & "," & v(i, 7) & "," & v(i, 8) & "," & v(i, 9) & "," & v(i, 10) & "," & v(i, 11) & "," & v(i, 12) & "," & Num(CDbl(v(i, 13))) & vbCrLf: n = n + 1
            End If
        Next i
    End If
    WriteCsv dirp & "\cash_" & YM & ".csv", s
    Ask u("msgExported") & dirp
End Sub

Public Sub Nav_Pay()
    On Error GoTo fail
    BeginEdit
    CalcPay
    EndEdit
    ThisWorkbook.Worksheets(u("shPaySum")).Activate
    Exit Sub
fail:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    EndEdit
    Ask "Error " & Err.Number & ": " & Err.Description
End Sub

Public Sub Nav_PayExport()
    On Error GoTo fail
    ExportPay
    Exit Sub
fail:
    Ask "Error " & Err.Number & ": " & Err.Description
End Sub


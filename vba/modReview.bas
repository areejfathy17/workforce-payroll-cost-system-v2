Attribute VB_Name = "modReview"
Option Explicit
' Payroll review page for the accountant (gold theme, right to left). Reads tables only; month = SelMonth (month buttons).
' Built by BuildAllDash. Arabic captions come from ui-text\ui_gold.txt.

Private Function PaySum(ByVal c As Long, Optional ByVal extra As String = "") As String
    PaySum = "SUMPRODUCT((INDEX(tbl_Payroll,0,1)=SelMonth)" & extra & "*INDEX(tbl_Payroll,0," & c & "))"
End Function

Private Function TS(ByVal tb As String, ByVal c As Long) As String
    TS = "SUMPRODUCT(--(INDEX(" & tb & ",0,1)=SelMonth),INDEX(" & tb & ",0," & c & "))"
End Function

Private Function TC(ByVal tb As String) As String
    TC = "SUMPRODUCT(--(INDEX(" & tb & ",0,1)=SelMonth))"
End Function

Private Function Q(ByVal s As String) As String
    Q = """" & s & """"
End Function

Private Sub Card(ByVal ws As Worksheet, ByVal addr As String, ByVal lbl As String, ByVal f As String, ByVal subF As String, ByVal clr As Long)
    Dim r As Range, i As Long
    Set r = ws.Range(addr)
    r.Interior.Color = RGB(52, 52, 52)
    r.Rows(1).Borders(xlEdgeTop).Color = clr: r.Rows(1).Borders(xlEdgeTop).Weight = xlThick
    r.Borders(xlEdgeLeft).Color = RGB(30, 30, 30): r.Borders(xlEdgeLeft).Weight = xlThick
    r.Borders(xlEdgeRight).Color = RGB(30, 30, 30): r.Borders(xlEdgeRight).Weight = xlThick
    For i = 1 To 3
        If r.Columns.Count > 1 Then r.Rows(i).Merge
        r.Rows(i).HorizontalAlignment = xlCenter: r.Rows(i).VerticalAlignment = xlCenter
    Next i
    With r.Cells(1, 1): .Value = lbl: .Font.Size = 11: .Font.Color = RGB(160, 160, 160): End With
    With r.Cells(2, 1): .Formula = f: .NumberFormat = "#,##0": .Font.Size = 20: .Font.Bold = True: End With
    With r.Cells(3, 1): .Formula = subF: .Font.Size = 9: .Font.Color = clr: .ReadingOrder = xlRTL: End With
End Sub

Private Sub Head(ByVal ws As Worksheet, ByVal addr As String, ByVal ttl As String, ByVal cols As Variant)
    Dim r As Range, i As Long
    Set r = ws.Range(addr)
    With r.Rows(1)
        .Font.Size = 13: .Font.Bold = True: .Font.Color = RGB(230, 176, 60)
        .Borders(xlEdgeBottom).Color = RGB(166, 106, 24): .Borders(xlEdgeBottom).Weight = xlMedium
    End With
    r.Cells(1, 1).Value = ttl
    For i = 0 To UBound(cols)
        With r.Cells(2, i + 1)
            .Value = cols(i): .Font.Size = 9: .Font.Color = RGB(160, 160, 160): .Interior.Color = RGB(52, 52, 52)
            If i > 0 Then .HorizontalAlignment = xlCenter
        End With
    Next i
End Sub

Private Sub Check(ByVal ws As Worksheet, ByVal r As Long, ByVal lbl As String, ByVal a As String, ByVal b As String, ByVal tol As String, ByVal fmt As String)
    ws.Cells(r, 3).Value = lbl
    ws.Cells(r, 4).Formula = "=" & a: ws.Cells(r, 5).Formula = "=" & b
    ws.Cells(r, 6).Formula = "=ROUND(D" & r & "-E" & r & ",2)"
    ws.Range(ws.Cells(r, 4), ws.Cells(r, 6)).NumberFormat = fmt
    ' no register for the month: a dash, never a green tick
    ws.Cells(r, 7).Formula = "=IF(" & TC("tbl_Payroll") & "=0," & Q("-") & ",IFERROR(IF(ABS(F" & r & ")<=" & tol & ",UNICHAR(10003),UNICHAR(10007)),UNICHAR(10007)))"
End Sub

Public Sub BuildPayReview()
    Dim ws As Worksheet, sh As Shape, i As Long, r As Long, dn As Variant, cM As String, s As String, none As String, nm As String
    Dim stp As String
    On Error GoTo fail
    stp = "sheet"
    DelDash "review"
    Set ws = ThisWorkbook.Worksheets.Add(After:=DashSheet("ops"))
    ws.Name = DashTabName("review"): MarkDash ws, "review"
    ws.DisplayRightToLeft = True
    ws.Cells.Interior.Color = RGB(30, 30, 30): ws.Cells.Font.Name = "Segoe UI": ws.Cells.Font.Color = RGB(235, 235, 235): ws.Cells.Font.Size = 10
    ws.Columns("A:B").ColumnWidth = 1.5: ws.Columns("C").ColumnWidth = 40: ws.Columns("D:G").ColumnWidth = 14
    ws.Columns("H").ColumnWidth = 2.5: ws.Columns("I").ColumnWidth = 28: ws.Columns("J:M").ColumnWidth = 14: ws.Columns("N").ColumnWidth = 3
    ws.Rows(1).RowHeight = 12: ws.Rows(2).RowHeight = 34: ws.Rows(4).RowHeight = 10
    ws.Rows(5).RowHeight = 20: ws.Rows(6).RowHeight = 34: ws.Rows(7).RowHeight = 18
    For i = 9 To 46: ws.Rows(i).RowHeight = 18: Next i
    With ws.Range("C2:M2")
        .Merge: .Formula = "=""" & GT("rvTitle") & " ""&UNICHAR(8206)&SelMonth": .Font.Size = 22: .Font.Bold = True: .Font.Color = RGB(230, 176, 60)
        .HorizontalAlignment = xlCenter: .ReadingOrder = xlRTL
    End With
    ws.Range("C9:G45").Interior.Color = RGB(43, 43, 43): ws.Range("I9:M45").Interior.Color = RGB(43, 43, 43)
    none = Q(GT("alNone"))
    cM = """[tM_Cal].[MonthKey].&[""&SelMonth&""]"""

    stp = "cards"
    Card ws, "C5:C7", GT("rvNet"), "=" & PaySum(26), "=" & TC("tbl_Payroll") & "&"" " & GT("rvWorkers") & """", RGB(230, 176, 60)
    Card ws, "D5:E7", UI("pmBank"), "=" & TS("tbl_PayBank", 7), "=" & TC("tbl_PayBank") & "&"" " & GT("rvWorkers") & """", RGB(210, 210, 210)
    Card ws, "F5:G7", UI("pmWallet"), "=" & TS("tbl_PayWallet", 5), "=" & TC("tbl_PayWallet") & "&"" " & GT("rvWorkers") & """", RGB(166, 106, 24)
    Card ws, "I5:I7", UI("pmCash"), "=" & TS("tbl_PayCash", 4), "=" & TC("tbl_PayCash") & "&"" " & GT("rvWorkers") & """", RGB(255, 248, 225)
    Card ws, "J5:K7", GT("rvChecks"), "=COUNTIF(G11:G19,UNICHAR(10003))&"" / ""&ROWS(G11:G19)", "=IF(COUNTIF(G11:G19,UNICHAR(10003))=ROWS(G11:G19)," & Q(GT("rvAllOk")) & "," & Q(GT("rvHasDiff")) & ")", RGB(210, 210, 210)
    s = "SUMPRODUCT((INDEX(tbl_MonthClose,0,1)=SelMonth)*(INDEX(tbl_MonthClose,0,2)=" & Q(UI("stClosed")) & "))"
    Card ws, "L5:M7", GT("rvStatus"), "=IF(" & s & ">0," & Q(GT("rvClosed")) & ",IF(" & TC("tbl_Payroll") & ">0," & Q(GT("rvOpen")) & "," & Q(GT("rvNoReg")) & "))", "=IF(" & s & ">0," & Q(GT("rvClosedSub")) & "," & Q(GT("rvOpenSub")) & ")", RGB(230, 176, 60)

    stp = "checks"
    Head ws, "C9:G10", GT("rvChecksT"), Array(GT("rvCheck"), GT("rvA"), GT("rvB"), GT("rvDiff"), GT("rvResult"))
    s = TS("tbl_PayBank", 7) & "+" & TS("tbl_PayWallet", 5) & "+" & TS("tbl_PayCash", 4)
    Check ws, 11, GT("ck1"), PaySum(26, "*(INDEX(tbl_Payroll,0,26)>0)"), s, "0.01", "#,##0.00"
    Check ws, 12, GT("ck2"), PaySum(26), PaySum(18) & "+" & PaySum(20) & "+" & PaySum(21) & "-" & PaySum(23) & "-" & PaySum(24) & "-" & PaySum(25), "0.01", "#,##0.00"
    Check ws, 13, GT("ck3"), PaySum(26), "CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[Net Pay]""," & cM & ")", "0.01", "#,##0.00"
    Check ws, 14, GT("ck4"), TS("tbl_CostAlloc", 10), "CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[Project Cost]""," & cM & ")", "0.01", "#,##0.00"
    Check ws, 15, GT("ck5"), PaySum(18) & "+" & PaySum(20) & "+" & PaySum(21) & "-" & PaySum(23), TS("tbl_CostAlloc", 10), "1", "#,##0.00"
    Check ws, 16, GT("ck6"), TS("tbl_Journal", 4), TS("tbl_Journal", 5), "0.01", "#,##0.00"
    Check ws, 17, GT("ck7"), TC("tbl_Payroll"), TC("tbl_PayBank") & "+" & TC("tbl_PayWallet") & "+" & TC("tbl_PayCash") & "+SUMPRODUCT((INDEX(tbl_Payroll,0,1)=SelMonth)*(INDEX(tbl_Payroll,0,26)<=0))", "0", "#,##0"
    Check ws, 18, GT("ck8"), TS("tbl_PayCash", 4), "K29", "0.01", "#,##0.00"
    Check ws, 19, GT("ck9"), "0", "SUMPRODUCT((INDEX(tbl_PayBank,0,1)=SelMonth)*(LEN(TRIM(INDEX(tbl_PayBank,0,6)))=0))+SUMPRODUCT((INDEX(tbl_PayWallet,0,1)=SelMonth)*(LEN(TRIM(INDEX(tbl_PayWallet,0,4)))=0))", "0", "#,##0"
    ws.Range("G11:G19").Font.Size = 13: ws.Range("G11:G19").Font.Bold = True
    With ws.Range("G11:G19").FormatConditions
        With .Add(Type:=xlExpression, Formula1:="=G11=UNICHAR(10003)"): .Font.Color = RGB(129, 199, 132): .Interior.Color = RGB(33, 56, 36): End With
        With .Add(Type:=xlExpression, Formula1:="=G11=UNICHAR(10007)"): .Font.Color = RGB(239, 128, 128): .Interior.Color = RGB(74, 33, 33): End With
    End With
    For Each dn In Array("J6", "J7")
        With ws.Range(dn).FormatConditions
            With .Add(Type:=xlExpression, Formula1:="=COUNTIF($G$11:$G$19,UNICHAR(10003))=ROWS($G$11:$G$19)"): .Font.Color = RGB(129, 199, 132): End With
            With .Add(Type:=xlExpression, Formula1:="=COUNTIF($G$11:$G$19,UNICHAR(10007))>0"): .Font.Color = RGB(239, 128, 128): End With
        End With
    Next dn

    stp = "deductions"
    Head ws, "C21:G22", GT("rvDedT"), Array(GT("rvWorker"), GT("rvLoan"), GT("rvDed"), GT("rvPen"), GT("rvTotal"))
    ws.Range("C23").Value = GT("rvTotal")
    ws.Range("D23").Formula = "=" & PaySum(25): ws.Range("E23").Formula = "=" & PaySum(24): ws.Range("F23").Formula = "=" & PaySum(23): ws.Range("G23").Formula = "=SUM(D23:F23)"
    ws.Range("C23:G23").Font.Bold = True: ws.Range("C23:G23").Font.Color = RGB(230, 176, 60)
    ws.Range("C24").Formula2 = "=LET(t,tbl_Payroll,s,INDEX(t,0,25)+INDEX(t,0,24)+INDEX(t,0,23),x,FILTER(HSTACK(INDEX(t,0,3),INDEX(t,0,25),INDEX(t,0,24),INDEX(t,0,23),s),(INDEX(t,0,1)=SelMonth)*(s>0)," & none & "),IF(COLUMNS(x)=1,x,TAKE(SORTBY(x,INDEX(x,0,5),-1),21)))"
    ws.Range("D23:G44").NumberFormat = "#,##0.00;-#,##0.00;-": ws.Range("D23:G44").HorizontalAlignment = xlCenter
    ws.Range("C45").Formula = "=IF(SUMPRODUCT((INDEX(tbl_Payroll,0,1)=SelMonth)*((INDEX(tbl_Payroll,0,23)+INDEX(tbl_Payroll,0,24)+INDEX(tbl_Payroll,0,25))>0))>21," & Q(GT("rvMore")) & ","""")"

    stp = "split"
    Head ws, "I9:M10", GT("rvSplitT"), Array(GT("rvMethod"), GT("rvCount"), GT("rvAmount"), GT("rvShare"), "")
    ws.Range("I11").Value = UI("pmBank"): ws.Range("J11").Formula = "=" & TC("tbl_PayBank"): ws.Range("K11").Formula = "=" & TS("tbl_PayBank", 7)
    ws.Range("I12").Value = UI("pmWallet"): ws.Range("J12").Formula = "=" & TC("tbl_PayWallet"): ws.Range("K12").Formula = "=" & TS("tbl_PayWallet", 5)
    ws.Range("I13").Value = UI("pmCash"): ws.Range("J13").Formula = "=" & TC("tbl_PayCash"): ws.Range("K13").Formula = "=" & TS("tbl_PayCash", 4)
    ws.Range("I14").Value = GT("alNetNeg"): ws.Range("J14").Formula = "=SUMPRODUCT((INDEX(tbl_Payroll,0,1)=SelMonth)*(INDEX(tbl_Payroll,0,26)<=0))": ws.Range("K14").Formula = "=" & PaySum(26, "*(INDEX(tbl_Payroll,0,26)<=0)")
    ws.Range("I15").Value = GT("rvTotal"): ws.Range("J15").Formula = "=SUM(J11:J14)": ws.Range("K15").Formula = "=SUM(K11:K14)"
    For r = 11 To 13
        ws.Cells(r, 12).Formula = "=IFERROR(K" & r & "/$K$15,0)": ws.Cells(r, 13).Formula = "=L" & r
    Next r
    ws.Range("L11:L13").NumberFormat = "0.0%"
    With ws.Range("M11:M13").FormatConditions.AddDatabar
        .ShowValue = False: .BarFillType = xlDataBarFillSolid: .BarColor.Color = RGB(230, 176, 60)
        .MinPoint.Modify newtype:=xlConditionValueNumber, newvalue:=0: .MaxPoint.Modify newtype:=xlConditionValueNumber, newvalue:=1
    End With
    ws.Range("I15:M15").Font.Bold = True: ws.Range("I15:M15").Font.Color = RGB(230, 176, 60)

    stp = "cash"
    Head ws, "I18:M19", GT("rvCashT"), Array(GT("rvNote"), GT("rvNotes"), GT("rvAmount"), "", "")
    r = 20: i = 5
    For Each dn In Array(500, 200, 100, 50, 20, 10, 5, 1)
        ws.Cells(r, 9).Value = dn: ws.Cells(r, 9).NumberFormat = "0": ws.Cells(r, 9).HorizontalAlignment = xlRight
        ws.Cells(r, 10).Formula = "=" & TS("tbl_PayCash", i): ws.Cells(r, 11).Formula = "=I" & r & "*J" & r
        r = r + 1: i = i + 1
    Next dn
    ws.Range("I28").Value = GT("rvFrac"): ws.Range("K28").Formula = "=" & TS("tbl_PayCash", 13)
    ws.Range("I29").Value = GT("rvTotal"): ws.Range("J29").Formula = "=SUM(J20:J27)": ws.Range("K29").Formula = "=SUM(K20:K28)"
    ws.Range("I29:M29").Font.Bold = True: ws.Range("I29:M29").Font.Color = RGB(230, 176, 60)

    stp = "nonpositive"
    Head ws, "I31:M32", GT("alNetNeg"), Array(GT("rvWorker"), GT("rvNet"), "", "", "")
    ws.Range("M31").Formula = "=J14": ws.Range("M31").HorizontalAlignment = xlCenter
    ws.Range("I33").Formula2 = "=LET(t,tbl_Payroll,x,FILTER(HSTACK(INDEX(t,0,3),INDEX(t,0,26)),(INDEX(t,0,1)=SelMonth)*(INDEX(t,0,26)<=0)," & none & "),IF(COLUMNS(x)=1,x,TAKE(SORTBY(x,INDEX(x,0,2),1),4)))"

    stp = "months"
    Head ws, "I38:M39", GT("rvMonthsT"), Array(GT("gdMonth"), GT("rvWorkersH"), GT("rvNet"), GT("gdProjCost"), GT("rvStatus"))
    For r = 40 To 45
        ws.Cells(r, 9).Formula2 = "=IFERROR(INDEX(SORT(UNIQUE(FILTER(INDEX(tbl_Payroll,0,1),LEN(INDEX(tbl_Payroll,0,1))=7)),,-1)," & (r - 39) & "),"""")"
        ws.Cells(r, 10).Formula = "=IF($I" & r & "="""","""",SUMPRODUCT(--(INDEX(tbl_Payroll,0,1)=$I" & r & ")))"
        ws.Cells(r, 11).Formula = "=IF($I" & r & "="""","""",SUMPRODUCT((INDEX(tbl_Payroll,0,1)=$I" & r & ")*INDEX(tbl_Payroll,0,26)))"
        ws.Cells(r, 12).Formula = "=IF($I" & r & "="""","""",SUMPRODUCT((INDEX(tbl_CostAlloc,0,1)=$I" & r & ")*INDEX(tbl_CostAlloc,0,10)))"
        ws.Cells(r, 13).Formula = "=IF($I" & r & "="""","""",IF(SUMPRODUCT((INDEX(tbl_MonthClose,0,1)=$I" & r & ")*(INDEX(tbl_MonthClose,0,2)=" & Q(UI("stClosed")) & "))>0," & Q(GT("rvClosed")) & "," & Q(GT("rvOpen")) & "))"
    Next r
    With ws.Range("I40:M45").FormatConditions.Add(Type:=xlExpression, Formula1:="=AND($I40<>"""",$I40=SelMonth)"): .Font.Color = RGB(230, 176, 60): .Font.Bold = True: End With

    ws.Range("J11:J45").HorizontalAlignment = xlCenter: ws.Range("K11:M45").HorizontalAlignment = xlCenter
    ws.Range("D11:G19").HorizontalAlignment = xlCenter
    ws.Range("J11:J15,J20:J29,J40:J45").NumberFormat = "#,##0"
    ws.Range("K11:K15,K20:K29,K40:L45").NumberFormat = "#,##0.00": ws.Range("J33:J36").NumberFormat = "#,##0.00"
    ws.Range("C9:C45,I9:I45").ReadingOrder = xlRTL: ws.Range("C9:C45,I9:I45").HorizontalAlignment = xlRight
    ws.Range("C9:C45,I9:I45").IndentLevel = 1

    stp = "buttons"
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("A1:N1").Width - 100, 6, 90, 24)
    sh.Name = "btnHome": sh.Fill.ForeColor.RGB = RGB(230, 176, 60): sh.Line.Visible = msoFalse
    With sh.TextFrame2
        .TextRange.text = GT("gdBtnHome"): .TextRange.Font.Size = 10: .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = RGB(30, 30, 30): .TextRange.ParagraphFormat.Alignment = msoAlignCenter: .VerticalAnchor = msoAnchorMiddle
    End With
    sh.OnAction = "Nav_Home": sh.Placement = xlFreeFloating
    BuildMonthButtons ws
    ws.Tab.Color = RGB(230, 176, 60)
    ws.Activate: FitDash ws
    SayDash GT("rvDone")
    Exit Sub
fail:
    SayDash "BuildPayReview [" & stp & "] error " & Err.Number & ": " & Err.Description
End Sub


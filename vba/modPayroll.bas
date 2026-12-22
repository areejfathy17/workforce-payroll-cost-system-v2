Attribute VB_Name = "modPayroll"
Option Explicit
' Monthly payroll register built from the daily log, adjustments and loans.
' Rules: month = 30 days; daily = total salary / 30; hourly = basic / 30 / 8;
' paid days = 30 - unpaid days (absence, annual leave, after resignation, days with no entry);
' Friday, Eid, sick leave and work injury are paid; OT = hours x hourly x multiplier.

Public Sub CalcPayroll(Optional ByVal YM As String = "")
    Dim wT As ListObject, dT As ListObject, PT As ListObject, aT As ListObject, lT As ListObject, tT As ListObject
    Dim v As Variant, i As Long, j As Long, wc As String, dict As Object, a As Variant, r As ListRow
    Dim y As Integer, m As Integer, nDays As Integer, firstD As Date, lastD As Date
    Dim monthDays As Double, dayHours As Double, otMul As Double
    If Len(YM) = 0 Then YM = CStr(Setting("CurrentMonth"))
    If IsMonthClosed(YM) Then Ask UI("msgClosed") & YM: Exit Sub
    y = CInt(Left$(YM, 4)): m = CInt(Right$(YM, 2))
    firstD = DateSerial(y, m, 1): lastD = DateSerial(y, m + 1, 0): nDays = Day(lastD)
    monthDays = Setting("MonthDays"): dayHours = Setting("DayHours"): otMul = Setting("OTMultiplier")
    Set wT = lo("tbl_Workers"): Set dT = lo("tbl_DailyLog"): Set PT = lo("tbl_Payroll")
    Set aT = lo("tbl_Adjustments"): Set lT = lo("tbl_Loans"): Set tT = lo("tbl_DayTypes")
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    ' remove old draft rows of this month
    For i = PT.ListRows.Count To 1 Step -1
        If CStr(PT.DataBodyRange(i, 1).Value) = YM Then PT.ListRows(i).Delete
    Next i
    ' day-type flags
    Dim paid As Object, isWork As Object
    Set paid = CreateObject("Scripting.Dictionary"): Set isWork = CreateObject("Scripting.Dictionary")
    v = tT.DataBodyRange.Value
    For i = 1 To UBound(v, 1)
        paid(CStr(v(i, 1))) = v(i, 2): isWork(CStr(v(i, 1))) = v(i, 3)
    Next i
    ' aggregate daily log: per worker -> Array(work, friEid, sickInj, absent, annual, resign, entries, ot)
    Set dict = CreateObject("Scripting.Dictionary")
    If dT.ListRows.Count > 0 Then
        v = dT.DataBodyRange.Value
        For i = 1 To UBound(v, 1)
            If CStr(v(i, 3)) = YM Then
                wc = CStr(v(i, 4))
                If Not dict.Exists(wc) Then dict(wc) = Array(0, 0, 0, 0, 0, 0, 0, 0#)
                a = dict(wc)
                Select Case CStr(v(i, 5))
                    Case UI("ar01"): a(0) = a(0) + 1
                    Case UI("ar02"), UI("ar03"): a(1) = a(1) + 1
                    Case UI("ar04"), UI("ar05"): a(2) = a(2) + 1
                    Case UI("ar06"): a(3) = a(3) + 1
                    Case UI("ar07"): a(4) = a(4) + 1
                    Case UI("ar08"): a(5) = a(5) + 1
                End Select
                a(6) = a(6) + 1
                If isWork.Exists(CStr(v(i, 5))) Then If isWork(CStr(v(i, 5))) = 1 Then a(7) = a(7) + Val(v(i, 7))
                dict(wc) = a
            End If
        Next i
    End If
    ' adjustments
    Dim bonus As Object, penDays As Object, ded As Object
    Set bonus = CreateObject("Scripting.Dictionary"): Set penDays = CreateObject("Scripting.Dictionary"): Set ded = CreateObject("Scripting.Dictionary")
    If aT.ListRows.Count > 0 Then
        v = aT.DataBodyRange.Value
        For i = 1 To UBound(v, 1)
            If CStr(v(i, 2)) = YM Then
                wc = CStr(v(i, 3))
                Select Case CStr(v(i, 4))
                    Case UI("ar09"): bonus(wc) = bonus(wc) + Val(v(i, 6))
                    Case UI("ar10"): penDays(wc) = penDays(wc) + Val(v(i, 5)): ded(wc) = ded(wc) + 0
                    Case UI("ar11"): ded(wc) = ded(wc) + Val(v(i, 6))
                End Select
            End If
        Next i
    End If
    ' workers
    Dim wv As Variant, total As Double, basic As Double, daily As Double, hourly As Double, hire As Variant, lastWork As Variant
    Dim unpaid As Double, missing As Long, before As Long, paidDays As Double, earned As Double, otH As Double, otV As Double
    Dim pen As Double, loan As Double, net As Double, cnt As Long, sumNet As Double
    wv = wT.DataBodyRange.Value
    For i = 1 To UBound(wv, 1)
        wc = CStr(wv(i, 1))
        hire = wv(i, 9): lastWork = wv(i, 18)
        If Not dict.Exists(wc) Then
            If CStr(wv(i, 17)) = UI("ar12") Then GoTo nextW
            a = Array(0, 0, 0, 0, 0, 0, 0, 0#)
        Else
            a = dict(wc)
        End If
        If IsDate(lastWork) And Not IsEmpty(lastWork) Then If CDate(lastWork) < firstD And Not dict.Exists(wc) Then GoTo nextW
        If IsDate(hire) Then If CDate(hire) > lastD Then GoTo nextW
        basic = Val(wv(i, 10)): total = Val(wv(i, 10)) + Val(wv(i, 11)) + Val(wv(i, 12)) + Val(wv(i, 13))
        daily = total / monthDays: hourly = basic / monthDays / dayHours
        before = 0
        If IsDate(hire) Then If CDate(hire) > firstD Then before = CDate(hire) - firstD
        missing = nDays - before - a(6): If missing < 0 Then missing = 0
        unpaid = a(3) + a(4) + a(5) + missing + before
        paidDays = monthDays - unpaid
        If unpaid = 0 Then paidDays = monthDays
        If paidDays < 0 Then paidDays = 0
        earned = Round(paidDays * daily, 2)
        otH = a(7): otV = Round(otH * hourly * otMul, 2)
        pen = Round(penDays(wc) * daily, 2)
        loan = LoanInstallment(lT, wc, YM)
        net = Round(earned + otV + bonus(wc) - pen - ded(wc) - loan, 2)
        Set r = PT.ListRows.Add
        r.Range.Value = Array(YM, wc, wv(i, 2), DeptName(CStr(wv(i, 6))), wv(i, 8), wv(i, 15), total, Round(daily, 4), Round(hourly, 4), _
            a(0), a(1), a(2), a(3), a(4), a(5), missing + before, paidDays, earned, otH, otV, bonus(wc) + 0, penDays(wc) + 0, pen, ded(wc) + 0, loan, net, UI("stDraft"))
        r.Range(1, 1).NumberFormat = "@": r.Range(1, 1).Value = YM
        cnt = cnt + 1: sumNet = sumNet + net
nextW:
    Next i
    PT.ListColumns(18).DataBodyRange.NumberFormat = "#,##0.00"
    PT.ListColumns(26).DataBodyRange.NumberFormat = "#,##0.00"
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Audit "tbl_Payroll", "Calc", YM, cnt & " workers, net " & Format$(sumNet, "#,##0.00")
    Ask UI("msgPayrollDone") & YM & "  (" & cnt & ")  " & Format$(sumNet, "#,##0.00")
End Sub

Private Function DeptName(ByVal code As String) As String
    Dim t As ListObject, r As Long
    Set t = lo("tbl_Departments"): r = FindRow(t, code)
    If r > 0 Then DeptName = CStr(t.DataBodyRange(r, 2).Value) Else DeptName = code
End Function

' Installment due this month from the loan schedule: equal installments starting at the start month,
' the last one takes the rounding remainder.
Public Function LoanInstallment(ByVal lT As ListObject, ByVal wc As String, ByVal YM As String) As Double
    Dim v As Variant, i As Long, inst As Double, k As Long, n As Long
    If lT.ListRows.Count = 0 Then Exit Function
    v = lT.DataBodyRange.Value
    For i = 1 To UBound(v, 1)
        If CStr(v(i, 2)) = wc Then
            n = Val(v(i, 5)): If n < 1 Then n = 1
            k = MonthIndex(CStr(v(i, 7)), YM)
            inst = Round(Val(v(i, 4)) / n, 2)
            If k >= 0 And k < n - 1 Then
                LoanInstallment = LoanInstallment + inst
            ElseIf k = n - 1 Then
                LoanInstallment = LoanInstallment + Round(Val(v(i, 4)) - inst * (n - 1), 2)
            End If
        End If
    Next i
End Function

Public Function MonthIndex(ByVal startYm As String, ByVal YM As String) As Long
    MonthIndex = (Val(Left$(YM, 4)) - Val(Left$(startYm, 4))) * 12 + Val(Right$(YM, 2)) - Val(Right$(startYm, 2))
End Function

' After closing a month: paid amount of every loan = sum of its installments up to and including the closed month
Private Sub UpdateLoansPaid(ByVal YM As String)
    Dim lT As ListObject, i As Long, n As Long, k As Long, amt As Double, inst As Double, paid As Double
    Set lT = lo("tbl_Loans")
    If lT.ListRows.Count = 0 Then Exit Sub
    For i = 1 To lT.ListRows.Count
        amt = Val(lT.DataBodyRange(i, 4).Value): n = Val(lT.DataBodyRange(i, 5).Value): If n < 1 Then n = 1
        inst = Round(amt / n, 2)
        k = MonthIndex(CStr(lT.DataBodyRange(i, 7).Value), YM)
        If k >= 0 Then
            If k >= n - 1 Then paid = amt Else paid = inst * (k + 1)
            If paid > Val(lT.DataBodyRange(i, 8).Value) Then lT.DataBodyRange(i, 8).Value = paid
        End If
    Next i
End Sub

Public Sub CloseMonth(Optional ByVal YM As String = "")
    Dim PT As ListObject, i As Long, n As Long, s As Double, r As ListRow
    If Len(YM) = 0 Then YM = CStr(Setting("CurrentMonth"))
    If IsMonthClosed(YM) Then Ask UI("msgClosed") & YM: Exit Sub
    Set PT = lo("tbl_Payroll")
    For i = 1 To PT.ListRows.Count
        If CStr(PT.DataBodyRange(i, 1).Value) = YM Then n = n + 1: s = s + PT.DataBodyRange(i, 26).Value
    Next i
    If n = 0 Then Ask UI("msgNoPayroll") & YM: Exit Sub
    If Not Ask(UI("msgCloseConfirm") & YM & " ?", True) Then Exit Sub
    For i = 1 To PT.ListRows.Count
        If CStr(PT.DataBodyRange(i, 1).Value) = YM Then PT.DataBodyRange(i, 27).Value = UI(ST_CLOSED_KEY)
    Next i
    Set r = lo("tbl_MonthClose").ListRows.Add
    r.Range.Value = Array(YM, UI(ST_CLOSED_KEY), n, Round(s, 2), Now, CurrentUser())
    r.Range(1, 1).NumberFormat = "@": r.Range(1, 1).Value = YM
    r.Range(1, 5).NumberFormat = "yyyy-mm-dd hh:mm"
    UpdateLoansPaid YM
    Audit "tbl_MonthClose", "Close", YM, n & " workers, net " & Format$(s, "#,##0.00")
    Ask UI("msgMonthClosed") & YM
End Sub

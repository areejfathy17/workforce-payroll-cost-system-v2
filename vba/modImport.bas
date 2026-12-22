Attribute VB_Name = "modImport"
Option Explicit
' Pulls supervisors' Google Sheets (Log tab, CSV) with Power Query into the Staging sheet,
' validates every row and upserts it into the daily log. Rejected rows go to Import Errors.
Private Const QNAME As String = "qSupervisorSheets"

Public Sub BuildQuery()
    BeginEdit
    On Error GoTo done
    BuildQueryCore
done:
    EndEdit
End Sub

Private Sub BuildQueryCore()
    Dim t As ListObject, i As Long, link As String, id As String, parts As String, m As String, Q As WorkbookQuery, n As Long
    Set t = lo("tbl_Supervisors")
    Dim cn As Name, central As String
    On Error Resume Next
    Set cn = ThisWorkbook.Names("CentralSheetURL")
    On Error GoTo 0
    If Not cn Is Nothing Then central = Replace(Replace(cn.RefersTo, "=", ""), """", "")
    For i = 1 To t.ListRows.Count
        If Len(central) > 0 Then
            link = central: If n > 0 Then Exit For
        Else
            link = Trim$(CStr(t.DataBodyRange(i, 4).Value))
        End If
        If InStr(link, "/d/") > 0 Then
            id = Mid$(link, InStr(link, "/d/") + 3)
            If InStr(id, "/") > 0 Then id = Left$(id, InStr(id, "/") - 1)
            parts = parts & IIf(n > 0, ", ", "") & "Fetch(""" & id & """)"
            n = n + 1
        End If
    Next i
    If n = 0 Then Ask UI("msgNoLinks"): Exit Sub
    m = "let" & vbLf & _
        "  Fetch = (id as text) => Table.PromoteHeaders(Csv.Document(Web.Contents(""https://docs.google.com"", [RelativePath=""spreadsheets/d/"" & id & ""/gviz/tq"", Query=[tqx=""out:csv"", sheet=""Log"", headers=""1""]]), [Delimiter="","", Encoding=65001, QuoteStyle=QuoteStyle.Csv]), [PromoteAllScalars=true])," & vbLf & _
        "  All = Table.Combine({" & parts & "})," & vbLf & _
        "  Cols = Table.SelectColumns(All, {""Date"",""WorkerCode"",""DayType"",""CCCode"",""OTHours"",""SupCode""}, MissingField.UseNull)," & vbLf & _
        "  Typed = Table.TransformColumnTypes(Cols, {{""Date"", type date}, {""WorkerCode"", type text}, {""DayType"", type text}, {""CCCode"", type text}, {""OTHours"", type number}, {""SupCode"", type text}}, ""en-US"")" & vbLf & _
        "in" & vbLf & "  Typed"
    On Error Resume Next
    Set Q = ThisWorkbook.Queries(QNAME)
    On Error GoTo 0
    If Q Is Nothing Then
        ThisWorkbook.Queries.Add Name:=QNAME, Formula:=m
        Dim qlo As ListObject
        shStaging.Cells.Clear
        Set qlo = shStaging.ListObjects.Add(SourceType:=0, Source:="OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=" & QNAME & ";Extended Properties=""""", Destination:=shStaging.Range("A3"))
        qlo.Name = "tbl_Staging"
        With qlo.QueryTable
            .CommandType = xlCmdSql
            .CommandText = Array("SELECT * FROM [" & QNAME & "]")
            .BackgroundQuery = False
            .RefreshStyle = xlOverwriteCells
            .Refresh BackgroundQuery:=False
        End With
    Else
        Q.Formula = m
    End If
End Sub

Public Sub RefreshAndImport()
    Dim st As ListObject
    Set st = lo("tbl_Staging")
    If st Is Nothing Then BuildQuery: Set st = lo("tbl_Staging")
    If st Is Nothing Then Exit Sub
    Application.StatusBar = "Refreshing Google Sheets..."
    BeginEdit
    st.QueryTable.Refresh BackgroundQuery:=False
    EndEdit
    Application.StatusBar = False
    ImportStaging
End Sub

Public Sub ImportStaging()
    Dim st As ListObject, dT As ListObject, wT As ListObject, cT As ListObject, eT As ListObject
    Dim v As Variant, i As Long, wc As String, sup As String, dtype As String, cc As String, ot As Double, d As Date
    Dim idx As Object, wSup As Object, wStat As Object, ccOk As Object, isWork As Object, key As String, reason As String
    Dim added As Long, updated As Long, rejected As Long, same As Long, r As Long, lr As ListRow, dv As Variant, nextId As Long
    Set st = lo("tbl_Staging"): Set dT = lo("tbl_DailyLog"): Set wT = lo("tbl_Workers"): Set cT = lo("tbl_CostCenters"): Set eT = lo("tbl_ImportErrors")
    If st.ListRows.Count = 0 Then Ask UI("msgNothing"): Exit Sub
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    ' lookups
    Set wSup = CreateObject("Scripting.Dictionary"): Set wStat = CreateObject("Scripting.Dictionary")
    v = wT.DataBodyRange.Value
    For i = 1 To UBound(v, 1): wSup(CStr(v(i, 1))) = CStr(v(i, 7)): wStat(CStr(v(i, 1))) = CStr(v(i, 17)): Next i
    Set ccOk = CreateObject("Scripting.Dictionary")
    v = cT.DataBodyRange.Value
    For i = 1 To UBound(v, 1): ccOk(CStr(v(i, 1))) = CStr(v(i, 5)): Next i
    Set isWork = CreateObject("Scripting.Dictionary")
    v = lo("tbl_DayTypes").DataBodyRange.Value
    For i = 1 To UBound(v, 1): isWork(CStr(v(i, 1))) = v(i, 3): Next i
    ' index existing log rows by worker|date
    Set idx = CreateObject("Scripting.Dictionary")
    If dT.ListRows.Count > 0 Then
        dv = dT.DataBodyRange.Value
        For i = 1 To UBound(dv, 1)
            idx(CStr(dv(i, 4)) & "|" & CLng(dv(i, 2))) = i
            If Val(dv(i, 1)) > nextId Then nextId = Val(dv(i, 1))
        Next i
    End If
    v = st.DataBodyRange.Value
    For i = 1 To UBound(v, 1)
        reason = ""
        wc = Trim$(CStr(v(i, 2))): dtype = Trim$(CStr(v(i, 3))): cc = Trim$(CStr(v(i, 4))): sup = Trim$(CStr(v(i, 6)))
        ot = Val(v(i, 5))
        If Not IsDate(v(i, 1)) Then
            reason = UI("errDate")
        Else
            d = CDate(v(i, 1))
            If Not wSup.Exists(wc) Then
                reason = UI("errWorker")
            ElseIf wSup(wc) <> sup Then
                reason = UI("errNotHisWorker")
            ElseIf Not isWork.Exists(dtype) Then
                reason = UI("errDayType")
            ElseIf isWork(dtype) = 1 And Not ccOk.Exists(cc) Then
                reason = UI("errProject")
            ElseIf isWork(dtype) = 1 And ccOk.Exists(cc) And ccOk(cc) = UI("stProjDone") Then
                reason = UI("errProjectClosed")
            ElseIf isWork(dtype) = 0 And ot > 0 Then
                reason = UI("msgNeedOT")
            ElseIf ot < 0 Or ot > Setting("MaxOTPerDay") Then
                reason = UI("errOT")
            ElseIf IsMonthClosed(YM(d)) Then
                reason = UI("msgClosed") & YM(d)
            ElseIf d > Date Then
                reason = UI("errFuture")
            End If
        End If
        If Len(reason) > 0 Then
            Set lr = eT.ListRows.Add
            lr.Range.Value = Array(v(i, 1), wc, sup, dtype & " " & cc & " " & ot, reason, Now)
            lr.Range(1, 6).NumberFormat = "yyyy-mm-dd hh:mm"
            rejected = rejected + 1
        Else
            If isWork(dtype) = 0 Then cc = ""
            key = wc & "|" & CLng(d)
            If idx.Exists(key) Then
                r = idx(key)
                If CStr(dT.DataBodyRange(r, 5).Value) <> dtype Or CStr(dT.DataBodyRange(r, 6).Value) <> cc Or Val(dT.DataBodyRange(r, 7).Value) <> ot Then
                    Audit "tbl_DailyLog", "Import-Edit", CStr(dT.DataBodyRange(r, 1).Value), dT.DataBodyRange(r, 5).Value & " " & dT.DataBodyRange(r, 6).Value & " " & dT.DataBodyRange(r, 7).Value & " > " & dtype & " " & cc & " " & ot
                    dT.DataBodyRange(r, 5).Value = dtype: dT.DataBodyRange(r, 6).Value = IIf(Len(cc) > 0, cc, Empty): dT.DataBodyRange(r, 7).Value = ot
                    dT.DataBodyRange(r, 9).Value = "Google Sheets": dT.DataBodyRange(r, 10).Value = Now
                    updated = updated + 1
                Else
                    same = same + 1
                End If
            Else
                nextId = nextId + 1
                Set lr = dT.ListRows.Add
                lr.Range.Value = Array(nextId, d, YM(d), wc, dtype, IIf(Len(cc) > 0, cc, Empty), ot, sup, "Google Sheets", Now)
                lr.Range(1, 2).NumberFormat = "yyyy-mm-dd": lr.Range(1, 3).NumberFormat = "@": lr.Range(1, 3).Value = YM(d)
                lr.Range(1, 10).NumberFormat = "yyyy-mm-dd hh:mm"
                idx(key) = dT.ListRows.Count
                added = added + 1
            End If
        End If
    Next i
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Audit "tbl_DailyLog", "Import", "", "added " & added & ", updated " & updated & ", unchanged " & same & ", rejected " & rejected
    Ask UI("msgImportDone") & added & "  |  " & UI("msgUpdated") & updated & "  |  " & UI("msgSame") & same & UI("msgRejected") & rejected
End Sub

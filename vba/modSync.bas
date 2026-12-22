Attribute VB_Name = "modSync"
Option Explicit
' Sync master data (supervisors / workers / projects) from this workbook to the central supervisor form.
' Writes 3 UTF-8 CSV files into a Google-Drive-synced folder; the Apps Script reads them every 10 minutes.
' Then pulls links.csv (written by the script) to show each supervisor's private form link.
' Install: copy modSync.bas + ui_sync.txt to the ui-text folder, import modSync (VBE Ctrl+M), run SetupSync once.
Private ms As Object

Private Function TX(ByVal key As String) As String
    Dim tb As ListObject, v As Variant, i As Long
    If ms Is Nothing Then
        Set ms = CreateObject("Scripting.Dictionary")
        Set tb = lo("tbl_UI"): v = tb.DataBodyRange.Value
        For i = 1 To UBound(v, 1): ms(CStr(v(i, 1))) = CStr(v(i, 2)): Next i
    End If
    If ms.Exists(key) Then TX = ms(key) Else TX = key
End Function

Public Sub SetupSync()
    Dim st As Object, txt As String, lines() As String, i As Long, p As Long, k As String, tb As ListObject, r As Long
    Dim w As ListObject, h As String, fs As ListObject, lr As ListRow, hasCol As Boolean, c As ListColumn
    Set st = CreateObject("ADODB.Stream"): st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile ThisWorkbook.path & "\..\ui-text\ui_sync.txt": txt = st.ReadText: st.Close
    lines = Split(Replace(txt, vbCr, ""), vbLf): Set tb = lo("tbl_UI")
    BeginEdit
    For i = 0 To UBound(lines)
        p = InStr(lines(i), "|")
        If p > 1 Then
            k = Left$(lines(i), p - 1): r = FindRow(tb, k)
            If r = 0 Then tb.ListRows.Add: r = tb.ListRows.Count
            tb.DataBodyRange(r, 1).Value = k: tb.DataBodyRange(r, 2).Value = Mid$(lines(i), p + 1)
        End If
    Next i
    Set ms = Nothing
    ' default-project column on workers (added at the end so other column positions do not change)
    Set w = lo("tbl_Workers"): h = TX("colDefProj")
    For Each c In w.ListColumns
        If c.Name = h Then hasCol = True
    Next c
    If Not hasCol Then w.ListColumns.Add.Name = h
    ' show it in the worker form
    Set fs = lo("tbl_FormSpec"): hasCol = False
    For i = 1 To fs.ListRows.Count
        If fs.DataBodyRange(i, 1).Value = "Worker" And fs.DataBodyRange(i, 4).Value = h Then hasCol = True
    Next i
    If Not hasCol Then
        Set lr = fs.ListRows.Add
        lr.Range.Cells(1, 1).Value = "Worker": lr.Range.Cells(1, 2).Value = "": lr.Range.Cells(1, 3).Value = "tbl_Workers"
        lr.Range.Cells(1, 4).Value = h: lr.Range.Cells(1, 5).Value = "combo": lr.Range.Cells(1, 6).Value = "tbl_CostCenters"
        lr.Range.Cells(1, 7).Value = 0: lr.Range.Cells(1, 8).Value = "list"
    End If
    EndEdit
    ' fill empty defaults from the most frequent project in the daily log
    FillDefaultProjects
    MsgBox "OK", vbInformation
End Sub

Private Sub FillDefaultProjects()
    Dim w As ListObject, d As ListObject, vw As Variant, vd As Variant, i As Long, ci As Long, cnt As Object, k As String, best As String, bn As Long, key As Variant
    Dim perW As Object
    Set w = lo("tbl_Workers"): Set d = lo("tbl_DailyLog"): ci = ColIdx(w, TX("colDefProj"))
    If d.ListRows.Count = 0 Then Exit Sub
    vd = d.DataBodyRange.Value: Set perW = CreateObject("Scripting.Dictionary")
    For i = 1 To UBound(vd, 1)
        If Len(CStr(vd(i, 6))) > 0 Then
            k = CStr(vd(i, 4)) & "|" & CStr(vd(i, 6)): perW(k) = perW(k) + 1
        End If
    Next i
    BeginEdit
    For i = 1 To w.ListRows.Count
        If Len(CStr(w.DataBodyRange(i, ci).Value)) = 0 Then
            best = "": bn = 0
            For Each key In perW.Keys
                If Left$(CStr(key), InStr(CStr(key), "|") - 1) = CStr(w.DataBodyRange(i, 1).Value) And perW(key) > bn Then bn = perW(key): best = Mid$(CStr(key), InStr(CStr(key), "|") + 1)
            Next key
            w.DataBodyRange(i, ci).Value = best
        End If
    Next i
    EndEdit
End Sub

Private Function Folder() As String
    Dim nm As Name, p As String
    On Error Resume Next
    Set nm = ThisWorkbook.Names("SyncFolderPath")
    On Error GoTo 0
    If Not nm Is Nothing Then p = Replace(nm.RefersTo, "=", ""): p = Replace(p, """", "")
    If Len(p) = 0 Or Dir(p, vbDirectory) = "" Then
        With Application.FileDialog(msoFileDialogFolderPicker)
            .title = TX("syncPick")
            If .Show <> -1 Then Exit Function
            p = .SelectedItems(1)
        End With
        ThisWorkbook.Names.Add Name:="SyncFolderPath", RefersTo:="=""" & p & """", Visible:=False
    End If
    Folder = p
End Function

Private Function Q(ByVal s As Variant) As String
    s = CStr(s)
    If InStr(s, ",") > 0 Or InStr(s, """") > 0 Then s = """" & Replace(s, """", """""") & """"
    Q = s
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal txt As String)
    Dim st As Object, b As Object
    Set st = CreateObject("ADODB.Stream"): st.Type = 2: st.Charset = "utf-8": st.Open: st.WriteText txt
    st.Position = 0: st.Type = 1: st.Position = 3   ' skip BOM
    Set b = CreateObject("ADODB.Stream"): b.Type = 1: b.Open: st.CopyTo b
    b.SaveToFile path, 2: b.Close: st.Close
End Sub

Public Sub SyncToForm()
    Dim f As String, t As ListObject, v As Variant, i As Long, s As String, ci As Long, stc As Long
    f = Folder(): If Len(f) = 0 Then Exit Sub
    Set t = lo("tbl_Supervisors"): v = t.DataBodyRange.Value
    s = "code,name,dept" & vbLf
    For i = 1 To UBound(v, 1): If Len(CStr(v(i, 1))) > 0 Then s = s & Q(v(i, 1)) & "," & Q(v(i, 2)) & "," & Q(v(i, 3)) & vbLf
    Next i
    WriteUtf8 f & "\supervisors.csv", s
    Set t = lo("tbl_Workers"): v = t.DataBodyRange.Value: ci = ColIdx(t, TX("colDefProj"))
    s = "code,name,supCode,defaultProject,active" & vbLf
    For i = 1 To UBound(v, 1): If Len(CStr(v(i, 1))) > 0 Then s = s & Q(v(i, 1)) & "," & Q(v(i, 2)) & "," & Q(v(i, 7)) & "," & Q(v(i, ci)) & ",true" & vbLf
    Next i
    WriteUtf8 f & "\workers.csv", s
    Set t = lo("tbl_CostCenters"): v = t.DataBodyRange.Value
    s = "code,name,status" & vbLf
    For i = 1 To UBound(v, 1): If Len(CStr(v(i, 1))) > 0 Then s = s & Q(v(i, 1)) & "," & Q(v(i, 2)) & "," & Q(v(i, 5)) & vbLf
    Next i
    WriteUtf8 f & "\projects.csv", s
    Ask TX("syncDone")
End Sub

' After the script has processed the files (<= 10 minutes), pull each supervisor's private link.
Public Sub PullLinks()
    Dim f As String, st As Object, txt As String, lines() As String, i As Long, p() As String, t As ListObject, r As Long
    f = Folder(): If Len(f) = 0 Then Exit Sub
    If Dir(f & "\links.csv") = "" Then Ask TX("syncNoLinks"): Exit Sub
    Set st = CreateObject("ADODB.Stream"): st.Type = 2: st.Charset = "utf-8": st.Open: st.LoadFromFile f & "\links.csv": txt = st.ReadText: st.Close
    lines = Split(Replace(txt, vbCr, ""), vbLf): Set t = lo("tbl_Supervisors")
    BeginEdit
    For i = 1 To UBound(lines)
        p = Split(lines(i), ",")
        If UBound(p) >= 2 Then
            r = FindRow(t, p(0))
            If r > 0 Then t.DataBodyRange(r, 4).Value = p(2)
        End If
    Next i
    EndEdit
    Ask TX("syncLinks")
End Sub

Public Sub SetCentralSheet()
    Dim u As String
    u = InputBox("Central Google Sheet URL:", "Central sheet")
    If InStr(u, "/d/") = 0 Then Exit Sub
    On Error Resume Next: ThisWorkbook.Names("CentralSheetURL").Delete: On Error GoTo 0
    ThisWorkbook.Names.Add Name:="CentralSheetURL", RefersTo:="=""" & u & """", Visible:=False
End Sub

Attribute VB_Name = "modSyncDirect"
Option Explicit
' Direct sync: Excel -> Apps Script web app (no Google Drive needed). Uses names CentralWebAppURL, SyncToken (hidden).

Private Function Q(ByVal s As Variant) As String
    s = CStr(s): s = Replace(s, "\", "\\"): s = Replace(s, """", "\""")
    s = Replace(s, vbCr, " "): s = Replace(s, vbLf, " ")
    Q = """" & s & """"
End Function

Private Function NameVal(nm As String, prompt As String) As String
    Dim v As String
    On Error Resume Next: v = Evaluate(ThisWorkbook.Names(nm).RefersTo): On Error GoTo 0
    If Len(v) = 0 Then
        v = InputBox(prompt, nm)
        If Len(v) = 0 Then Exit Function
        ThisWorkbook.Names.Add Name:=nm, RefersTo:="=""" & v & """", Visible:=False
    End If
    NameVal = v
End Function

Public Sub ResetDirectSettings()
    On Error Resume Next
    ThisWorkbook.Names("CentralWebAppURL").Delete: ThisWorkbook.Names("SyncToken").Delete
End Sub

Public Sub SyncDirect()
    Dim url As String, tok As String, body As String, t As ListObject, v As Variant, i As Long, ci As Long
    url = NameVal("CentralWebAppURL", "Web App URL (ends with /exec):"): If Len(url) = 0 Then Exit Sub
    tok = NameVal("SyncToken", "Sync password (Config!B6 in the central sheet):"): If Len(tok) = 0 Then Exit Sub
    body = "{""token"":" & Q(tok) & ",""sups"":["
    Set t = lo("tbl_Supervisors"): v = t.DataBodyRange.Value
    For i = 1 To UBound(v, 1)
        If Len(CStr(v(i, 1))) > 0 Then body = body & "[" & Q(v(i, 1)) & "," & Q(v(i, 2)) & "," & Q(v(i, 3)) & "],"
    Next i
    body = TrimC(body) & "],""workers"":["
    Set t = lo("tbl_Workers"): v = t.DataBodyRange.Value
    ci = t.ListColumns.Count
    For i = 1 To UBound(v, 1)
        If Len(CStr(v(i, 1))) > 0 Then body = body & "[" & Q(v(i, 1)) & "," & Q(v(i, 2)) & "," & Q(v(i, 7)) & "," & Q(v(i, ci)) & ",""true""],"
    Next i
    body = TrimC(body) & "],""projects"":["
    Set t = lo("tbl_CostCenters"): v = t.DataBodyRange.Value
    For i = 1 To UBound(v, 1)
        If Len(CStr(v(i, 1))) > 0 Then body = body & "[" & Q(v(i, 1)) & "," & Q(v(i, 2)) & "," & Q(v(i, 5)) & "],"
    Next i
    body = TrimC(body) & "]}"
    Dim st As Object, b() As Byte, h As Object, resp As String
    Set st = CreateObject("ADODB.Stream"): st.Type = 2: st.Charset = "utf-8": st.Open: st.WriteText body
    st.Position = 0: st.Type = 1: st.Position = 3: b = st.Read: st.Close
    Set h = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    On Error GoTo netFail
    h.Open "POST", url, False: h.setRequestHeader "Content-Type", "text/plain;charset=utf-8"
    h.setTimeouts 10000, 10000, 60000, 120000
    Dim payload As Variant: payload = b   ' pass the bytes ByVal as a Variant
    h.send payload
    resp = h.responseText
    On Error GoTo 0
    If InStr(resp, """ok"":true") = 0 Then Ask UI("syncDirectFail") & vbLf & Left(Replace(resp, vbLf, " "), 200): Exit Sub
    ApplyLinks resp
    Ask UI("syncDirectDone")
    Exit Sub
netFail:
    Ask UI("syncDirectNet") & Err.Description & vbLf & UI("syncDirectNetHint")
End Sub

Private Function lo(n As String) As ListObject
    Dim ws As Worksheet, o As ListObject
    For Each ws In ThisWorkbook.Worksheets
        For Each o In ws.ListObjects
            If o.Name = n Then Set lo = o: Exit Function
        Next o
    Next ws
End Function

Private Function TrimC(s As String) As String
    If Right(s, 1) = "," Then TrimC = Left(s, Len(s) - 1) Else TrimC = s
End Function

Private Sub ApplyLinks(resp As String)
    Dim p As Long, a() As String, i As Long, code As String, lk As String, t As ListObject, r As Long, seg As String
    Set t = lo("tbl_Supervisors")
    p = InStr(resp, """links"":[["): If p = 0 Then Exit Sub
    seg = Mid(resp, p + 10): If InStr(seg, "]]") > 0 Then seg = Left(seg, InStr(seg, "]]") - 1)
    a = Split(seg, "],[")
    On Error Resume Next
    Application.Run "modCore.BeginEdit"
    For i = 0 To UBound(a)
        a(i) = Replace(a(i), """", ""): code = Split(a(i), ",")(0): lk = Mid(a(i), Len(code) + 2)
        For r = 1 To t.ListRows.Count
            If CStr(t.DataBodyRange(r, 1).Value) = code Then t.DataBodyRange(r, 4).Value = Replace(lk, "\/", "/")
        Next r
    Next i
    Application.Run "modCore.EndEdit"
End Sub

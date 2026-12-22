Attribute VB_Name = "modCore"
Option Explicit
' Core helpers: tables, protection, audit, UI text, validation
Public Const APP_PASSWORD As String = "demo-2026"   ' demo password: change before real use
Public Const ST_CLOSED_KEY As String = "stClosed"
Private mUI As Object
Public gSilent As Boolean      ' True during unattended runs: Ask only logs, so nothing waits behind a hidden window
Public gSilentLog As String

Public Sub SetSilent(ByVal onOff As Boolean)
    gSilent = onOff
    If onOff Then gSilentLog = ""
End Sub

Public Function SilentLog() As String
    SilentLog = gSilentLog
End Function

Public Function lo(ByVal tableName As String) As ListObject
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        On Error Resume Next
        Set lo = ws.ListObjects(tableName)
        On Error GoTo 0
        If Not lo Is Nothing Then Exit Function
    Next ws
End Function

Public Function UI(ByVal key As String) As String
    Dim t As ListObject, v As Variant, i As Long
    If mUI Is Nothing Then
        Set mUI = CreateObject("Scripting.Dictionary")
        Set t = lo("tbl_UI")
        v = t.DataBodyRange.Value
        For i = 1 To UBound(v, 1)
            mUI(CStr(v(i, 1))) = CStr(v(i, 2))
        Next i
    End If
    If mUI.Exists(key) Then UI = mUI(key) Else UI = key
End Function

Public Function Setting(ByVal nm As String) As Variant
    Setting = ThisWorkbook.Names(nm).RefersToRange.Value
End Function

Public Sub ProtectAll()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name Like "Dashboard*" Or ws.Name = "M_Check" Or IsDash(ws) Then
            ' dashboard sheets stay interactive (slicers, pivot charts, movable objects)
        ElseIf ws.CodeName <> "shSettings" And ws.CodeName <> "shSlip" And ws.CodeName <> "shHome" And ws.CodeName <> "Sheet16" Then
            ws.Protect Password:=APP_PASSWORD, UserInterfaceOnly:=True, AllowFiltering:=True, AllowSorting:=False, AllowFormattingColumns:=True
        Else
            ws.Protect Password:=APP_PASSWORD, UserInterfaceOnly:=True, DrawingObjects:=False
            ws.EnableSelection = xlNoRestrictions
        End If
    Next ws
End Sub

Public Sub UnprotectAll()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        On Error Resume Next
        ws.Unprotect Password:=APP_PASSWORD
        On Error GoTo 0
    Next ws
End Sub

' Table writes (ListRows.Add/Delete, QueryTable refresh) are blocked on protected sheets even with
' UserInterfaceOnly, so every write entry point unprotects first and re-protects when done.
Public Sub BeginEdit()
    Application.ScreenUpdating = False
    UnprotectAll
End Sub

Public Sub EndEdit()
    ProtectAll
    Application.ScreenUpdating = True
End Sub

Public Function CurrentUser() As String
    CurrentUser = Environ$("USERNAME")
    If Len(CurrentUser) = 0 Then CurrentUser = Application.UserName
End Function

Public Sub Audit(ByVal tbl As String, ByVal op As String, ByVal key As String, ByVal details As String)
    Dim t As ListObject, r As ListRow
    Set t = lo("tbl_Audit")
    Set r = t.ListRows.Add
    r.Range(1, 1).Value = Now
    r.Range(1, 1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    r.Range(1, 2).Value = CurrentUser()
    r.Range(1, 3).Value = tbl
    r.Range(1, 4).Value = op
    r.Range(1, 5).Value = key
    r.Range(1, 6).Value = Left$(details, 1000)
End Sub

' Row index (1-based in DataBodyRange) of a key in the first column, 0 if not found
Public Function FindRow(ByVal t As ListObject, ByVal keyVal As Variant, Optional ByVal ColIdx As Long = 1) As Long
    Dim r As Range
    If t.ListRows.Count = 0 Then Exit Function
    Set r = t.ListColumns(ColIdx).DataBodyRange.Find(what:=CStr(keyVal), LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If Not r Is Nothing Then FindRow = r.Row - t.HeaderRowRange.Row
End Function

Public Function ColIdx(ByVal t As ListObject, ByVal header As String) As Long
    Dim c As ListColumn
    For Each c In t.ListColumns
        If c.Name = header Then ColIdx = c.Index: Exit Function
    Next c
End Function

Public Function KeyExists(ByVal tableName As String, ByVal keyVal As Variant) As Boolean
    KeyExists = (FindRow(lo(tableName), keyVal) > 0)
End Function

Public Function CountIn(ByVal tableName As String, ByVal header As String, ByVal v As Variant) As Long
    Dim t As ListObject
    Set t = lo(tableName)
    If t.ListRows.Count = 0 Then Exit Function
    CountIn = Application.WorksheetFunction.CountIf(t.ListColumns(header).DataBodyRange, v)
End Function

' Next key like W121 / L013 / CC1234 / numeric
Public Function NextKey(ByVal t As ListObject) As String
    Dim v As Variant, i As Long, prefix As String, n As Long, mx As Long, s As String, p As Long, w As Long
    If t.ListRows.Count = 0 Then NextKey = "1": Exit Function
    v = t.ListColumns(1).DataBodyRange.Value
    For i = 1 To UBound(v, 1)
        s = CStr(v(i, 1))
        p = 1
        Do While p <= Len(s) And Not (Mid$(s, p, 1) Like "#")
            p = p + 1
        Loop
        If p <= Len(s) Then
            If Len(prefix) = 0 Then prefix = Left$(s, p - 1): w = Len(s) - p + 1
            n = Val(Mid$(s, p))
            If n > mx Then mx = n
        End If
    Next i
    NextKey = prefix & Format$(mx + 1, String$(w, "0"))
End Function

Public Function IsMonthClosed(ByVal YM As String) As Boolean
    Dim t As ListObject, i As Long
    Set t = lo("tbl_MonthClose")
    If t.ListRows.Count = 0 Then Exit Function
    For i = 1 To t.ListRows.Count
        If CStr(t.DataBodyRange(i, 1).Value) = YM And CStr(t.DataBodyRange(i, 2).Value) = UI(ST_CLOSED_KEY) Then IsMonthClosed = True: Exit Function
    Next i
End Function

Public Function ParseDate(ByVal s As String, ByRef d As Date) As Boolean
    s = Trim$(s)
    If s Like "####-##-##" Then
        On Error GoTo bad
        d = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Right$(s, 2)))
        If Format$(d, "yyyy-mm-dd") = s Then ParseDate = True
    ElseIf IsDate(s) Then
        d = CDate(s): ParseDate = True
    End If
bad:
End Function

Public Function YM(ByVal d As Date) As String
    YM = Format$(d, "yyyy-mm")
End Function

' Validate one value by kind. Returns "" if OK, otherwise the message key.
Public Function CheckKind(ByVal kind As String, ByVal s As String) As String
    Dim d As Date
    s = Trim$(s)
    If Len(s) = 0 Then Exit Function
    Select Case kind
        Case "digits11": If Not (s Like String$(11, "#")) Then CheckKind = "msgInvalid"
        Case "date": If Not ParseDate(s, d) Then CheckKind = "msgInvalid"
        Case "money": If Not IsNumeric(s) Then CheckKind = "msgInvalid" Else If CDbl(s) < 0 Then CheckKind = "msgInvalid"
        Case "money+": If Not IsNumeric(s) Then CheckKind = "msgInvalid" Else If CDbl(s) <= 0 Then CheckKind = "msgInvalid"
        Case "num": If Not IsNumeric(s) Then CheckKind = "msgInvalid" Else If CDbl(s) < 0 Then CheckKind = "msgInvalid"
        Case "int+": If Not IsNumeric(s) Then CheckKind = "msgInvalid" Else If CDbl(s) < 1 Or CDbl(s) <> Int(CDbl(s)) Then CheckKind = "msgInvalid"
        Case "month": If Not (s Like "####-##") Then CheckKind = "msgInvalid" Else If Val(Right$(s, 2)) < 1 Or Val(Right$(s, 2)) > 12 Then CheckKind = "msgInvalid"
        Case "ot": If Not IsNumeric(s) Then CheckKind = "msgInvalid" Else If CDbl(s) < 0 Or CDbl(s) > CDbl(Setting("MaxOTPerDay")) Then CheckKind = "msgInvalid"
    End Select
End Function

' Show a message in Arabic (MsgBox can't show Arabic on all systems)
Public Function Ask(ByVal text As String, Optional ByVal yesNo As Boolean = False) As Boolean
    Dim f As Object
    If gSilent Then gSilentLog = gSilentLog & text & vbLf: Exit Function
    Set f = New frmHost
    f.SetupMessage text, yesNo
    If Application.WindowState = xlMinimized Then Application.WindowState = xlMaximized   ' a minimized Excel hides the message and looks frozen
    Application.ScreenUpdating = True   ' a hidden screen makes the message invisible and Excel looks frozen
    f.Show
    Ask = f.Answer
    Unload f
End Function


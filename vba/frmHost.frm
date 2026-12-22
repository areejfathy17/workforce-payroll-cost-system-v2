VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmHost 
   Caption         =   "UserForm1"
   ClientHeight    =   3072
   ClientLeft      =   96
   ClientTop       =   432
   ClientWidth     =   4608
   OleObjectBlob   =   "frmHost.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmHost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Generic data-entry form. All fields, labels and rules come from the FormSpec sheet,
' so one form serves every table (workers, projects, loans, adjustments, daily log...).
Public Answer As Boolean
Private mForm As String, mTable As String, mMode As String
Private mFields As Collection          ' each item: Array(header, ctl, listSource, required, kind)
Private mCtls As Collection            ' input controls keyed by header
Private mEvts As Collection
Private mCurRow As Long                ' 0 = new record
Private mDelArmed As Boolean
Private lblStatus As MSForms.Label
Private lstRecords As MSForms.ListBox
Private txtSearch As MSForms.TextBox
Private btnDel As MSForms.CommandButton

Private Const PAD As Single = 10
Private mTitle As String
' The form title bar is ANSI; Arabic titles are set through the Unicode window API.
Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function DefWindowProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Public Sub SetupMessage(ByVal text As String, ByVal yesNo As Boolean)
    Dim l As MSForms.Label
    mMode = "msg"
    Set mEvts = New Collection
    Me.Width = 380: Me.Height = 170
    mTitle = ThisWorkbook.Names("CompanyName").RefersToRange.Value
    Set l = Me.Controls.Add("Forms.Label.1")
    With l
        .Left = PAD: .Top = PAD: .Width = 350: .Height = 70
        .Caption = text: .WordWrap = True: .TextAlign = fmTextAlignRight
        .Font.Size = 11: .Font.Name = "Segoe UI"
    End With
    AddButton UI("btnOK"), "ok", 260, 95, 90
    If yesNo Then AddButton UI("btnCancel"), "cancel", 160, 95, 90
End Sub

Public Sub Setup(ByVal formName As String)
    Dim spec As ListObject, i As Long, n As Long, colX As Single, y As Single, half As Long
    Dim lbl As MSForms.Label, c As Object, f As Variant, k As Long, x0 As Single, ev As clsEvt
    mForm = formName: mMode = "data"
    Set mFields = New Collection: Set mCtls = New Collection: Set mEvts = New Collection
    Set spec = lo("tbl_FormSpec")
    For i = 1 To spec.ListRows.Count
        If spec.DataBodyRange(i, 1).Value = formName Then
            If Len(spec.DataBodyRange(i, 2).Value) > 0 Then mTitle = spec.DataBodyRange(i, 2).Value: mTable = spec.DataBodyRange(i, 3).Value
            mFields.Add Array(CStr(spec.DataBodyRange(i, 4).Value), CStr(spec.DataBodyRange(i, 5).Value), CStr(spec.DataBodyRange(i, 6).Value), CLng(spec.DataBodyRange(i, 7).Value), CStr(spec.DataBodyRange(i, 8).Value))
        End If
    Next i
    n = mFields.Count
    half = IIf(n > 9, (n + 1) \ 2, n)
    Me.Width = IIf(n > 9, 900, 640)
    Me.Height = 90 + half * 30 + 70
    ' fields area on the right (RTL), list on the left
    x0 = IIf(n > 9, 900 - 2 * 310 - 20, 640 - 330 - 20)
    For k = 1 To n
        f = mFields(k)
        colX = IIf(k > half, x0, x0 + IIf(n > 9, 310, 0))
        y = 50 + ((k - 1) Mod half) * 30
        If n <= 9 Then colX = x0
        Set lbl = Me.Controls.Add("Forms.Label.1")
        With lbl
            .Left = colX + 175: .Top = y + 3: .Width = 125: .Height = 18
            .Caption = f(0) & IIf(f(3) = 1, " *", ""): .TextAlign = fmTextAlignRight
            .Font.Name = "Segoe UI": .Font.Size = 9: .Font.Bold = True
        End With
        If f(1) = "combo" Then
            Set c = Me.Controls.Add("Forms.ComboBox.1", "c_" & k)
            c.ColumnCount = 2: c.BoundColumn = 1: c.TextColumn = 1: c.ColumnWidths = "55;120"
            c.ListWidth = 190: c.MatchEntry = fmMatchEntryComplete
            FillCombo c, CStr(f(2))
            Set ev = New clsEvt: Set ev.Cmb = c: Set ev.Host = Me: ev.tag = CStr(f(0)): mEvts.Add ev
        Else
            Set c = Me.Controls.Add("Forms.TextBox.1", "c_" & k)
            c.TextAlign = fmTextAlignRight
            If f(1) = "key" Then c.Locked = True: c.BackColor = RGB(238, 243, 248)
        End If
        c.Left = colX: c.Top = y: c.Width = 170: c.Height = 20
        c.Font.Name = "Segoe UI": c.Font.Size = 10
        mCtls.Add c, CStr(f(0))
    Next k
    ' search + records list
    Set lbl = Me.Controls.Add("Forms.Label.1")
    lbl.Left = PAD: lbl.Top = 12: lbl.Width = x0 - 30: lbl.Height = 16: lbl.Caption = UI("lblSearch"): lbl.TextAlign = fmTextAlignRight
    lbl.Font.Name = "Segoe UI": lbl.Font.Size = 9
    Set txtSearch = Me.Controls.Add("Forms.TextBox.1", "txtSearch")
    txtSearch.Left = PAD: txtSearch.Top = 30: txtSearch.Width = x0 - 30: txtSearch.Height = 20: txtSearch.TextAlign = fmTextAlignRight
    Set ev = New clsEvt: Set ev.txt = txtSearch: Set ev.Host = Me: ev.tag = "search": mEvts.Add ev
    Set lstRecords = Me.Controls.Add("Forms.ListBox.1", "lstRecords")
    lstRecords.Left = PAD: lstRecords.Top = 55: lstRecords.Width = x0 - 30: lstRecords.Height = Me.Height - 150
    lstRecords.ColumnCount = 3: lstRecords.ColumnWidths = "60;" & (x0 - 170) & ";60": lstRecords.Font.Name = "Segoe UI": lstRecords.Font.Size = 9
    Set ev = New clsEvt: Set ev.Lst = lstRecords: Set ev.Host = Me: mEvts.Add ev
    ' buttons + status
    y = Me.Height - 85
    AddButton UI("btnSave"), "save", Me.Width - 120, y, 95
    AddButton UI("btnNew"), "new", Me.Width - 225, y, 95
    Set btnDel = AddButton(UI("btnDelete"), "delete", Me.Width - 330, y, 95)
    AddButton UI("btnClose"), "close", Me.Width - 435, y, 95
    Set lblStatus = Me.Controls.Add("Forms.Label.1")
    lblStatus.Left = PAD: lblStatus.Top = y + 4: lblStatus.Width = Me.Width - 460: lblStatus.Height = 18
    lblStatus.TextAlign = fmTextAlignRight: lblStatus.Font.Name = "Segoe UI": lblStatus.Font.Size = 9: lblStatus.Font.Bold = True
    RefreshList ""
    NewRecord
End Sub

Private Function AddButton(ByVal cap As String, ByVal tag As String, ByVal x As Single, ByVal y As Single, ByVal w As Single) As MSForms.CommandButton
    Dim b As MSForms.CommandButton, ev As clsEvt
    Set b = Me.Controls.Add("Forms.CommandButton.1", "b_" & tag)
    b.Caption = cap: b.Left = x: b.Top = y: b.Width = w: b.Height = 26
    b.Font.Name = "Segoe UI": b.Font.Size = 10: b.Font.Bold = True
    If tag = "save" Or tag = "ok" Then b.BackColor = RGB(15, 118, 110): b.ForeColor = RGB(255, 255, 255)
    Set ev = New clsEvt: Set ev.Btn = b: Set ev.Host = Me: ev.tag = tag: mEvts.Add ev
    Set AddButton = b
End Function

Private Sub FillCombo(ByVal c As Object, ByVal src As String)
    Dim t As ListObject, v As Variant, i As Long, nC As Long, onlyActive As Boolean, st As Long
    Set t = lo(src)
    If t Is Nothing Then Exit Sub
    If t.ListRows.Count = 0 Then Exit Sub
    v = t.DataBodyRange.Value
    nC = t.ListColumns.Count
    st = ColIdx(t, UI("ar13"))
    c.Clear
    For i = 1 To UBound(v, 1)
        c.AddItem CStr(v(i, 1))
        If nC > 1 Then c.List(c.ListCount - 1, 1) = CStr(v(i, 2))
    Next i
End Sub

Private Sub RefreshList(ByVal Q As String)
    Dim t As ListObject, v As Variant, i As Long, nm As Long, n As Long, shown As Long
    Set t = lo(mTable)
    lstRecords.Clear
    If t.ListRows.Count = 0 Then Exit Sub
    v = t.DataBodyRange.Value
    nm = IIf(t.ListColumns.Count >= 2, 2, 1)
    If mTable = "tbl_DailyLog" Then nm = 4
    Q = LCase$(Trim$(Q))
    For i = UBound(v, 1) To 1 Step -1
        If Len(Q) = 0 Or InStr(1, LCase$(CStr(v(i, 1)) & " " & CStr(v(i, nm)) & " " & CStr(v(i, IIf(t.ListColumns.Count >= 3, 3, 1)))), Q) > 0 Then
            lstRecords.AddItem CStr(v(i, 1))
            lstRecords.List(lstRecords.ListCount - 1, 1) = CStr(v(i, nm))
            lstRecords.List(lstRecords.ListCount - 1, 2) = IIf(mTable = "tbl_DailyLog", Format$(v(i, 2), "yyyy-mm-dd") & " " & v(i, IIf(t.ListColumns.Count >= 5, 5, 1)), CStr(v(i, IIf(t.ListColumns.Count >= 3, 3, 1))))
            shown = shown + 1
            If shown >= 400 Then Exit For
        End If
    Next i
End Sub

Public Sub OnSearch()
    RefreshList txtSearch.text
End Sub

Public Sub OnListPick()
    If lstRecords.ListIndex < 0 Then Exit Sub
    LoadRecord lstRecords.List(lstRecords.ListIndex, 0)
End Sub

Public Sub OnComboChange(ByVal header As String)
    ' Daily log: day type drives project/OT fields
    If mTable = "tbl_DailyLog" And header = UI("ar14") Then
        Dim isWork As Boolean
        isWork = (DayTypeIsWork(mCtls(UI("ar14")).Value))
        mCtls(UI("ar15")).Enabled = isWork
        mCtls(UI("ar16")).Enabled = isWork
        If Not isWork Then mCtls(UI("ar15")).Value = "": mCtls(UI("ar16")).Value = "0"
    End If
End Sub

Public Sub OnButton(ByVal tag As String)
    On Error GoTo fail
    Select Case tag
        Case "ok": Answer = True: Me.Hide
        Case "cancel": Answer = False: Me.Hide
        Case "close": Me.Hide
        Case "new": NewRecord
        Case "save": BeginEdit: SaveRecord: EndEdit
        Case "delete": BeginEdit: DeleteRecord: EndEdit
    End Select
    Exit Sub
fail:
    EndEdit
    Status "Error " & Err.Number & ": " & Err.Description, True
End Sub

Private Sub NewRecord()
    Dim c As Object
    mCurRow = 0: DisarmDelete
    For Each c In mCtls
        c.Value = ""
    Next c
    mCtls(1).Value = NextKey(lo(mTable))
    If mTable = "tbl_DailyLog" Then mCtls(UI("ar16")).Value = "0"
    Status "", False
End Sub

Private Sub LoadRecord(ByVal key As String)
    Dim t As ListObject, r As Long, k As Long, f As Variant, v As Variant, ci As Long
    Set t = lo(mTable)
    r = FindRow(t, key)
    If r = 0 Then Exit Sub
    mCurRow = r: DisarmDelete
    For k = 1 To mFields.Count
        f = mFields(k)
        ci = ColIdx(t, CStr(f(0)))
        v = t.DataBodyRange(r, ci).Value
        If f(4) = "date" And IsDate(v) And Not IsEmpty(v) Then
            mCtls(k).Value = Format$(v, "yyyy-mm-dd")
        Else
            mCtls(k).Value = CStr(v)
        End If
    Next k
    If mTable = "tbl_DailyLog" Then OnComboChange UI("ar14")
    Status "", False
End Sub

Private Function Validate() As Boolean
    Dim k As Long, f As Variant, s As String, msg As String, d As Date
    For k = 1 To mFields.Count
        f = mFields(k)
        s = Trim$(CStr(mCtls(k).Value))
        If f(3) = 1 And Len(s) = 0 Then
            If Not (mTable = "tbl_DailyLog" And f(0) = UI("ar15")) Then Status UI("msgRequired") & f(0), True: mCtls(k).SetFocus: Exit Function
        End If
        msg = CheckKind(CStr(f(4)), s)
        If Len(msg) > 0 Then Status UI(msg) & f(0), True: mCtls(k).SetFocus: Exit Function
        If (f(4) = "list") And Len(s) > 0 Then
            If Not InList(mCtls(k), s) Then Status UI("msgNotInList") & f(0), True: mCtls(k).SetFocus: Exit Function
        End If
    Next k
    ' table-specific rules
    Select Case mTable
        Case "tbl_DailyLog"
            Dim isWork As Boolean
            ParseDate CStr(mCtls(UI("ar17")).Value), d
            If IsMonthClosed(YM(d)) Then Status UI("msgClosed") & YM(d), True: Exit Function
            isWork = DayTypeIsWork(mCtls(UI("ar14")).Value)
            If isWork And Len(mCtls(UI("ar15")).Value) = 0 Then Status UI("msgNeedCC"), True: Exit Function
            If Not isWork And Len(mCtls(UI("ar15")).Value) > 0 Then Status UI("msgNoCCForStatus"), True: Exit Function
            If Not isWork And Val(mCtls(UI("ar16")).Value) > 0 Then Status UI("msgNeedOT"), True: Exit Function
            If DailyDuplicate(CStr(mCtls(UI("ar18")).Value), d) Then Status UI("msgDupDay"), True: Exit Function
        Case "tbl_Adjustments"
            If IsMonthClosed(CStr(mCtls(UI("ar19")).Value)) Then Status UI("msgClosed") & mCtls(UI("ar19")).Value, True: Exit Function
        Case "tbl_Loans"
            If mCurRow > 0 Then
                If lo(mTable).DataBodyRange(mCurRow, ColIdx(lo(mTable), UI("ar20"))).Value > 0 Then Status UI("msgLoanPaid"), True: Exit Function
            End If
    End Select
    Validate = True
End Function

Private Function InList(ByVal c As Object, ByVal s As String) As Boolean
    Dim i As Long
    For i = 0 To c.ListCount - 1
        If CStr(c.List(i, 0)) = s Then InList = True: Exit Function
    Next i
End Function

Private Function DayTypeIsWork(ByVal s As String) As Boolean
    Dim t As ListObject, r As Long
    Set t = lo("tbl_DayTypes")
    r = FindRow(t, s)
    If r > 0 Then DayTypeIsWork = (t.DataBodyRange(r, 3).Value = 1)
End Function

Private Function DailyDuplicate(ByVal wc As String, ByVal d As Date) As Boolean
    Dim t As ListObject, v As Variant, i As Long, myKey As String
    Set t = lo("tbl_DailyLog")
    If t.ListRows.Count = 0 Then Exit Function
    v = t.DataBodyRange.Value
    myKey = CStr(mCtls(1).Value)
    For i = 1 To UBound(v, 1)
        If CStr(v(i, 4)) = wc Then
            If CLng(v(i, 2)) = CLng(d) And CStr(v(i, 1)) <> myKey Then DailyDuplicate = True: Exit Function
        End If
    Next i
End Function

Private Sub SaveRecord()
    Dim t As ListObject, r As Long, k As Long, f As Variant, s As String, ci As Long, isNew As Boolean, d As Date, changes As String, oldV As String
    If Not Validate() Then Exit Sub
    Set t = lo(mTable)
    isNew = (mCurRow = 0)
    If isNew Then
        If KeyExists(mTable, mCtls(1).Value) Then Status UI("msgDup") & mCtls(1).Value, True: Exit Sub
        t.ListRows.Add
        r = t.ListRows.Count
    Else
        r = mCurRow
    End If
    For k = 1 To mFields.Count
        f = mFields(k)
        ci = ColIdx(t, CStr(f(0)))
        s = Trim$(CStr(mCtls(k).Value))
        oldV = CStr(t.DataBodyRange(r, ci).Value)
        Select Case f(4)
            Case "date": If ParseDate(s, d) Then t.DataBodyRange(r, ci).Value = d: t.DataBodyRange(r, ci).NumberFormat = "yyyy-mm-dd" Else t.DataBodyRange(r, ci).ClearContents
            Case "money", "money+", "num", "int+", "ot": If Len(s) > 0 Then t.DataBodyRange(r, ci).Value = CDbl(s) Else t.DataBodyRange(r, ci).Value = 0
            Case "month": t.DataBodyRange(r, ci).NumberFormat = "@": t.DataBodyRange(r, ci).Value = s
            Case Else: If Len(s) > 0 Then t.DataBodyRange(r, ci).Value = s Else t.DataBodyRange(r, ci).ClearContents
        End Select
        If Not isNew And oldV <> CStr(t.DataBodyRange(r, ci).Value) Then changes = changes & f(0) & ": " & oldV & " > " & t.DataBodyRange(r, ci).Value & " | "
    Next k
    If mTable = "tbl_DailyLog" Then
        ParseDate CStr(mCtls(UI("ar17")).Value), d
        t.DataBodyRange(r, ColIdx(t, UI("ar19"))).Value = YM(d)
        t.DataBodyRange(r, ColIdx(t, UI("ar21"))).Value = "Excel"
        t.DataBodyRange(r, ColIdx(t, UI("ar22"))).Value = Now
        t.DataBodyRange(r, ColIdx(t, UI("ar23"))).Value = WorkerSup(CStr(mCtls(UI("ar18")).Value))
    End If
    Audit mTable, IIf(isNew, "Add", "Edit"), CStr(mCtls(1).Value), IIf(isNew, "new record", changes)
    mCurRow = r
    RefreshList txtSearch.text
    Status UI("msgSaved"), False
End Sub

Private Function WorkerSup(ByVal wc As String) As String
    Dim t As ListObject, r As Long
    Set t = lo("tbl_Workers"): r = FindRow(t, wc)
    If r > 0 Then WorkerSup = CStr(t.DataBodyRange(r, ColIdx(t, UI("ar23"))).Value)
End Function

Private Sub DeleteRecord()
    Dim t As ListObject, key As String, used As String, d As Date
    If mCurRow = 0 Then Exit Sub
    Set t = lo(mTable)
    key = CStr(mCtls(1).Value)
    Select Case mTable
        Case "tbl_Workers"
            If CountIn("tbl_DailyLog", UI("ar18"), key) > 0 Then used = UI("tblDaily")
            If CountIn("tbl_Loans", UI("ar18"), key) > 0 Then used = UI("tblLoans")
        Case "tbl_CostCenters"
            If CountIn("tbl_DailyLog", UI("ar15"), key) > 0 Then used = UI("tblDaily")
        Case "tbl_Supervisors"
            If CountIn("tbl_Workers", UI("ar23"), key) > 0 Then used = UI("tblWorkers")
        Case "tbl_DailyLog"
            ParseDate CStr(mCtls(UI("ar17")).Value), d
            If IsMonthClosed(YM(d)) Then Status UI("msgClosed") & YM(d), True: Exit Sub
        Case "tbl_Adjustments"
            If IsMonthClosed(CStr(mCtls(UI("ar19")).Value)) Then Status UI("msgClosed") & mCtls(UI("ar19")).Value, True: Exit Sub
        Case "tbl_Loans"
            If t.DataBodyRange(mCurRow, ColIdx(t, UI("ar20"))).Value > 0 Then Status UI("msgLoanPaid"), True: Exit Sub
    End Select
    If Len(used) > 0 Then Status UI("msgUsed") & used, True: Exit Sub
    If Not mDelArmed Then
        mDelArmed = True: btnDel.Caption = UI("btnConfirmDel"): btnDel.BackColor = RGB(185, 28, 28): btnDel.ForeColor = RGB(255, 255, 255)
        Status UI("msgConfirmDel"), True
        Exit Sub
    End If
    t.ListRows(mCurRow).Delete
    Audit mTable, "Delete", key, ""
    RefreshList txtSearch.text
    NewRecord
    Status UI("msgDeleted"), False
End Sub

Private Sub DisarmDelete()
    mDelArmed = False
    If Not btnDel Is Nothing Then btnDel.Caption = UI("btnDelete"): btnDel.BackColor = &H8000000F: btnDel.ForeColor = &H80000012
End Sub

Private Sub Status(ByVal msg As String, ByVal isErr As Boolean)
    lblStatus.Caption = msg
    lblStatus.ForeColor = IIf(isErr, RGB(185, 28, 28), RGB(15, 118, 110))
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub

Private Sub UserForm_Activate()
    Dim h As LongPtr
    If Len(mTitle) = 0 Then Exit Sub
    Me.Caption = "frmHost_tmp"
    h = FindWindowA("ThunderDFrame", "frmHost_tmp")
    If h <> 0 Then DefWindowProcW h, &HC, 0, StrPtr(mTitle) Else Me.Caption = mTitle
End Sub


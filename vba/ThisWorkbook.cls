VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Workbook_Open()
    ' UserInterfaceOnly protection is not saved with the file, so re-apply it on open
    ProtectAll
    shHome.Activate
End Sub


' Dashboards always fill the window width
Private Sub Workbook_SheetActivate(ByVal sh As Object)
    If TypeName(sh) = "Worksheet" Then If IsDash(sh) Then FitDash sh
End Sub

Private Sub Workbook_WindowResize(ByVal Wn As Window)
    If TypeName(ActiveSheet) = "Worksheet" Then If IsDash(ActiveSheet) Then FitDash ActiveSheet
End Sub

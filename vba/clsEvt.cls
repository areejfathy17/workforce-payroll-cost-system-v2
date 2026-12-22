VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsEvt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Routes events of runtime-created controls back to the host form
Public WithEvents Btn As MSForms.CommandButton
Attribute Btn.VB_VarHelpID = -1
Public WithEvents Lst As MSForms.ListBox
Attribute Lst.VB_VarHelpID = -1
Public WithEvents txt As MSForms.TextBox
Attribute txt.VB_VarHelpID = -1
Public WithEvents Cmb As MSForms.ComboBox
Attribute Cmb.VB_VarHelpID = -1
Public Host As Object
Public tag As String

Private Sub Btn_Click()
    Host.OnButton tag
End Sub

Private Sub Lst_Click()
    Host.OnListPick
End Sub

Private Sub Txt_Change()
    If tag = "search" Then Host.OnSearch
End Sub

Private Sub Cmb_Change()
    Host.OnComboChange tag
End Sub

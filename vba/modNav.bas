Attribute VB_Name = "modNav"
Option Explicit

Private Sub OpenForm(ByVal formName As String)
    Dim f As Object
    Set f = New frmHost
    f.Setup formName
    f.Show
    Unload f
End Sub

Public Sub Nav_Workers(): OpenForm "Worker": End Sub
Public Sub Nav_Projects(): OpenForm "Project": End Sub
Public Sub Nav_Supervisors(): OpenForm "Supervisor": End Sub
Public Sub Nav_Loans(): OpenForm "Loan": End Sub
Public Sub Nav_Adjust(): OpenForm "Adjust": End Sub
Public Sub Nav_Daily(): OpenForm "Daily": End Sub
Public Sub Nav_Slip(): shSlip.Activate: End Sub
Public Sub Nav_Audit(): shAudit.Activate: End Sub
Public Sub Nav_Errors(): shErrors.Activate: End Sub
Public Sub Nav_Home(): shHome.Activate: End Sub

Public Sub Nav_Import()
    RunWrite "import"
End Sub

Public Sub Nav_Payroll()
    RunWrite "payroll"
    shPayroll.Activate
End Sub

Public Sub Nav_Close()
    RunWrite "close"
End Sub

Private Sub RunWrite(ByVal what As String)
    On Error GoTo fail
    BeginEdit
    Select Case what
        Case "import": RefreshAndImport
        Case "payroll": CalcPayroll
        Case "close": CloseMonth
    End Select
    EndEdit
    Exit Sub
fail:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = False
    EndEdit
    Ask "Error " & Err.Number & ": " & Err.Description
End Sub


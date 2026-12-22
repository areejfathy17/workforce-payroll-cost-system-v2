Attribute VB_Name = "modSetup"
Option Explicit
' One-time setup: home buttons, back buttons, protection.

Public Sub SetupApp()
    Dim items As Variant, i As Long, x As Single, y As Single, shp As Shape, ws As Worksheet
    UnprotectAll
    For Each shp In shHome.Shapes
        shp.Delete
    Next shp
    items = Array( _
        Array("navWorkers", "Nav_Workers", 1), Array("navProjects", "Nav_Projects", 1), Array("navSupervisors", "Nav_Supervisors", 1), _
        Array("navDaily", "Nav_Daily", 2), Array("navImport", "Nav_Import", 2), Array("navErrors", "Nav_Errors", 2), _
        Array("navLoans", "Nav_Loans", 3), Array("navAdjust", "Nav_Adjust", 3), Array("navPayroll", "Nav_Payroll", 3), _
        Array("navClose", "Nav_Close", 4), Array("navSlip", "Nav_Slip", 4), Array("navAudit", "Nav_Audit", 4))
    Dim groupCap As Variant: groupCap = Array("grpData", "grpDaily", "grpPay", "grpReports")
    Dim colors As Variant: colors = Array(RGB(31, 58, 95), RGB(15, 118, 110), RGB(180, 83, 9), RGB(71, 85, 105))
    For i = 0 To 3
        Set shp = shHome.Shapes.AddTextbox(msoTextOrientationHorizontal, 0, 0, 200, 22)
        shp.Left = shHome.Range("B6").Left + i * 215: shp.Top = shHome.Range("B6").Top
        shp.TextFrame2.TextRange.text = UI(groupCap(i))
        shp.TextFrame2.TextRange.Font.Bold = msoTrue: shp.TextFrame2.TextRange.Font.Size = 12
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = colors(i)
        shp.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        shp.Line.Visible = msoFalse: shp.Fill.Visible = msoFalse
    Next i
    Dim cnt(1 To 4) As Long
    For i = 0 To UBound(items)
        Dim G As Long: G = items(i)(2)
        x = shHome.Range("B6").Left + (G - 1) * 215
        y = shHome.Range("B6").Top + 30 + cnt(G) * 52
        cnt(G) = cnt(G) + 1
        Set shp = shHome.Shapes.AddShape(msoShapeRoundedRectangle, x, y, 200, 42)
        shp.Name = items(i)(0)
        shp.Fill.ForeColor.RGB = colors(G - 1): shp.Line.Visible = msoFalse
        shp.Adjustments(1) = 0.18
        With shp.TextFrame2
            .TextRange.text = UI(items(i)(0))
            .TextRange.Font.Size = 12: .TextRange.Font.Bold = msoTrue: .TextRange.Font.Name = "Segoe UI"
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter: .VerticalAnchor = msoAnchorMiddle
        End With
        shp.OnAction = items(i)(1)
    Next i
    ' current month box
    shHome.Range("B4").Value = UI("lblMonth")
    shHome.Range("C4").Formula = "=CurrentMonth"
    shHome.Range("B4:C4").Font.Bold = True
    ' back button on every data sheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.CodeName <> "shHome" And ws.CodeName <> "shSpec" Then
            For Each shp In ws.Shapes
                If shp.Name = "btnHome" Then shp.Delete
            Next shp
            Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("A1").Left + 2, 2, 90, 22)
            shp.Name = "btnHome"
            shp.Fill.ForeColor.RGB = RGB(15, 118, 110): shp.Line.Visible = msoFalse
            shp.TextFrame2.TextRange.text = UI("btnHome")
            shp.TextFrame2.TextRange.Font.Size = 10: shp.TextFrame2.TextRange.Font.Bold = msoTrue
            shp.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter: shp.TextFrame2.VerticalAnchor = msoAnchorMiddle
            shp.OnAction = "Nav_Home"
            shp.Placement = xlFreeFloating
        End If
    Next ws
    ProtectAll
    shHome.Activate
End Sub

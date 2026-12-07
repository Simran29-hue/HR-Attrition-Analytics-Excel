Attribute VB_Name = "Module3"
Sub HighlightRiskEmployees()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim riskCol As String
    Dim highCount As Integer
    
    riskCol = "G"  ' change this to match your Risk_Flag column
    Set ws = Sheets("Risk_Report")
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    highCount = 0
    
    For i = 2 To lastRow  ' pivot data usually starts around row 4-5, adjust if needed
        Select Case ws.Range(riskCol & i).Value
            Case "High Risk"
                ws.Rows(i).Interior.Color = RGB(255, 205, 205)
                highCount = highCount + 1
            Case "Medium Risk"
                ws.Rows(i).Interior.Color = RGB(255, 230, 200)
            Case "Low Risk"
                ws.Rows(i).Interior.Color = RGB(215, 245, 225)
        End Select
    Next i
    
    MsgBox highCount & " High Risk employees highlighted in red.", vbInformation, "Risk Scan Complete"
End Sub

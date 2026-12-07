Attribute VB_Name = "Module2"
Sub EmployeeLookup()
    Dim empID As String
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim found As Boolean
    
    Set ws = Sheets("Risk_Report")
    empID = InputBox("Enter Employee Number to look up:", "Employee Risk Lookup")
    
    If empID = "" Then Exit Sub
    
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    found = False
    
    For i = 2 To lastRow
        If ws.Range("A" & i).Value = empID Then
            MsgBox "Employee: " & empID & vbCrLf & _
                   "Department: " & ws.Range("B" & i).Value & vbCrLf & _
                   "Job Role: " & ws.Range("C" & i).Value & vbCrLf & _
                   "Age: " & ws.Range("D" & i).Value & vbCrLf & _
                   "Monthly Income: " & ws.Range("E" & i).Value & vbCrLf & _
                   "OverTime: " & ws.Range("F" & i).Value & vbCrLf & _
                   "Risk Level: " & ws.Range("G" & i).Value, _
                   vbInformation, "Employee Profile"
            found = True
            Exit For
        End If
    Next i
    
    If Not found Then
        MsgBox "Employee Number " & empID & " not found.", vbExclamation, "Not Found"
    End If
End Sub


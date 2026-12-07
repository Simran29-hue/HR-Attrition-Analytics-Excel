Attribute VB_Name = "Module1"
Sub RefreshAllData()
    ThisWorkbook.RefreshAll
    MsgBox "All data refreshed successfully!", vbInformation, "Refresh Complete"
End Sub

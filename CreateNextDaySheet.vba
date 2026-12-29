Sub CreateNextDaySheet()
    Dim prevSheet As Worksheet
    Dim newSheet As Worksheet
    Dim newName As String
    Dim sheetExists As Boolean
    Dim ws As Worksheet
    Dim lastCol As Long, c As Long
    Dim lastRow As Long
    Dim colTotalSales As Long, colOpStock As Long
    Dim colTotalStockIn As Long, colBalance As Long
    Dim hVal As String
    
    ' 1. Identify yesterday's sheet (the last tab in the workbook)
    Set prevSheet = ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)
    
    ' 2. Prompt for the new sheet's name
    newName = InputBox("Enter sheet name for the new day (e.g., OCT20):", "Create Next Daily Sheet")
    newName = Trim(newName)
    If newName = "" Then Exit Sub
    
    ' 3. Safely check if the name already exists
    sheetExists = False
    For Each ws In ThisWorkbook.Worksheets
        If UCase(ws.Name) = UCase(newName) Then
            sheetExists = True
            Exit For
        End If
    Next ws
    
    If sheetExists Then
        MsgBox "A sheet named '" & newName & "' already exists. Please choose a different name.", vbExclamation, "Duplicate Name"
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    
    ' 4. Duplicate yesterday's sheet to the very end
    prevSheet.Copy After:=prevSheet
    Set newSheet = ActiveSheet
    newSheet.Name = newName
    
    ' 5. Dynamically detect the last row of books in Column B (Row 68)
    lastRow = newSheet.Cells(newSheet.Rows.Count, 2).End(xlUp).Row
    If lastRow < 56 Then lastRow = 56
    
    ' 6. Dynamically locate key header columns in Row 4
    lastCol = newSheet.Cells(4, newSheet.Columns.Count).End(xlToLeft).Column
    colTotalSales = 0
    colOpStock = 0
    colTotalStockIn = 0
    colBalance = 0
    
    For c = 1 To lastCol
        hVal = UCase(Trim(newSheet.Cells(4, c).Value))
        If hVal Like "OP*STOCK*" Then colOpStock = c
        If hVal = "TOTAL" And colOpStock = 0 Then colTotalSales = c
        If hVal Like "TOTAL*STOCK*IN*" Then colTotalStockIn = c
        If hVal Like "BALANCE*" Then colBalance = c
    Next c
    
    ' Fallback defaults matching your current sheet structure
    If colOpStock = 0 Then colOpStock = 20           ' Default Col T
    If colBalance = 0 Then colBalance = 29           ' Default Col AC
    If colTotalSales = 0 Then colTotalSales = 17     ' Default Col Q
    If colTotalStockIn = 0 Then colTotalStockIn = 28 ' Default Col AB
    
    ' 7. Transfer Closing Balance into Opening Stock down to lastRow (skips empty divider cleanly)
    newSheet.Range(newSheet.Cells(5, colOpStock), newSheet.Cells(lastRow, colOpStock)).Value = _
        prevSheet.Range(prevSheet.Cells(5, colBalance), prevSheet.Cells(lastRow, colBalance)).Value
    
    ' 8. Clear Customer Columns (Headers + entries down to lastRow)
    If colTotalSales > 3 Then
        newSheet.Range(newSheet.Cells(4, 3), newSheet.Cells(4, colTotalSales - 1)).ClearContents
        newSheet.Range(newSheet.Cells(5, 3), newSheet.Cells(lastRow, colTotalSales - 1)).ClearContents
    End If
    
    ' 9. Clear Stock In / Warehouse Columns (Headers + entries down to lastRow)
    If colTotalStockIn > (colOpStock + 1) Then
        newSheet.Range(newSheet.Cells(4, colOpStock + 1), newSheet.Cells(4, colTotalStockIn - 1)).ClearContents
        newSheet.Range(newSheet.Cells(5, colOpStock + 1), newSheet.Cells(lastRow, colTotalStockIn - 1)).ClearContents
    End If
    
    Application.ScreenUpdating = True
    
    MsgBox "Sheet '" & newSheet.Name & "' created successfully!" & vbCrLf & vbCrLf & _
           "• Opening Stock updated through row " & lastRow & " in Column " & Split(newSheet.Cells(1, colOpStock).Address, "$")(1) & vbCrLf & _
           "• Senior & Junior stock lines ready", vbInformation, "Ready"
End Sub


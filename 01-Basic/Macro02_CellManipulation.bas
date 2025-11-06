Attribute VB_Name = "Macro02_CellManipulation"
'===============================================================================
' MACRO 02: Basic Cell Manipulation
' Description: Reading from and writing to Excel cells
' Difficulty: Beginner
' Concepts: Range object, Cells property, Value property
'===============================================================================

Sub WriteToCells()
    ' Write values to specific cells using different methods

    ' Method 1: Using Range with cell address
    Range("A1").Value = "Product"
    Range("B1").Value = "Price"
    Range("C1").Value = "Quantity"

    ' Method 2: Using Cells(row, column)
    Cells(2, 1).Value = "Laptop"
    Cells(2, 2).Value = 899.99
    Cells(2, 3).Value = 5

    Cells(3, 1).Value = "Mouse"
    Cells(3, 2).Value = 24.99
    Cells(3, 3).Value = 15

    Cells(4, 1).Value = "Keyboard"
    Cells(4, 2).Value = 79.99
    Cells(4, 3).Value = 8

    MsgBox "Data written successfully!", vbInformation
End Sub

Sub ReadFromCells()
    ' Read values from cells and display them
    Dim product As String
    Dim price As Double
    Dim quantity As Integer
    Dim message As String

    ' Check if data exists
    If Range("A2").Value = "" Then
        MsgBox "No data found! Run WriteToCells first.", vbExclamation
        Exit Sub
    End If

    ' Read values from row 2
    product = Cells(2, 1).Value
    price = Cells(2, 2).Value
    quantity = Cells(2, 3).Value

    ' Build message
    message = "Product: " & product & vbNewLine & _
              "Price: $" & Format(price, "0.00") & vbNewLine & _
              "Quantity: " & quantity & vbNewLine & _
              "Total Value: $" & Format(price * quantity, "0.00")

    MsgBox message, vbInformation, "Product Information"
End Sub

Sub CalculateTotals()
    ' Calculate and display total value of inventory
    Dim lastRow As Long
    Dim i As Long
    Dim totalValue As Double

    ' Find last row with data
    lastRow = Cells(Rows.Count, 1).End(xlUp).Row

    ' Check if headers exist
    If lastRow < 2 Then
        MsgBox "No data found! Run WriteToCells first.", vbExclamation
        Exit Sub
    End If

    ' Add header for total column
    Cells(1, 4).Value = "Total"

    ' Calculate total for each row
    For i = 2 To lastRow
        Cells(i, 4).Value = Cells(i, 2).Value * Cells(i, 3).Value
        totalValue = totalValue + Cells(i, 4).Value
    Next i

    ' Display summary
    MsgBox "Calculations complete!" & vbNewLine & _
           "Total Inventory Value: $" & Format(totalValue, "#,##0.00"), _
           vbInformation, "Totals Calculated"
End Sub

Sub ClearData()
    ' Clear all data from the worksheet
    Dim response As VbMsgBoxResult

    response = MsgBox("Are you sure you want to clear all data?", _
                      vbYesNo + vbExclamation, "Confirm Clear")

    If response = vbYes Then
        Cells.Clear
        MsgBox "All data cleared!", vbInformation
    End If
End Sub

Attribute VB_Name = "Macro05_WorksheetNavigation"
'===============================================================================
' MACRO 05: Worksheet Navigation and Management
' Description: Working with multiple worksheets, adding, deleting, renaming
' Difficulty: Beginner
' Concepts: Worksheets collection, Add, Delete, Name property, Activate
'===============================================================================

Sub CreateNewWorksheets()
    ' Create multiple worksheets with specific names
    Dim wsNames As Variant
    Dim ws As Worksheet
    Dim wsName As Variant
    Dim wsExists As Boolean

    ' Array of worksheet names to create
    wsNames = Array("Sales", "Expenses", "Summary")

    ' Create each worksheet
    For Each wsName In wsNames
        wsExists = False

        ' Check if worksheet already exists
        For Each ws In ThisWorkbook.Worksheets
            If ws.Name = wsName Then
                wsExists = True
                Exit For
            End If
        Next ws

        ' Create worksheet if it doesn't exist
        If Not wsExists Then
            Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
            ws.Name = wsName

            ' Add a header to identify the sheet
            ws.Range("A1").Value = wsName & " Data"
            ws.Range("A1").Font.Bold = True
            ws.Range("A1").Font.Size = 14
        End If
    Next wsName

    MsgBox "Worksheets created: Sales, Expenses, Summary", vbInformation
End Sub

Sub NavigateBetweenSheets()
    ' Demonstrate navigating between worksheets
    Dim ws As Worksheet

    ' Check if required sheets exist
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Sales")
    On Error GoTo 0

    If ws Is Nothing Then
        MsgBox "Required worksheets not found! Run CreateNewWorksheets first.", vbExclamation
        Exit Sub
    End If

    ' Activate Sales sheet and add data
    ThisWorkbook.Worksheets("Sales").Activate
    Range("A2:B2").Value = Array("Product", "Revenue")
    Range("A3:B3").Value = Array("Widget A", 5000)
    MsgBox "Navigated to Sales sheet and added data", vbInformation

    ' Activate Expenses sheet and add data
    ThisWorkbook.Worksheets("Expenses").Activate
    Range("A2:B2").Value = Array("Category", "Amount")
    Range("A3:B3").Value = Array("Rent", 2000)
    MsgBox "Navigated to Expenses sheet and added data", vbInformation

    ' Activate Summary sheet
    ThisWorkbook.Worksheets("Summary").Activate
    MsgBox "Now on Summary sheet", vbInformation
End Sub

Sub CopyDataBetweenSheets()
    ' Copy data from Sales to Summary
    Dim wsSales As Worksheet
    Dim wsSummary As Worksheet

    On Error Resume Next
    Set wsSales = ThisWorkbook.Worksheets("Sales")
    Set wsSummary = ThisWorkbook.Worksheets("Summary")
    On Error GoTo 0

    If wsSales Is Nothing Or wsSummary Is Nothing Then
        MsgBox "Required worksheets not found! Run CreateNewWorksheets first.", vbExclamation
        Exit Sub
    End If

    ' Clear Summary sheet
    wsSummary.Cells.Clear

    ' Create summary header
    wsSummary.Range("A1").Value = "Summary Report"
    wsSummary.Range("A1").Font.Bold = True
    wsSummary.Range("A1").Font.Size = 14

    ' Copy from Sales
    wsSummary.Range("A3").Value = "Sales Summary:"
    wsSummary.Range("A3").Font.Bold = True
    wsSales.Range("A2:B3").Copy Destination:=wsSummary.Range("A4")

    ' Copy from Expenses
    wsSummary.Range("A7").Value = "Expenses Summary:"
    wsSummary.Range("A7").Font.Bold = True
    ThisWorkbook.Worksheets("Expenses").Range("A2:B3").Copy Destination:=wsSummary.Range("A8")

    ' Calculate net
    wsSummary.Range("A11").Value = "Net Income:"
    wsSummary.Range("A11").Font.Bold = True
    wsSummary.Range("B11").Formula = "=B5-B9"
    wsSummary.Range("B11").Font.Bold = True

    wsSummary.Columns("A:B").AutoFit
    wsSummary.Activate

    MsgBox "Data copied to Summary sheet!", vbInformation
End Sub

Sub LoopThroughAllSheets()
    ' Loop through all worksheets and display information
    Dim ws As Worksheet
    Dim info As String
    Dim sheetCount As Integer

    info = "Workbook: " & ThisWorkbook.Name & vbNewLine & vbNewLine
    sheetCount = ThisWorkbook.Worksheets.Count
    info = info & "Total Sheets: " & sheetCount & vbNewLine & vbNewLine

    ' List all sheet names
    info = info & "Sheet Names:" & vbNewLine
    For Each ws In ThisWorkbook.Worksheets
        info = info & "  - " & ws.Name & " (Index: " & ws.Index & ")" & vbNewLine
    Next ws

    MsgBox info, vbInformation, "Worksheet Information"
End Sub

Sub RenameCurrentSheet()
    ' Rename the active worksheet
    Dim newName As String
    Dim ws As Worksheet
    Dim nameExists As Boolean

    newName = InputBox("Enter new name for the current sheet:", "Rename Sheet", ActiveSheet.Name)

    If newName = "" Then
        Exit Sub ' User cancelled
    End If

    ' Check if name already exists
    nameExists = False
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = newName And ws.Name <> ActiveSheet.Name Then
            nameExists = True
            Exit For
        End If
    Next ws

    If nameExists Then
        MsgBox "A sheet with that name already exists!", vbExclamation
    Else
        ActiveSheet.Name = newName
        MsgBox "Sheet renamed to: " & newName, vbInformation
    End If
End Sub

Sub DeleteUnusedSheets()
    ' Delete sheets with confirmation
    Dim ws As Worksheet
    Dim sheetsToDelete As Variant
    Dim sheetName As Variant
    Dim response As VbMsgBoxResult

    sheetsToDelete = Array("Sales", "Expenses", "Summary")

    response = MsgBox("This will delete Sales, Expenses, and Summary sheets. Continue?", _
                      vbYesNo + vbExclamation, "Confirm Delete")

    If response = vbYes Then
        Application.DisplayAlerts = False ' Suppress Excel's delete confirmation

        For Each sheetName In sheetsToDelete
            On Error Resume Next
            ThisWorkbook.Worksheets(CStr(sheetName)).Delete
            On Error GoTo 0
        Next sheetName

        Application.DisplayAlerts = True
        MsgBox "Sheets deleted successfully!", vbInformation
    End If
End Sub

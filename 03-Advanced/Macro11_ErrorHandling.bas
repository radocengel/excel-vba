Attribute VB_Name = "Macro11_ErrorHandling"
'===============================================================================
' MACRO 11: Advanced Error Handling and Logging
' Description: Comprehensive error handling, logging, and debugging techniques
' Difficulty: Advanced
' Concepts: On Error, Err object, error logging, custom error handlers
'===============================================================================

Sub BasicErrorHandling()
    ' Demonstrate basic error handling
    On Error GoTo ErrorHandler

    Dim result As Double
    Dim userInput As String

    userInput = InputBox("Enter a number to divide 100 by:", "Division Test")

    ' This might cause a division by zero error
    result = 100 / CDbl(userInput)

    MsgBox "Result: " & result, vbInformation

    Exit Sub

ErrorHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Error Occurred"
End Sub

Sub ErrorHandlingWithResume()
    ' Error handling with Resume Next
    Dim cell As Range
    Dim successCount As Long
    Dim errorCount As Long

    ' Create sample data (mix of numbers and text)
    Range("A1:A10").Value = Application.Transpose(Array(100, 200, "text", 300, "error", 400, 500, "bad", 600, 700))

    Range("B1").Value = "Double Value"
    Range("B1").Font.Bold = True

    On Error Resume Next ' Continue even if error occurs

    For Each cell In Range("A1:A10")
        ' Try to double the value
        Cells(cell.Row, 2).Value = cell.Value * 2

        ' Check if error occurred
        If Err.Number <> 0 Then
            Cells(cell.Row, 2).Value = "ERROR"
            Cells(cell.Row, 2).Interior.Color = RGB(255, 199, 206)
            errorCount = errorCount + 1
            Err.Clear ' Clear the error
        Else
            successCount = successCount + 1
        End If
    Next cell

    On Error GoTo 0 ' Turn off error handling

    Columns("A:B").AutoFit

    MsgBox "Processing complete!" & vbNewLine & _
           "Success: " & successCount & vbNewLine & _
           "Errors: " & errorCount, vbInformation
End Sub

Sub LogErrorToFile()
    ' Log errors to a text file
    On Error GoTo ErrorHandler

    Dim fso As Object
    Dim logFile As Object
    Dim logPath As String

    ' Intentionally cause an error for demonstration
    Dim result As Double
    result = 1 / 0 ' Division by zero

    Exit Sub

ErrorHandler:
    ' Create log file path
    logPath = Environ("USERPROFILE") & "\Desktop\VBA_Error_Log.txt"

    ' Create FileSystemObject
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' Open or create log file (append mode)
    If fso.FileExists(logPath) Then
        Set logFile = fso.OpenTextFile(logPath, 8) ' 8 = ForAppending
    Else
        Set logFile = fso.CreateTextFile(logPath, True)
    End If

    ' Write error details
    logFile.WriteLine "=========================================="
    logFile.WriteLine "Error Log Entry"
    logFile.WriteLine "Date/Time: " & Now
    logFile.WriteLine "Procedure: LogErrorToFile"
    logFile.WriteLine "Error Number: " & Err.Number
    logFile.WriteLine "Error Description: " & Err.Description
    logFile.WriteLine "Error Source: " & Err.Source
    logFile.WriteLine "=========================================="
    logFile.WriteLine ""

    logFile.Close

    MsgBox "Error logged to file:" & vbNewLine & logPath & vbNewLine & vbNewLine & _
           "Error " & Err.Number & ": " & Err.Description, vbExclamation
End Sub

Sub CustomErrorHandler()
    ' Comprehensive error handler with specific error handling
    On Error GoTo ErrorHandler

    Dim ws As Worksheet
    Dim fileName As String

    fileName = InputBox("Enter worksheet name to activate:", "Worksheet Test")

    ' This might cause error if worksheet doesn't exist
    Set ws = ThisWorkbook.Worksheets(fileName)
    ws.Activate

    MsgBox "Successfully activated: " & fileName, vbInformation

    Exit Sub

ErrorHandler:
    Select Case Err.Number
        Case 9 ' Subscript out of range
            MsgBox "Worksheet '" & fileName & "' does not exist!", vbExclamation, "Worksheet Not Found"

        Case 1004 ' Application-defined or object-defined error
            MsgBox "Cannot activate worksheet. Error: " & Err.Description, vbCritical

        Case Else
            ' Generic error handler
            MsgBox "Unexpected error:" & vbNewLine & _
                   "Error " & Err.Number & ": " & Err.Description, _
                   vbCritical, "Error"
    End Select
End Sub

Sub ErrorHandlingBestPractices()
    ' Demonstrates best practices for error handling
    On Error GoTo ErrorHandler

    ' Declare all variables at the top
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim cellValue As Variant
    Dim errorLog As String

    ' Create sample data
    Set ws = ActiveSheet
    ws.Cells.Clear

    ws.Range("A1").Value = "Data"
    ws.Range("A1").Font.Bold = True

    ws.Range("A2:A6").Value = Application.Transpose(Array(100, 200, "Invalid", 300, 400))

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    ' Process each cell
    For i = 2 To lastRow
        On Error Resume Next ' Handle errors for individual operations

        cellValue = ws.Cells(i, 1).Value

        ' Try to perform calculation
        ws.Cells(i, 2).Value = cellValue * 1.1

        ' Check for error
        If Err.Number <> 0 Then
            ws.Cells(i, 2).Value = "N/A"
            ws.Cells(i, 2).Interior.Color = RGB(255, 217, 102)
            errorLog = errorLog & "Row " & i & ": " & Err.Description & vbNewLine
            Err.Clear
        End If

        On Error GoTo ErrorHandler ' Re-enable main error handler
    Next i

    ws.Columns("A:B").AutoFit

    If errorLog <> "" Then
        MsgBox "Processing complete with errors:" & vbNewLine & vbNewLine & errorLog, vbExclamation
    Else
        MsgBox "Processing complete successfully!", vbInformation
    End If

    Exit Sub

ErrorHandler:
    MsgBox "Critical error in ErrorHandlingBestPractices:" & vbNewLine & _
           "Error " & Err.Number & ": " & Err.Description, vbCritical
    ' Clean up resources here if needed
End Sub

Function SafeDivision(numerator As Double, denominator As Double, Optional defaultValue As Double = 0) As Double
    ' Safe division function with error handling
    On Error GoTo ErrorHandler

    If denominator = 0 Then
        SafeDivision = defaultValue
    Else
        SafeDivision = numerator / denominator
    End If

    Exit Function

ErrorHandler:
    SafeDivision = defaultValue
End Function

Sub TestSafeDivision()
    ' Test the safe division function
    Range("A1:C1").Value = Array("Numerator", "Denominator", "Result")
    Range("A1:C1").Font.Bold = True

    Range("A2").Value = 100
    Range("B2").Value = 5
    Range("C2").Value = SafeDivision(100, 5)

    Range("A3").Value = 100
    Range("B3").Value = 0
    Range("C3").Value = SafeDivision(100, 0) ' Returns 0 (default)

    Range("A4").Value = 50
    Range("B4").Value = 2
    Range("C4").Value = SafeDivision(50, 2)

    Columns("A:C").AutoFit

    MsgBox "Safe division test complete! Note that division by zero returns 0.", vbInformation
End Sub

Sub DebugPrintExample()
    ' Use Debug.Print for debugging (view in Immediate Window with Ctrl+G)
    Dim i As Integer

    Debug.Print "=== Debug Output Example ==="
    Debug.Print "Timestamp: " & Now

    For i = 1 To 5
        Debug.Print "Iteration " & i & ": Value = " & (i * 10)
    Next i

    Debug.Print "=== End Debug Output ==="

    MsgBox "Debug information sent to Immediate Window." & vbNewLine & _
           "Press Ctrl+G in VBA Editor to view.", vbInformation
End Sub

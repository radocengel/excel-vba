Attribute VB_Name = "Macro06_DataValidation"
'===============================================================================
' MACRO 06: Data Validation and Cleaning
' Description: Validate user input, clean data, remove duplicates
' Difficulty: Intermediate
' Concepts: Data validation, error checking, data cleaning, duplicates
'===============================================================================

Sub ValidateEmailAddresses()
    ' Validate email addresses in column A
    Dim lastRow As Long
    Dim i As Long
    Dim email As String
    Dim validCount As Integer
    Dim invalidCount As Integer

    ' Create sample data if none exists
    If Range("A1").Value = "" Then
        Range("A1").Value = "Email Address"
        Range("A2:A7").Value = Application.Transpose(Array("john@example.com", _
            "invalid.email", "sarah@company.co.uk", "bad@", _
            "mike.davis@tech-company.com", "notanemail"))
        Range("A1").Font.Bold = True
    End If

    lastRow = Cells(Rows.Count, 1).End(xlUp).Row

    ' Add header for validation result
    Range("B1").Value = "Status"
    Range("B1").Font.Bold = True

    validCount = 0
    invalidCount = 0

    ' Validate each email
    For i = 2 To lastRow
        email = Trim(Cells(i, 1).Value)

        If IsValidEmail(email) Then
            Cells(i, 2).Value = "Valid"
            Cells(i, 2).Interior.Color = RGB(198, 239, 206) ' Light green
            validCount = validCount + 1
        Else
            Cells(i, 2).Value = "Invalid"
            Cells(i, 2).Interior.Color = RGB(255, 199, 206) ' Light red
            Cells(i, 2).Font.Bold = True
            invalidCount = invalidCount + 1
        End If
    Next i

    Columns("A:B").AutoFit

    MsgBox "Email validation complete!" & vbNewLine & _
           "Valid: " & validCount & vbNewLine & _
           "Invalid: " & invalidCount, vbInformation
End Sub

Function IsValidEmail(email As String) As Boolean
    ' Simple email validation function
    Dim atPos As Integer
    Dim dotPos As Integer

    IsValidEmail = False

    ' Check for @ symbol
    atPos = InStr(email, "@")
    If atPos <= 1 Then Exit Function

    ' Check for dot after @
    dotPos = InStr(atPos, email, ".")
    If dotPos <= atPos + 1 Then Exit Function

    ' Check that there's text after the last dot
    If dotPos >= Len(email) Then Exit Function

    IsValidEmail = True
End Function

Sub CleanPhoneNumbers()
    ' Clean and format phone numbers
    Dim lastRow As Long
    Dim i As Long
    Dim phone As String

    ' Create sample data
    Range("A1").Value = "Original Phone"
    Range("B1").Value = "Cleaned Phone"
    Range("A1:B1").Font.Bold = True

    Range("A2:A7").Value = Application.Transpose(Array("(555) 123-4567", _
        "555.123.4567", "5551234567", "555-123-4567", _
        "1-555-123-4567", "(555)123-4567"))

    lastRow = Cells(Rows.Count, 1).End(xlUp).Row

    ' Clean each phone number
    For i = 2 To lastRow
        phone = Cells(i, 1).Value
        Cells(i, 2).Value = FormatPhoneNumber(phone)
    Next i

    Columns("A:B").AutoFit

    MsgBox "Phone numbers cleaned and formatted!", vbInformation
End Sub

Function FormatPhoneNumber(phone As String) As String
    ' Remove all non-numeric characters and format as (XXX) XXX-XXXX
    Dim cleanPhone As String
    Dim i As Integer
    Dim char As String

    ' Extract only numbers
    For i = 1 To Len(phone)
        char = Mid(phone, i, 1)
        If IsNumeric(char) Then
            cleanPhone = cleanPhone & char
        End If
    Next i

    ' Remove leading 1 if present (country code)
    If Len(cleanPhone) = 11 And Left(cleanPhone, 1) = "1" Then
        cleanPhone = Right(cleanPhone, 10)
    End If

    ' Format as (XXX) XXX-XXXX
    If Len(cleanPhone) = 10 Then
        FormatPhoneNumber = "(" & Left(cleanPhone, 3) & ") " & _
                           Mid(cleanPhone, 4, 3) & "-" & _
                           Right(cleanPhone, 4)
    Else
        FormatPhoneNumber = "Invalid"
    End If
End Function

Sub RemoveDuplicates()
    ' Remove duplicate values from a list
    Dim lastRow As Long
    Dim i As Long
    Dim dict As Object
    Dim value As String
    Dim uniqueCount As Long
    Dim duplicateCount As Long

    ' Create dictionary (like a hash map)
    Set dict = CreateObject("Scripting.Dictionary")

    ' Create sample data with duplicates
    If Range("A1").Value = "" Then
        Range("A1").Value = "Customer Name"
        Range("A1").Font.Bold = True
        Range("A2:A10").Value = Application.Transpose(Array("John Smith", _
            "Sarah Johnson", "John Smith", "Mike Davis", "Sarah Johnson", _
            "Emily Brown", "Mike Davis", "John Smith", "Tom Wilson"))
    End If

    lastRow = Cells(Rows.Count, 1).End(xlUp).Row

    ' Find unique values
    For i = 2 To lastRow
        value = Cells(i, 1).Value
        If Not dict.Exists(value) Then
            dict.Add value, 1
        Else
            ' Mark duplicates in red
            Cells(i, 1).Interior.Color = RGB(255, 199, 206) ' Light red
        End If
    Next i

    uniqueCount = dict.Count
    duplicateCount = (lastRow - 1) - uniqueCount

    ' Write unique values to column C
    Range("C1").Value = "Unique Values"
    Range("C1").Font.Bold = True

    Dim row As Long
    row = 2
    Dim key As Variant
    For Each key In dict.Keys
        Cells(row, 3).Value = key
        row = row + 1
    Next key

    Columns("A:C").AutoFit

    MsgBox "Duplicates identified!" & vbNewLine & _
           "Total entries: " & (lastRow - 1) & vbNewLine & _
           "Unique values: " & uniqueCount & vbNewLine & _
           "Duplicates: " & duplicateCount & vbNewLine & vbNewLine & _
           "Duplicates are highlighted in red.", vbInformation
End Sub

Sub TrimAllCells()
    ' Remove leading/trailing spaces from all cells in selection
    Dim cell As Range
    Dim count As Long

    ' Create sample data with extra spaces
    If Selection.Cells.count = 1 Then
        Range("A1:A5").Value = Application.Transpose(Array("  John Smith  ", _
            "Sarah Johnson   ", "   Mike Davis", "  Emily Brown  ", "Tom Wilson"))
        Range("A1:A5").Select
    End If

    ' Trim each cell
    For Each cell In Selection
        If Not IsEmpty(cell.Value) Then
            cell.Value = Trim(cell.Value)
            count = count + 1
        End If
    Next cell

    MsgBox count & " cells trimmed!", vbInformation
End Sub

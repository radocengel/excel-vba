Attribute VB_Name = "Macro03_FormattingBasics"
'===============================================================================
' MACRO 03: Basic Cell Formatting
' Description: Apply colors, fonts, borders, and number formats
' Difficulty: Beginner
' Concepts: Font object, Interior property, Borders, NumberFormat
'===============================================================================

Sub FormatHeaders()
    ' Create and format a professional header row

    ' Set header text
    Range("A1:D1").Value = Array("Employee Name", "Department", "Salary", "Hire Date")

    ' Format header row
    With Range("A1:D1")
        .Font.Bold = True
        .Font.Size = 12
        .Font.Color = RGB(255, 255, 255) ' White text
        .Interior.Color = RGB(68, 114, 196) ' Blue background
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .RowHeight = 30
    End With

    ' Autofit columns
    Columns("A:D").AutoFit

    MsgBox "Headers formatted successfully!", vbInformation
End Sub

Sub AddSampleData()
    ' Add sample employee data
    Range("A2:D2").Value = Array("John Smith", "Sales", 55000, "01/15/2020")
    Range("A3:D3").Value = Array("Sarah Johnson", "Marketing", 62000, "03/22/2019")
    Range("A4:D4").Value = Array("Mike Davis", "IT", 75000, "07/10/2018")
    Range("A5:D5").Value = Array("Emily Brown", "HR", 58000, "11/05/2021")

    ' Format salary as currency
    Range("C2:C5").NumberFormat = "$#,##0"

    ' Format dates
    Range("D2:D5").NumberFormat = "mm/dd/yyyy"

    ' Center align department column
    Range("B2:B5").HorizontalAlignment = xlCenter

    MsgBox "Sample data added and formatted!", vbInformation
End Sub

Sub ApplyAlternatingRows()
    ' Apply alternating row colors for better readability
    Dim lastRow As Long
    Dim i As Long

    lastRow = Cells(Rows.Count, 1).End(xlUp).Row

    If lastRow < 2 Then
        MsgBox "No data found! Run FormatHeaders and AddSampleData first.", vbExclamation
        Exit Sub
    End If

    ' Apply alternating colors
    For i = 2 To lastRow
        If i Mod 2 = 0 Then
            ' Even rows - light gray
            Range("A" & i & ":D" & i).Interior.Color = RGB(242, 242, 242)
        Else
            ' Odd rows - white
            Range("A" & i & ":D" & i).Interior.Color = RGB(255, 255, 255)
        End If
    Next i

    MsgBox "Alternating row colors applied!", vbInformation
End Sub

Sub AddBorders()
    ' Add borders to the data range
    Dim lastRow As Long

    lastRow = Cells(Rows.Count, 1).End(xlUp).Row

    If lastRow < 1 Then
        MsgBox "No data found!", vbExclamation
        Exit Sub
    End If

    ' Apply borders to all cells
    With Range("A1:D" & lastRow)
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlInsideVertical).LineStyle = xlContinuous
        .Borders(xlInsideHorizontal).LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With

    ' Make outer borders thicker
    With Range("A1:D" & lastRow)
        .Borders(xlEdgeLeft).Weight = xlMedium
        .Borders(xlEdgeRight).Weight = xlMedium
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeBottom).Weight = xlMedium
    End With

    MsgBox "Borders added successfully!", vbInformation
End Sub

Sub CompleteTableFormat()
    ' Run all formatting macros in sequence
    Application.ScreenUpdating = False ' Speed up execution

    Cells.Clear ' Clear any existing data
    FormatHeaders
    AddSampleData
    ApplyAlternatingRows
    AddBorders

    ' Adjust column widths
    Columns("A:D").AutoFit

    Application.ScreenUpdating = True

    MsgBox "Complete table formatted successfully!" & vbNewLine & _
           "This demonstrates professional Excel formatting.", vbInformation, "Success"
End Sub

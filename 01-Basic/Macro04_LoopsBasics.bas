Attribute VB_Name = "Macro04_LoopsBasics"
'===============================================================================
' MACRO 04: Basic Loops and Iteration
' Description: For loops, Do loops, and iteration techniques
' Difficulty: Beginner
' Concepts: For...Next, Do...While, Do...Until, Step
'===============================================================================

Sub SimpleForLoop()
    ' Basic For loop - write numbers 1 to 10
    Dim i As Integer

    ' Clear previous data
    Range("A1:A10").Clear

    ' Write header
    Range("A1").Value = "Number"
    Range("A1").Font.Bold = True

    ' Loop from 1 to 10
    For i = 1 To 10
        Cells(i + 1, 1).Value = i
    Next i

    MsgBox "Numbers 1-10 written successfully!", vbInformation
End Sub

Sub MultiplicationTable()
    ' Create a multiplication table using nested loops
    Dim row As Integer
    Dim col As Integer

    ' Clear previous data
    Range("A1:K11").Clear

    ' Create headers
    Range("A1").Value = "×"
    Range("A1").Font.Bold = True
    Range("A1").Interior.Color = RGB(255, 255, 0) ' Yellow

    ' Column headers (1-10)
    For col = 1 To 10
        Cells(1, col + 1).Value = col
        Cells(1, col + 1).Font.Bold = True
        Cells(1, col + 1).Interior.Color = RGB(173, 216, 230) ' Light blue
    Next col

    ' Row headers (1-10)
    For row = 1 To 10
        Cells(row + 1, 1).Value = row
        Cells(row + 1, 1).Font.Bold = True
        Cells(row + 1, 1).Interior.Color = RGB(173, 216, 230) ' Light blue
    Next row

    ' Fill in multiplication values
    For row = 1 To 10
        For col = 1 To 10
            Cells(row + 1, col + 1).Value = row * col
        Next col
    Next row

    ' Format the table
    Range("A1:K11").Borders.LineStyle = xlContinuous
    Range("A1:K11").HorizontalAlignment = xlCenter
    Columns("A:K").AutoFit

    MsgBox "Multiplication table (1-10) created!", vbInformation
End Sub

Sub LoopWithStep()
    ' Use Step keyword to skip values
    Dim i As Integer
    Dim row As Integer

    ' Clear previous data
    Range("A1:C20").Clear

    ' Headers
    Range("A1").Value = "Even Numbers"
    Range("B1").Value = "Odd Numbers"
    Range("C1").Value = "Count by 5"
    Range("A1:C1").Font.Bold = True

    row = 2

    ' Even numbers (increment by 2)
    For i = 2 To 20 Step 2
        Cells(row, 1).Value = i
        row = row + 1
    Next i

    row = 2

    ' Odd numbers (increment by 2, starting at 1)
    For i = 1 To 20 Step 2
        Cells(row, 2).Value = i
        row = row + 1
    Next i

    row = 2

    ' Count by 5
    For i = 5 To 50 Step 5
        Cells(row, 3).Value = i
        row = row + 1
    Next i

    Columns("A:C").AutoFit

    MsgBox "Loop with Step demonstration complete!", vbInformation
End Sub

Sub DoWhileLoop()
    ' Demonstrate Do While loop - double a number until it exceeds 1000
    Dim number As Double
    Dim counter As Integer

    ' Clear previous data
    Range("A1:B20").Clear

    ' Headers
    Range("A1").Value = "Iteration"
    Range("B1").Value = "Value"
    Range("A1:B1").Font.Bold = True

    number = 1
    counter = 1

    ' Loop while number is less than or equal to 1000
    Do While number <= 1000
        Cells(counter + 1, 1).Value = counter
        Cells(counter + 1, 2).Value = number
        number = number * 2 ' Double the number
        counter = counter + 1
    Loop

    ' Format numbers
    Range("B2:B" & counter).NumberFormat = "#,##0"
    Columns("A:B").AutoFit

    MsgBox "Do While loop complete! Number doubled " & (counter - 1) & " times.", vbInformation
End Sub

Sub LoopThroughRange()
    ' Loop through a range of cells and process each one
    Dim cell As Range
    Dim total As Double

    ' Create sample data
    Range("A1").Value = "Sales Data"
    Range("A1").Font.Bold = True

    Range("A2:A11").Value = Evaluate("ROW(1:10)*100") ' Quick way to fill 100, 200, 300...

    total = 0

    ' Loop through each cell in the range
    For Each cell In Range("A2:A11")
        total = total + cell.Value

        ' Highlight cells over 500
        If cell.Value > 500 Then
            cell.Interior.Color = RGB(255, 255, 0) ' Yellow
            cell.Font.Bold = True
        End If
    Next cell

    ' Display total
    Range("A13").Value = "Total:"
    Range("A13").Font.Bold = True
    Range("B13").Value = total
    Range("B13").Font.Bold = True
    Range("B13").NumberFormat = "$#,##0"

    MsgBox "Sales data processed! Total: $" & Format(total, "#,##0"), vbInformation
End Sub

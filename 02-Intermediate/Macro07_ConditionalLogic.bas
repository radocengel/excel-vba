Attribute VB_Name = "Macro07_ConditionalLogic"
'===============================================================================
' MACRO 07: Advanced Conditional Logic
' Description: If-Then-Else, Select Case, complex decision making
' Difficulty: Intermediate
' Concepts: If statements, Select Case, nested conditions, logical operators
'===============================================================================

Sub GradeCalculator()
    ' Calculate letter grades based on numeric scores
    Dim lastRow As Long
    Dim i As Long
    Dim score As Double
    Dim grade As String

    ' Create sample data
    Range("A1:B1").Value = Array("Score", "Grade")
    Range("A1:B1").Font.Bold = True

    ' Sample scores
    Range("A2:A11").Value = Application.Transpose(Array(95, 87, 78, 92, 65, 58, 73, 88, 45, 99))

    lastRow = Cells(Rows.Count, 1).End(xlUp).Row

    ' Calculate grades
    For i = 2 To lastRow
        score = Cells(i, 1).Value

        ' Determine letter grade
        If score >= 90 Then
            grade = "A"
            Cells(i, 2).Interior.Color = RGB(198, 239, 206) ' Green
        ElseIf score >= 80 Then
            grade = "B"
            Cells(i, 2).Interior.Color = RGB(255, 235, 156) ' Light yellow
        ElseIf score >= 70 Then
            grade = "C"
            Cells(i, 2).Interior.Color = RGB(255, 242, 204) ' Pale yellow
        ElseIf score >= 60 Then
            grade = "D"
            Cells(i, 2).Interior.Color = RGB(255, 217, 102) ' Orange
        Else
            grade = "F"
            Cells(i, 2).Interior.Color = RGB(255, 199, 206) ' Red
            Cells(i, 2).Font.Bold = True
        End If

        Cells(i, 2).Value = grade
    Next i

    Columns("A:B").AutoFit

    MsgBox "Grades calculated successfully!", vbInformation
End Sub

Sub EmployeeBonus()
    ' Calculate bonuses based on multiple criteria
    Dim lastRow As Long
    Dim i As Long
    Dim years As Integer
    Dim sales As Double
    Dim bonus As Double
    Dim bonusRate As Double

    ' Create sample data
    Range("A1:D1").Value = Array("Employee", "Years", "Sales", "Bonus")
    Range("A1:D1").Font.Bold = True

    Range("A2:C6").Value = Array( _
        "John Smith", 5, 100000, _
        "Sarah Johnson", 8, 150000, _
        "Mike Davis", 3, 80000, _
        "Emily Brown", 12, 200000, _
        "Tom Wilson", 1, 50000 _
    )

    ' Resize the array to fit correctly
    Range("A2").Value = "John Smith"
    Range("B2").Value = 5
    Range("C2").Value = 100000

    Range("A3").Value = "Sarah Johnson"
    Range("B3").Value = 8
    Range("C3").Value = 150000

    Range("A4").Value = "Mike Davis"
    Range("B4").Value = 3
    Range("C4").Value = 80000

    Range("A5").Value = "Emily Brown"
    Range("B5").Value = 12
    Range("C5").Value = 200000

    Range("A6").Value = "Tom Wilson"
    Range("B6").Value = 1
    Range("C6").Value = 50000

    lastRow = Cells(Rows.Count, 1).End(xlUp).Row

    ' Calculate bonuses
    For i = 2 To lastRow
        years = Cells(i, 2).Value
        sales = Cells(i, 3).Value

        ' Complex bonus logic
        If years >= 10 And sales >= 150000 Then
            bonusRate = 0.15 ' 15% bonus
        ElseIf years >= 5 And sales >= 100000 Then
            bonusRate = 0.1 ' 10% bonus
        ElseIf years >= 3 Or sales >= 75000 Then
            bonusRate = 0.05 ' 5% bonus
        Else
            bonusRate = 0.02 ' 2% bonus
        End If

        bonus = sales * bonusRate
        Cells(i, 4).Value = bonus
        Cells(i, 4).NumberFormat = "$#,##0.00"

        ' Highlight top performers
        If bonusRate >= 0.1 Then
            Range(Cells(i, 1), Cells(i, 4)).Interior.Color = RGB(198, 239, 206) ' Green
        End If
    Next i

    Columns("A:D").AutoFit

    MsgBox "Bonuses calculated!" & vbNewLine & _
           "Rates: 15% (10+ yrs, $150K+ sales)" & vbNewLine & _
           "       10% (5+ yrs, $100K+ sales)" & vbNewLine & _
           "        5% (3+ yrs OR $75K+ sales)" & vbNewLine & _
           "        2% (others)", vbInformation
End Sub

Sub SelectCaseExample()
    ' Demonstrate Select Case for multiple conditions
    Dim day As String
    Dim message As String

    day = InputBox("Enter a day of the week:", "Day Checker")

    Select Case UCase(day)
        Case "MONDAY"
            message = "Start of the work week!"
        Case "TUESDAY", "WEDNESDAY", "THURSDAY"
            message = "Midweek day - keep pushing!"
        Case "FRIDAY"
            message = "TGIF! Weekend is almost here!"
        Case "SATURDAY", "SUNDAY"
            message = "Weekend! Time to relax!"
        Case Else
            message = "That's not a valid day!"
    End Select

    MsgBox message, vbInformation, day
End Sub

Sub CategorizeExpenses()
    ' Categorize expenses by amount using Select Case
    Dim lastRow As Long
    Dim i As Long
    Dim amount As Double
    Dim category As String

    ' Create sample data
    Range("A1:C1").Value = Array("Description", "Amount", "Category")
    Range("A1:C1").Font.Bold = True

    Range("A2").Value = "Office Supplies"
    Range("B2").Value = 45.5

    Range("A3").Value = "Computer Equipment"
    Range("B3").Value = 1200

    Range("A4").Value = "Coffee"
    Range("B4").Value = 8.5

    Range("A5").Value = "Software License"
    Range("B5").Value = 299

    Range("A6").Value = "Travel"
    Range("B6").Value = 750

    lastRow = Cells(Rows.Count, 1).End(xlUp).Row

    ' Categorize each expense
    For i = 2 To lastRow
        amount = Cells(i, 2).Value

        Select Case amount
            Case Is < 50
                category = "Small"
                Cells(i, 3).Interior.Color = RGB(198, 239, 206) ' Green
            Case 50 To 500
                category = "Medium"
                Cells(i, 3).Interior.Color = RGB(255, 235, 156) ' Yellow
            Case 501 To 1000
                category = "Large"
                Cells(i, 3).Interior.Color = RGB(255, 217, 102) ' Orange
            Case Is > 1000
                category = "Very Large"
                Cells(i, 3).Interior.Color = RGB(255, 199, 206) ' Red
                Cells(i, 3).Font.Bold = True
        End Select

        Cells(i, 2).NumberFormat = "$#,##0.00"
        Cells(i, 3).Value = category
    Next i

    Columns("A:C").AutoFit

    MsgBox "Expenses categorized by amount!", vbInformation
End Sub

Sub NestedConditions()
    ' Demonstrate nested If statements for complex logic
    Dim lastRow As Long
    Dim i As Long
    Dim age As Integer
    Dim income As Double
    Dim creditScore As Integer
    Dim approved As String
    Dim reason As String

    ' Create sample loan applications
    Range("A1:E1").Value = Array("Applicant", "Age", "Income", "Credit Score", "Status")
    Range("A1:E1").Font.Bold = True

    ' Sample data
    Range("A2").Value = "John Smith"
    Range("B2").Value = 35
    Range("C2").Value = 75000
    Range("D2").Value = 720

    Range("A3").Value = "Sarah Johnson"
    Range("B3").Value = 17
    Range("C3").Value = 50000
    Range("D3").Value = 700

    Range("A4").Value = "Mike Davis"
    Range("B4").Value = 45
    Range("C4").Value = 40000
    Range("D4").Value = 650

    Range("A5").Value = "Emily Brown"
    Range("B5").Value = 28
    Range("C5").Value = 85000
    Range("D5").Value = 580

    lastRow = Cells(Rows.Count, 1).End(xlUp).Row

    ' Process loan applications
    For i = 2 To lastRow
        age = Cells(i, 2).Value
        income = Cells(i, 3).Value
        creditScore = Cells(i, 4).Value

        ' Complex nested logic
        If age >= 18 Then
            If income >= 50000 Then
                If creditScore >= 700 Then
                    approved = "Approved"
                    Cells(i, 5).Interior.Color = RGB(198, 239, 206) ' Green
                ElseIf creditScore >= 650 Then
                    approved = "Review Required"
                    Cells(i, 5).Interior.Color = RGB(255, 235, 156) ' Yellow
                Else
                    approved = "Denied - Low Credit"
                    Cells(i, 5).Interior.Color = RGB(255, 199, 206) ' Red
                End If
            Else
                approved = "Denied - Low Income"
                Cells(i, 5).Interior.Color = RGB(255, 199, 206) ' Red
            End If
        Else
            approved = "Denied - Under 18"
            Cells(i, 5).Interior.Color = RGB(255, 199, 206) ' Red
        End If

        Cells(i, 5).Value = approved
        Cells(i, 3).NumberFormat = "$#,##0"
    Next i

    Columns("A:E").AutoFit

    MsgBox "Loan applications processed using nested conditions!", vbInformation
End Sub

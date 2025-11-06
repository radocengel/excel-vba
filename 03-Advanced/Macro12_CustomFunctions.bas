Attribute VB_Name = "Macro12_CustomFunctions"
'===============================================================================
' MACRO 12: Custom Functions (UDFs - User Defined Functions)
' Description: Create custom Excel functions that can be used in formulas
' Difficulty: Advanced
' Concepts: UDFs, function parameters, data types, worksheet functions
'===============================================================================

' NOTE: UDFs can be used directly in Excel cells as formulas
' Example: =RemoveSpaces(A1) or =CalculateTax(B5, 0.08)

'===============================================================================
' TEXT MANIPULATION FUNCTIONS
'===============================================================================

Function RemoveSpaces(inputText As String) As String
    ' Remove all spaces from text
    ' Usage: =RemoveSpaces(A1)
    RemoveSpaces = Replace(inputText, " ", "")
End Function

Function ProperCase(inputText As String) As String
    ' Convert text to proper case (first letter of each word capitalized)
    ' Usage: =ProperCase(A1)
    Dim words() As String
    Dim i As Integer

    words = Split(inputText, " ")

    For i = 0 To UBound(words)
        If Len(words(i)) > 0 Then
            words(i) = UCase(Left(words(i), 1)) & LCase(Mid(words(i), 2))
        End If
    Next i

    ProperCase = Join(words, " ")
End Function

Function ExtractNumbers(inputText As String) As String
    ' Extract only numbers from text
    ' Usage: =ExtractNumbers(A1)
    Dim i As Integer
    Dim char As String
    Dim result As String

    For i = 1 To Len(inputText)
        char = Mid(inputText, i, 1)
        If IsNumeric(char) Then
            result = result & char
        End If
    Next i

    ExtractNumbers = result
End Function

Function CountWords(inputText As String) As Integer
    ' Count number of words in text
    ' Usage: =CountWords(A1)
    Dim words() As String

    If Len(Trim(inputText)) = 0 Then
        CountWords = 0
    Else
        words = Split(Trim(inputText), " ")
        CountWords = UBound(words) + 1
    End If
End Function

'===============================================================================
' FINANCIAL FUNCTIONS
'===============================================================================

Function CalculateTax(amount As Double, taxRate As Double) As Double
    ' Calculate tax on an amount
    ' Usage: =CalculateTax(A1, 0.08)
    CalculateTax = amount * taxRate
End Function

Function NetAmount(grossAmount As Double, taxRate As Double) As Double
    ' Calculate net amount after tax
    ' Usage: =NetAmount(A1, 0.08)
    NetAmount = grossAmount * (1 + taxRate)
End Function

Function SimpleInterest(principal As Double, rate As Double, years As Double) As Double
    ' Calculate simple interest
    ' Usage: =SimpleInterest(10000, 0.05, 3)
    SimpleInterest = principal * rate * years
End Function

Function CompoundInterest(principal As Double, rate As Double, years As Double, Optional compounds As Integer = 12) As Double
    ' Calculate compound interest
    ' Usage: =CompoundInterest(10000, 0.05, 3, 12)
    ' compounds: 1=yearly, 4=quarterly, 12=monthly, 365=daily
    CompoundInterest = principal * ((1 + rate / compounds) ^ (compounds * years)) - principal
End Function

Function MonthlyPayment(loanAmount As Double, annualRate As Double, years As Double) As Double
    ' Calculate monthly loan payment
    ' Usage: =MonthlyPayment(200000, 0.045, 30)
    Dim monthlyRate As Double
    Dim numPayments As Double

    monthlyRate = annualRate / 12
    numPayments = years * 12

    If monthlyRate = 0 Then
        MonthlyPayment = loanAmount / numPayments
    Else
        MonthlyPayment = loanAmount * (monthlyRate * (1 + monthlyRate) ^ numPayments) / _
                         ((1 + monthlyRate) ^ numPayments - 1)
    End If
End Function

'===============================================================================
' DATE AND TIME FUNCTIONS
'===============================================================================

Function WorkdaysLeft(targetDate As Date) As Long
    ' Calculate workdays remaining until target date
    ' Usage: =WorkdaysLeft("12/31/2024")
    Dim currentDate As Date
    Dim dayCount As Long
    Dim tempDate As Date

    currentDate = Date
    dayCount = 0

    For tempDate = currentDate To targetDate
        If Weekday(tempDate) >= 2 And Weekday(tempDate) <= 6 Then
            dayCount = dayCount + 1
        End If
    Next tempDate

    WorkdaysLeft = dayCount
End Function

Function QuarterFromDate(inputDate As Date) As String
    ' Get quarter from date (Q1, Q2, Q3, Q4)
    ' Usage: =QuarterFromDate(A1)
    Dim quarterNum As Integer

    quarterNum = Int((Month(inputDate) - 1) / 3) + 1
    QuarterFromDate = "Q" & quarterNum & " " & Year(inputDate)
End Function

Function FiscalYear(inputDate As Date, Optional fiscalYearStart As Integer = 7) As Integer
    ' Calculate fiscal year (default starts in July)
    ' Usage: =FiscalYear(A1, 7)
    If Month(inputDate) >= fiscalYearStart Then
        FiscalYear = Year(inputDate)
    Else
        FiscalYear = Year(inputDate) - 1
    End If
End Function

'===============================================================================
' VALIDATION FUNCTIONS
'===============================================================================

Function IsValidEmail(email As String) As Boolean
    ' Check if email is valid format
    ' Usage: =IsValidEmail(A1)
    Dim atPos As Integer
    Dim dotPos As Integer

    IsValidEmail = False

    atPos = InStr(email, "@")
    If atPos <= 1 Then Exit Function

    dotPos = InStr(atPos, email, ".")
    If dotPos <= atPos + 1 Then Exit Function

    If dotPos >= Len(email) Then Exit Function

    IsValidEmail = True
End Function

Function IsValidPhone(phone As String) As Boolean
    ' Check if phone number has enough digits
    ' Usage: =IsValidPhone(A1)
    Dim numbers As String
    Dim i As Integer
    Dim char As String

    ' Extract only numbers
    For i = 1 To Len(phone)
        char = Mid(phone, i, 1)
        If IsNumeric(char) Then numbers = numbers & char
    Next i

    ' Check if 10 or 11 digits
    IsValidPhone = (Len(numbers) = 10 Or Len(numbers) = 11)
End Function

Function IsValidZip(zipCode As String) As Boolean
    ' Check if ZIP code is valid (5 or 9 digits)
    ' Usage: =IsValidZip(A1)
    Dim cleanZip As String

    cleanZip = Replace(zipCode, "-", "")

    IsValidZip = (Len(cleanZip) = 5 Or Len(cleanZip) = 9) And IsNumeric(cleanZip)
End Function

'===============================================================================
' MATHEMATICAL FUNCTIONS
'===============================================================================

Function Percentage(value As Double, total As Double, Optional decimals As Integer = 2) As Double
    ' Calculate percentage with specified decimal places
    ' Usage: =Percentage(A1, B1, 2)
    If total = 0 Then
        Percentage = 0
    Else
        Percentage = Round((value / total) * 100, decimals)
    End If
End Function

Function RoundToNearest(value As Double, nearest As Double) As Double
    ' Round to nearest specified value
    ' Usage: =RoundToNearest(47, 5) returns 45
    ' Usage: =RoundToNearest(47, 10) returns 50
    RoundToNearest = Round(value / nearest, 0) * nearest
End Function

Function IsBetween(value As Double, minValue As Double, maxValue As Double) As Boolean
    ' Check if value is between min and max
    ' Usage: =IsBetween(A1, 10, 100)
    IsBetween = (value >= minValue And value <= maxValue)
End Function

'===============================================================================
' GRADE AND RATING FUNCTIONS
'===============================================================================

Function LetterGrade(score As Double) As String
    ' Convert numeric score to letter grade
    ' Usage: =LetterGrade(A1)
    Select Case score
        Case Is >= 90: LetterGrade = "A"
        Case Is >= 80: LetterGrade = "B"
        Case Is >= 70: LetterGrade = "C"
        Case Is >= 60: LetterGrade = "D"
        Case Else: LetterGrade = "F"
    End Select
End Function

Function StarRating(score As Double, maxScore As Double) As String
    ' Convert score to star rating
    ' Usage: =StarRating(A1, 100)
    Dim stars As Integer
    Dim percentage As Double

    percentage = (score / maxScore) * 100

    Select Case percentage
        Case Is >= 90: stars = 5
        Case Is >= 70: stars = 4
        Case Is >= 50: stars = 3
        Case Is >= 30: stars = 2
        Case Else: stars = 1
    End Select

    StarRating = String(stars, "★") & String(5 - stars, "☆")
End Function

'===============================================================================
' DEMO SUBROUTINE
'===============================================================================

Sub DemoCustomFunctions()
    ' Demonstrate all custom functions
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ' Title
    ws.Range("A1").Value = "CUSTOM FUNCTION DEMONSTRATIONS"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    ' Text Functions
    ws.Range("A3").Value = "TEXT FUNCTIONS"
    ws.Range("A3").Font.Bold = True

    ws.Range("A4").Value = "RemoveSpaces:"
    ws.Range("B4").Value = "H e l l o"
    ws.Range("C4").Formula = "=RemoveSpaces(B4)"

    ws.Range("A5").Value = "ProperCase:"
    ws.Range("B5").Value = "john smith"
    ws.Range("C5").Formula = "=ProperCase(B5)"

    ws.Range("A6").Value = "ExtractNumbers:"
    ws.Range("B6").Value = "ABC123XYZ456"
    ws.Range("C6").Formula = "=ExtractNumbers(B6)"

    ws.Range("A7").Value = "CountWords:"
    ws.Range("B7").Value = "The quick brown fox"
    ws.Range("C7").Formula = "=CountWords(B7)"

    ' Financial Functions
    ws.Range("A9").Value = "FINANCIAL FUNCTIONS"
    ws.Range("A9").Font.Bold = True

    ws.Range("A10").Value = "CalculateTax:"
    ws.Range("B10").Value = 100
    ws.Range("C10").Formula = "=CalculateTax(B10, 0.08)"
    ws.Range("C10").NumberFormat = "$#,##0.00"

    ws.Range("A11").Value = "SimpleInterest:"
    ws.Range("B11").Value = 10000
    ws.Range("C11").Formula = "=SimpleInterest(B11, 0.05, 3)"
    ws.Range("C11").NumberFormat = "$#,##0.00"

    ws.Range("A12").Value = "MonthlyPayment:"
    ws.Range("B12").Value = 200000
    ws.Range("C12").Formula = "=MonthlyPayment(B12, 0.045, 30)"
    ws.Range("C12").NumberFormat = "$#,##0.00"

    ' Validation Functions
    ws.Range("A14").Value = "VALIDATION FUNCTIONS"
    ws.Range("A14").Font.Bold = True

    ws.Range("A15").Value = "IsValidEmail:"
    ws.Range("B15").Value = "test@example.com"
    ws.Range("C15").Formula = "=IsValidEmail(B15)"

    ws.Range("A16").Value = "IsValidPhone:"
    ws.Range("B16").Value = "(555) 123-4567"
    ws.Range("C16").Formula = "=IsValidPhone(B16)"

    ws.Range("A17").Value = "LetterGrade:"
    ws.Range("B17").Value = 85
    ws.Range("C17").Formula = "=LetterGrade(B17)"

    ws.Columns("A:C").AutoFit

    MsgBox "Custom functions demonstrated!" & vbNewLine & vbNewLine & _
           "These functions can now be used in any cell formula.", vbInformation
End Sub

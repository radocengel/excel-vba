Attribute VB_Name = "Macro01_HelloWorld"
'===============================================================================
' MACRO 01: Hello World & Message Boxes
' Description: Introduction to VBA with basic message boxes and user interaction
' Difficulty: Beginner
' Concepts: MsgBox, Variables, String concatenation
'===============================================================================

Sub HelloWorld()
    ' The classic first program - displays a simple message
    MsgBox "Hello, World! Welcome to Excel VBA!", vbInformation, "My First Macro"
End Sub

Sub PersonalizedGreeting()
    ' Get user input and display personalized greeting
    Dim userName As String

    ' Prompt user for their name
    userName = InputBox("What is your name?", "Personal Greeting")

    ' Check if user entered something
    If userName <> "" Then
        MsgBox "Hello, " & userName & "! Welcome to VBA programming!", vbExclamation, "Greetings"
    Else
        MsgBox "You didn't enter a name!", vbCritical, "Error"
    End If
End Sub

Sub MessageBoxTypes()
    ' Demonstrates different message box styles and buttons
    Dim response As VbMsgBoxResult

    ' Information box
    MsgBox "This is an information message.", vbInformation, "Information"

    ' Warning box
    MsgBox "This is a warning message.", vbExclamation, "Warning"

    ' Error box
    MsgBox "This is an error message.", vbCritical, "Error"

    ' Yes/No question
    response = MsgBox("Do you want to continue?", vbYesNo + vbQuestion, "Question")

    If response = vbYes Then
        MsgBox "You clicked Yes!", vbInformation
    Else
        MsgBox "You clicked No!", vbInformation
    End If
End Sub

Sub CurrentDateTime()
    ' Display current date and time
    Dim currentTime As Date
    currentTime = Now

    MsgBox "Current Date: " & Format(currentTime, "dd-mmm-yyyy") & vbNewLine & _
           "Current Time: " & Format(currentTime, "hh:mm:ss AM/PM"), _
           vbInformation, "Date & Time"
End Sub

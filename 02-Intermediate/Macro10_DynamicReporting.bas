Attribute VB_Name = "Macro10_DynamicReporting"
'===============================================================================
' MACRO 10: Dynamic Reporting and Dashboard Creation
' Description: Create automated reports, summaries, and simple dashboards
' Difficulty: Intermediate
' Concepts: Data aggregation, pivot-like summaries, dynamic reports
'===============================================================================

Sub CreateSalesReport()
    ' Generate a comprehensive sales report
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ' Clear existing data
    ws.Cells.Clear

    ' Report Header
    With ws.Range("A1")
        .Value = "MONTHLY SALES REPORT"
        .Font.Size = 16
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(68, 114, 196)
    End With
    ws.Range("A1:E1").Merge
    ws.Range("A1").HorizontalAlignment = xlCenter

    ' Report date
    ws.Range("A2").Value = "Report Date: " & Format(Date, "mmmm dd, yyyy")
    ws.Range("A2:E2").Merge

    ' Create sample sales data
    ws.Range("A4:E4").Value = Array("Date", "Product", "Quantity", "Price", "Total")
    ws.Range("A4:E4").Font.Bold = True
    ws.Range("A4:E4").Interior.Color = RGB(217, 217, 217)

    ' Sample data
    Dim data As Variant
    data = Array( _
        Array(#1/5/2024#, "Laptop", 3, 899.99, 2699.97), _
        Array(#1/8/2024#, "Mouse", 12, 24.99, 299.88), _
        Array(#1/12/2024#, "Keyboard", 8, 79.99, 639.92), _
        Array(#1/15/2024#, "Monitor", 5, 299.99, 1499.95), _
        Array(#1/18/2024#, "Laptop", 2, 899.99, 1799.98), _
        Array(#1/22/2024#, "Headphones", 10, 149.99, 1499.9), _
        Array(#1/25/2024#, "Mouse", 15, 24.99, 374.85), _
        Array(#1/28/2024#, "Keyboard", 6, 79.99, 479.94) _
    )

    ' Write data
    Dim i As Long
    For i = 0 To UBound(data)
        ws.Cells(i + 5, 1).Value = data(i)(0)
        ws.Cells(i + 5, 2).Value = data(i)(1)
        ws.Cells(i + 5, 3).Value = data(i)(2)
        ws.Cells(i + 5, 4).Value = data(i)(3)
        ws.Cells(i + 5, 5).Value = data(i)(4)
    Next i

    ' Format data
    ws.Range("A5:A12").NumberFormat = "mm/dd/yyyy"
    ws.Range("D5:E12").NumberFormat = "$#,##0.00"

    ' Add totals row
    Dim lastRow As Long
    lastRow = 12

    ws.Cells(lastRow + 1, 2).Value = "TOTAL:"
    ws.Cells(lastRow + 1, 2).Font.Bold = True
    ws.Cells(lastRow + 1, 3).Formula = "=SUM(C5:C" & lastRow & ")"
    ws.Cells(lastRow + 1, 5).Formula = "=SUM(E5:E" & lastRow & ")"
    ws.Range("C13:C13, E13:E13").Font.Bold = True
    ws.Range("E13").NumberFormat = "$#,##0.00"

    ' Add borders
    ws.Range("A4:E13").Borders.LineStyle = xlContinuous

    ' Summary section
    ws.Range("A15").Value = "SUMMARY STATISTICS"
    ws.Range("A15").Font.Bold = True
    ws.Range("A15").Font.Size = 12

    ws.Range("A16").Value = "Total Revenue:"
    ws.Range("B16").Formula = "=E13"
    ws.Range("B16").NumberFormat = "$#,##0.00"

    ws.Range("A17").Value = "Total Units Sold:"
    ws.Range("B17").Formula = "=C13"

    ws.Range("A18").Value = "Average Sale:"
    ws.Range("B18").Formula = "=E13/COUNTA(A5:A12)"
    ws.Range("B18").NumberFormat = "$#,##0.00"

    ws.Range("A19").Value = "Number of Transactions:"
    ws.Range("B19").Formula = "=COUNTA(A5:A12)"

    ws.Range("A16:A19").Font.Bold = True

    ' Adjust columns
    ws.Columns("A:E").AutoFit

    MsgBox "Sales report generated successfully!", vbInformation
End Sub

Sub ProductSummary()
    ' Create a summary by product (pivot-like functionality)
    Dim ws As Worksheet
    Dim dict As Object
    Dim lastRow As Long
    Dim i As Long
    Dim product As String
    Dim quantity As Long
    Dim total As Double

    Set ws = ActiveSheet
    Set dict = CreateObject("Scripting.Dictionary")

    ' Find last row (assumes data is in columns A-E from previous macro)
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row

    ' Check if we have data
    If lastRow < 5 Then
        MsgBox "Please run CreateSalesReport first!", vbExclamation
        Exit Sub
    End If

    ' Aggregate data by product
    For i = 5 To lastRow
        If ws.Cells(i, 2).Value <> "" And ws.Cells(i, 2).Value <> "TOTAL:" Then
            product = ws.Cells(i, 2).Value

            If Not dict.Exists(product) Then
                dict.Add product, Array(ws.Cells(i, 3).Value, ws.Cells(i, 5).Value)
            Else
                Dim currentData As Variant
                currentData = dict(product)
                dict(product) = Array(currentData(0) + ws.Cells(i, 3).Value, _
                                     currentData(1) + ws.Cells(i, 5).Value)
            End If
        End If
    Next i

    ' Write summary to column G onwards
    ws.Range("G4:I4").Value = Array("Product", "Total Quantity", "Total Revenue")
    ws.Range("G4:I4").Font.Bold = True
    ws.Range("G4:I4").Interior.Color = RGB(217, 217, 217)

    Dim row As Long
    row = 5
    Dim key As Variant
    For Each key In dict.Keys
        ws.Cells(row, 7).Value = key
        ws.Cells(row, 8).Value = dict(key)(0)
        ws.Cells(row, 9).Value = dict(key)(1)
        ws.Cells(row, 9).NumberFormat = "$#,##0.00"
        row = row + 1
    Next key

    ' Add borders
    ws.Range("G4:I" & (row - 1)).Borders.LineStyle = xlContinuous

    ws.Columns("G:I").AutoFit

    MsgBox "Product summary created! (" & dict.Count & " unique products)", vbInformation
End Sub

Sub CreateDashboard()
    ' Create a simple dashboard with KPIs
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ' Dashboard Title
    With ws.Range("A1:F1")
        .Merge
        .Value = "SALES DASHBOARD"
        .Font.Size = 18
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(68, 114, 196)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .RowHeight = 40
    End With

    ' KPI Cards
    Dim kpiData As Variant
    kpiData = Array( _
        Array("Total Revenue", "$9,294.49", RGB(92, 184, 92)), _
        Array("Total Orders", "156", RGB(91, 155, 213)), _
        Array("Avg Order Value", "$59.58", RGB(237, 125, 49)), _
        Array("Products Sold", "61", RGB(165, 165, 165)) _
    )

    Dim col As Long
    Dim kpi As Long
    col = 1

    For kpi = 0 To 3
        ' KPI Title
        ws.Cells(3, col).Value = kpiData(kpi)(0)
        ws.Cells(3, col).Font.Bold = True
        ws.Cells(3, col).Font.Size = 10

        ' KPI Value
        ws.Cells(4, col).Value = kpiData(kpi)(1)
        ws.Cells(4, col).Font.Size = 20
        ws.Cells(4, col).Font.Bold = True
        ws.Cells(4, col).Font.Color = RGB(255, 255, 255)
        ws.Cells(4, col).Interior.Color = kpiData(kpi)(2)
        ws.Cells(4, col).HorizontalAlignment = xlCenter
        ws.Cells(4, col).RowHeight = 50

        ' Border
        ws.Cells(3, col).Borders.LineStyle = xlContinuous
        ws.Cells(4, col).Borders.LineStyle = xlContinuous

        col = col + 2
    Next kpi

    ' Recent Activity Section
    ws.Range("A7").Value = "RECENT ACTIVITY"
    ws.Range("A7").Font.Bold = True
    ws.Range("A7").Font.Size = 12

    ws.Range("A8:D8").Value = Array("Date", "Customer", "Product", "Amount")
    ws.Range("A8:D8").Font.Bold = True
    ws.Range("A8:D8").Interior.Color = RGB(217, 217, 217)

    ' Sample activity
    ws.Range("A9:D9").Value = Array(Date, "ABC Corp", "Enterprise License", 2499.99)
    ws.Range("A10:D10").Value = Array(Date - 1, "XYZ Inc", "Premium Support", 599)
    ws.Range("A11:D11").Value = Array(Date - 2, "Tech Startup", "Pro Plan", 199)
    ws.Range("A12:D12").Value = Array(Date - 3, "Local Business", "Basic Plan", 49)

    ws.Range("A9:A12").NumberFormat = "mm/dd/yyyy"
    ws.Range("D9:D12").NumberFormat = "$#,##0.00"

    ' Add borders
    ws.Range("A8:D12").Borders.LineStyle = xlContinuous

    ' Adjust columns
    ws.Columns("A:F").AutoFit

    MsgBox "Dashboard created successfully!", vbInformation
End Sub

Sub MonthlyTrendReport()
    ' Create a monthly trend report
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ' Title
    ws.Range("A1").Value = "MONTHLY SALES TREND"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    ' Headers
    ws.Range("A3:C3").Value = Array("Month", "Revenue", "% Change")
    ws.Range("A3:C3").Font.Bold = True
    ws.Range("A3:C3").Interior.Color = RGB(217, 217, 217)

    ' Sample monthly data
    Dim months As Variant
    Dim revenue As Variant
    months = Array("January", "February", "March", "April", "May", "June")
    revenue = Array(45000, 52000, 48000, 58000, 62000, 71000)

    Dim i As Long
    For i = 0 To UBound(months)
        ws.Cells(i + 4, 1).Value = months(i)
        ws.Cells(i + 4, 2).Value = revenue(i)
        ws.Cells(i + 4, 2).NumberFormat = "$#,##0"

        ' Calculate % change
        If i > 0 Then
            Dim change As Double
            change = (revenue(i) - revenue(i - 1)) / revenue(i - 1)
            ws.Cells(i + 4, 3).Value = change
            ws.Cells(i + 4, 3).NumberFormat = "0.0%"

            ' Color code
            If change > 0 Then
                ws.Cells(i + 4, 3).Font.Color = RGB(0, 128, 0) ' Green
            ElseIf change < 0 Then
                ws.Cells(i + 4, 3).Font.Color = RGB(255, 0, 0) ' Red
            End If
        Else
            ws.Cells(i + 4, 3).Value = "N/A"
        End If
    Next i

    ' Add borders
    ws.Range("A3:C9").Borders.LineStyle = xlContinuous

    ' Summary
    ws.Range("A11").Value = "Total Revenue:"
    ws.Range("A11").Font.Bold = True
    ws.Range("B11").Formula = "=SUM(B4:B9)"
    ws.Range("B11").NumberFormat = "$#,##0"
    ws.Range("B11").Font.Bold = True

    ws.Range("A12").Value = "Average Monthly:"
    ws.Range("A12").Font.Bold = True
    ws.Range("B12").Formula = "=AVERAGE(B4:B9)"
    ws.Range("B12").NumberFormat = "$#,##0"

    ws.Range("A13").Value = "Growth Rate:"
    ws.Range("A13").Font.Bold = True
    ws.Range("B13").Formula = "=(B9-B4)/B4"
    ws.Range("B13").NumberFormat = "0.0%"

    ws.Columns("A:C").AutoFit

    MsgBox "Monthly trend report generated!", vbInformation
End Sub

Sub ExportReport()
    ' Export current sheet as formatted report
    Dim newWb As Workbook
    Dim ws As Worksheet

    ' Copy current sheet to new workbook
    ActiveSheet.Copy

    Set newWb = ActiveWorkbook
    Set ws = newWb.Worksheets(1)

    ' Save the report
    Dim savePath As String
    savePath = Application.GetSaveAsFilename( _
        InitialFileName:="Sales_Report_" & Format(Date, "yyyy-mm-dd") & ".xlsx", _
        FileFilter:="Excel Files (*.xlsx), *.xlsx")

    If savePath <> "False" Then
        newWb.SaveAs savePath
        newWb.Close SaveChanges:=False
        MsgBox "Report exported successfully to:" & vbNewLine & savePath, vbInformation
    Else
        newWb.Close SaveChanges:=False
        MsgBox "Export cancelled", vbInformation
    End If
End Sub

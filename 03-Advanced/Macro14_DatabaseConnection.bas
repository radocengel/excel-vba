Attribute VB_Name = "Macro14_DatabaseConnection"
'===============================================================================
' MACRO 14: Database Connectivity and SQL
' Description: Connect to databases, execute SQL queries, import/export data
' Difficulty: Advanced
' Concepts: ADO, Connection strings, SQL queries, recordsets
'===============================================================================

' NOTE: These examples demonstrate database concepts
' Actual database connections require:
' - Microsoft ActiveX Data Objects Library (Tools > References > Microsoft ActiveX Data Objects 6.1)
' - Proper connection strings for your database
' - Database access permissions

'===============================================================================
' ACCESS DATABASE CONNECTION EXAMPLES
'===============================================================================

Sub ConnectToAccessDatabase()
    ' Demonstrate connecting to an Access database
    ' NOTE: This is a demonstration - requires actual Access database file

    On Error GoTo ErrorHandler

    Dim conn As Object
    Dim rs As Object
    Dim dbPath As String
    Dim sql As String

    ' Create ADO connection
    Set conn = CreateObject("ADODB.Connection")
    Set rs = CreateObject("ADODB.Recordset")

    ' Example connection string for Access database
    dbPath = "C:\Database\MyDatabase.accdb"
    conn.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbPath & ";"

    ' This would open the connection
    ' conn.Open

    MsgBox "Connection string created for Access database:" & vbNewLine & vbNewLine & _
           conn.ConnectionString & vbNewLine & vbNewLine & _
           "Note: Actual connection requires database file and proper permissions.", _
           vbInformation, "Database Connection Demo"

    Exit Sub

ErrorHandler:
    MsgBox "Error: " & Err.Description & vbNewLine & vbNewLine & _
           "This is a demonstration. Actual database connection requires:" & vbNewLine & _
           "1. Microsoft ActiveX Data Objects Library reference" & vbNewLine & _
           "2. Valid database file" & vbNewLine & _
           "3. Proper connection string", vbExclamation
End Sub

Sub DemoSQLQueries()
    ' Demonstrate various SQL query types
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ' Title
    ws.Range("A1").Value = "SQL QUERY EXAMPLES"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    Dim row As Long
    row = 3

    ' SELECT queries
    ws.Cells(row, 1).Value = "SELECT QUERIES:"
    ws.Cells(row, 1).Font.Bold = True
    row = row + 1

    ws.Cells(row, 1).Value = "1. Select All:"
    ws.Cells(row, 2).Value = "SELECT * FROM Employees"
    row = row + 1

    ws.Cells(row, 1).Value = "2. Select Specific Columns:"
    ws.Cells(row, 2).Value = "SELECT FirstName, LastName, Salary FROM Employees"
    row = row + 1

    ws.Cells(row, 1).Value = "3. With WHERE Clause:"
    ws.Cells(row, 2).Value = "SELECT * FROM Employees WHERE Department = 'Sales'"
    row = row + 1

    ws.Cells(row, 1).Value = "4. With ORDER BY:"
    ws.Cells(row, 2).Value = "SELECT * FROM Employees ORDER BY Salary DESC"
    row = row + 1

    ws.Cells(row, 1).Value = "5. With JOIN:"
    ws.Cells(row, 2).Value = "SELECT e.Name, d.DeptName FROM Employees e INNER JOIN Departments d ON e.DeptID = d.ID"
    row = row + 1

    row = row + 1

    ' INSERT queries
    ws.Cells(row, 1).Value = "INSERT QUERIES:"
    ws.Cells(row, 1).Font.Bold = True
    row = row + 1

    ws.Cells(row, 1).Value = "6. Insert Single Row:"
    ws.Cells(row, 2).Value = "INSERT INTO Employees (Name, Department, Salary) VALUES ('John Smith', 'Sales', 50000)"
    row = row + 1

    row = row + 1

    ' UPDATE queries
    ws.Cells(row, 1).Value = "UPDATE QUERIES:"
    ws.Cells(row, 1).Font.Bold = True
    row = row + 1

    ws.Cells(row, 1).Value = "7. Update Records:"
    ws.Cells(row, 2).Value = "UPDATE Employees SET Salary = Salary * 1.1 WHERE Department = 'Sales'"
    row = row + 1

    row = row + 1

    ' DELETE queries
    ws.Cells(row, 1).Value = "DELETE QUERIES:"
    ws.Cells(row, 1).Font.Bold = True
    row = row + 1

    ws.Cells(row, 1).Value = "8. Delete Records:"
    ws.Cells(row, 2).Value = "DELETE FROM Employees WHERE TerminationDate IS NOT NULL"
    row = row + 1

    row = row + 1

    ' Aggregate queries
    ws.Cells(row, 1).Value = "AGGREGATE QUERIES:"
    ws.Cells(row, 1).Font.Bold = True
    row = row + 1

    ws.Cells(row, 1).Value = "9. Count:"
    ws.Cells(row, 2).Value = "SELECT COUNT(*) as TotalEmployees FROM Employees"
    row = row + 1

    ws.Cells(row, 1).Value = "10. Sum:"
    ws.Cells(row, 2).Value = "SELECT SUM(Salary) as TotalPayroll FROM Employees"
    row = row + 1

    ws.Cells(row, 1).Value = "11. Average:"
    ws.Cells(row, 2).Value = "SELECT AVG(Salary) as AvgSalary FROM Employees"
    row = row + 1

    ws.Cells(row, 1).Value = "12. Group By:"
    ws.Cells(row, 2).Value = "SELECT Department, COUNT(*) as EmpCount FROM Employees GROUP BY Department"
    row = row + 1

    ' Format
    ws.Columns("A:B").AutoFit
    ws.Range("B4:B" & row).WrapText = False
    ws.Range("B4:B" & row).Font.Name = "Courier New"
    ws.Range("B4:B" & row).Font.Size = 9

    MsgBox "SQL query examples created!" & vbNewLine & vbNewLine & _
           "These are standard SQL queries used with databases.", vbInformation
End Sub

Sub SimulateDataImport()
    ' Simulate importing data from a database
    ' In real scenario, this would come from actual database query

    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ' Simulate database connection and query
    ws.Range("A1").Value = "DATA IMPORTED FROM DATABASE"
    ws.Range("A1").Font.Size = 12
    ws.Range("A1").Font.Bold = True

    ws.Range("A2").Value = "Query: SELECT * FROM Employees WHERE Department = 'Sales'"
    ws.Range("A2").Font.Italic = True

    ' Simulated column headers (would come from recordset)
    ws.Range("A4:E4").Value = Array("EmployeeID", "Name", "Department", "Salary", "HireDate")
    ws.Range("A4:E4").Font.Bold = True
    ws.Range("A4:E4").Interior.Color = RGB(217, 217, 217)

    ' Simulated data (would come from recordset)
    Dim data As Variant
    data = Array( _
        Array(101, "John Smith", "Sales", 50000, #1/15/2020#), _
        Array(103, "Mike Johnson", "Sales", 52000, #3/22/2019#), _
        Array(107, "Sarah Davis", "Sales", 55000, #7/10/2018#), _
        Array(112, "Tom Wilson", "Sales", 48000, #11/5/2021#) _
    )

    ' Write data to worksheet
    Dim i As Long
    For i = 0 To UBound(data)
        ws.Cells(i + 5, 1).Value = data(i)(0)
        ws.Cells(i + 5, 2).Value = data(i)(1)
        ws.Cells(i + 5, 3).Value = data(i)(2)
        ws.Cells(i + 5, 4).Value = data(i)(3)
        ws.Cells(i + 5, 5).Value = data(i)(4)
    Next i

    ' Format
    ws.Range("D5:D8").NumberFormat = "$#,##0"
    ws.Range("E5:E8").NumberFormat = "mm/dd/yyyy"
    ws.Range("A4:E8").Borders.LineStyle = xlContinuous

    ws.Columns("A:E").AutoFit

    ' Status
    ws.Range("A10").Value = "Status: Import Complete"
    ws.Range("A10").Font.Bold = True
    ws.Range("A10").Font.Color = RGB(0, 128, 0)

    ws.Range("A11").Value = "Records imported: " & (UBound(data) + 1)

    MsgBox "Database import simulated!" & vbNewLine & vbNewLine & _
           "In a real scenario, this data would come from:" & vbNewLine & _
           "- SQL Server" & vbNewLine & _
           "- Access Database" & vbNewLine & _
           "- MySQL/PostgreSQL" & vbNewLine & _
           "- Oracle Database", vbInformation
End Sub

Sub CreateConnectionStringExamples()
    ' Display various database connection string examples
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ws.Range("A1").Value = "DATABASE CONNECTION STRING EXAMPLES"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    ' Headers
    ws.Range("A3:B3").Value = Array("Database Type", "Connection String")
    ws.Range("A3:B3").Font.Bold = True
    ws.Range("A3:B3").Interior.Color = RGB(217, 217, 217)

    ' Examples
    ws.Range("A4").Value = "Access 2007-2019"
    ws.Range("B4").Value = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=C:\Database\MyDB.accdb;"

    ws.Range("A5").Value = "Access 2003"
    ws.Range("B5").Value = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\Database\MyDB.mdb;"

    ws.Range("A6").Value = "SQL Server (Windows Auth)"
    ws.Range("B6").Value = "Provider=SQLOLEDB;Data Source=ServerName;Initial Catalog=DatabaseName;Integrated Security=SSPI;"

    ws.Range("A7").Value = "SQL Server (SQL Auth)"
    ws.Range("B7").Value = "Provider=SQLOLEDB;Data Source=ServerName;Initial Catalog=DatabaseName;User ID=username;Password=password;"

    ws.Range("A8").Value = "MySQL"
    ws.Range("B8").Value = "DRIVER={MySQL ODBC 8.0 Driver};SERVER=localhost;DATABASE=mydb;USER=root;PASSWORD=password;"

    ws.Range("A9").Value = "Excel Workbook"
    ws.Range("B9").Value = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=C:\Data\MyWorkbook.xlsx;Extended Properties=""Excel 12.0 Xml;HDR=YES"";"

    ws.Range("A10").Value = "CSV File"
    ws.Range("B10").Value = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=C:\Data\;Extended Properties=""text;HDR=Yes;FMT=Delimited"";"

    ' Format
    ws.Columns("A:B").AutoFit
    ws.Range("B4:B10").WrapText = False
    ws.Range("B4:B10").Font.Name = "Courier New"
    ws.Range("B4:B10").Font.Size = 9
    ws.Range("A3:B10").Borders.LineStyle = xlContinuous

    MsgBox "Connection string examples created!" & vbNewLine & vbNewLine & _
           "Use these as templates for your database connections.", vbInformation
End Sub

Sub DemoParameterizedQuery()
    ' Demonstrate parameterized SQL queries (safe from SQL injection)
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ws.Range("A1").Value = "PARAMETERIZED QUERY EXAMPLE"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    ws.Range("A3").Value = "Unsafe Query (Vulnerable to SQL Injection):"
    ws.Range("A3").Font.Bold = True
    ws.Range("A4").Value = "sql = ""SELECT * FROM Users WHERE Username = '"" & userInput & ""'"""
    ws.Range("A4").Font.Color = RGB(255, 0, 0)
    ws.Range("A4").Font.Name = "Courier New"

    ws.Range("A6").Value = "Safe Parameterized Query:"
    ws.Range("A6").Font.Bold = True
    ws.Range("A7").Value = "sql = ""SELECT * FROM Users WHERE Username = ?"""
    ws.Range("A8").Value = "cmd.Parameters.Append cmd.CreateParameter("""", adVarChar, adParamInput, 50, userInput)"
    ws.Range("A7:A8").Font.Color = RGB(0, 128, 0)
    ws.Range("A7:A8").Font.Name = "Courier New"

    ws.Range("A10").Value = "Benefits of Parameterized Queries:"
    ws.Range("A10").Font.Bold = True
    ws.Range("A11").Value = "• Prevents SQL injection attacks"
    ws.Range("A12").Value = "• Better performance (query plan caching)"
    ws.Range("A13").Value = "• Automatic data type handling"
    ws.Range("A14").Value = "• Easier to read and maintain"

    ws.Columns("A:A").AutoFit

    MsgBox "Parameterized query example created!" & vbNewLine & vbNewLine & _
           "Always use parameters for user input to prevent SQL injection!", vbExclamation
End Sub

Sub DatabaseBestPractices()
    ' Display database programming best practices
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ws.Range("A1").Value = "DATABASE PROGRAMMING BEST PRACTICES"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    Dim practices As Variant
    practices = Array( _
        "1. Always close connections and recordsets", _
        "   conn.Close: Set conn = Nothing", _
        "", _
        "2. Use error handling for database operations", _
        "   On Error GoTo ErrorHandler", _
        "", _
        "3. Use parameterized queries for user input", _
        "   Prevents SQL injection attacks", _
        "", _
        "4. Set connection timeout appropriately", _
        "   conn.ConnectionTimeout = 30", _
        "", _
        "5. Use transactions for multiple related operations", _
        "   conn.BeginTrans / conn.CommitTrans / conn.RollbackTrans", _
        "", _
        "6. Optimize queries with proper indexes", _
        "   Use WHERE clauses to filter data early", _
        "", _
        "7. Limit returned data", _
        "   Use SELECT specific_columns instead of SELECT *", _
        "", _
        "8. Test connection strings before deployment", _
        "   Different environments may need different strings", _
        "", _
        "9. Handle null values from database", _
        "   Use IsNull() or Nz() functions", _
        "", _
        "10. Document your database schema", _
        "    Keep track of table structures and relationships" _
    )

    Dim i As Long
    For i = 0 To UBound(practices)
        ws.Cells(i + 3, 1).Value = practices(i)
        If Left(practices(i), 2) >= "1." And Left(practices(i), 2) <= "9." Or Left(practices(i), 3) = "10." Then
            ws.Cells(i + 3, 1).Font.Bold = True
        ElseIf Left(practices(i), 3) = "   " Then
            ws.Cells(i + 3, 1).Font.Name = "Courier New"
            ws.Cells(i + 3, 1).Font.Color = RGB(0, 0, 255)
        End If
    Next i

    ws.Columns("A:A").ColumnWidth = 60

    MsgBox "Database best practices guide created!", vbInformation
End Sub

Attribute VB_Name = "Macro13_ClassModules"
'===============================================================================
' MACRO 13: Object-Oriented Programming with Classes
' Description: Introduction to class modules and OOP concepts in VBA
' Difficulty: Advanced
' Concepts: Classes, objects, properties, methods, encapsulation
'===============================================================================

' NOTE: This demonstrates class concepts using a standard module
' In real projects, you would create separate Class Modules
' To create a class module: VBA Editor > Insert > Class Module

'===============================================================================
' EMPLOYEE CLASS SIMULATION
' (Normally this would be in a separate Class Module)
'===============================================================================

' In a real class module (clsEmployee), you would define:
' Private properties, Property Let/Get procedures, and Public methods

'===============================================================================
' DEMONSTRATION SUBROUTINES
'===============================================================================

Sub DemoClassConcepts()
    ' Demonstrate object-oriented concepts using Dictionary as a pseudo-class
    ' This simulates what a proper class would do

    Dim employee1 As Object
    Dim employee2 As Object

    ' Create "employee objects" using Dictionary
    Set employee1 = CreateEmployee("John Smith", "Sales", 50000, #1/15/2020#)
    Set employee2 = CreateEmployee("Sarah Johnson", "Marketing", 62000, #3/22/2019#)

    ' Display employee information
    Range("A1:D1").Value = Array("Name", "Department", "Salary", "Hire Date")
    Range("A1:D1").Font.Bold = True

    Range("A2").Value = employee1("Name")
    Range("B2").Value = employee1("Department")
    Range("C2").Value = employee1("Salary")
    Range("D2").Value = employee1("HireDate")

    Range("A3").Value = employee2("Name")
    Range("B3").Value = employee2("Department")
    Range("C3").Value = employee2("Salary")
    Range("D3").Value = employee2("HireDate")

    ' Format
    Range("C2:C3").NumberFormat = "$#,##0"
    Range("D2:D3").NumberFormat = "mm/dd/yyyy"
    Columns("A:D").AutoFit

    ' Calculate years of service
    Range("F1").Value = "Years of Service"
    Range("F1").Font.Bold = True
    Range("F2").Value = GetYearsOfService(employee1)
    Range("F3").Value = GetYearsOfService(employee2)

    ' Calculate annual bonus
    Range("G1").Value = "Annual Bonus"
    Range("G1").Font.Bold = True
    Range("G2").Value = CalculateBonus(employee1)
    Range("G3").Value = CalculateBonus(employee2)
    Range("G2:G3").NumberFormat = "$#,##0.00"

    Columns("F:G").AutoFit

    MsgBox "Employee objects demonstrated!" & vbNewLine & vbNewLine & _
           "This simulates how class modules work in VBA.", vbInformation
End Sub

Function CreateEmployee(empName As String, dept As String, salary As Double, hireDate As Date) As Object
    ' Factory function to create employee "object"
    ' In a real class, this would be the Class_Initialize event

    Dim emp As Object
    Set emp = CreateObject("Scripting.Dictionary")

    emp.Add "Name", empName
    emp.Add "Department", dept
    emp.Add "Salary", salary
    emp.Add "HireDate", hireDate

    Set CreateEmployee = emp
End Function

Function GetYearsOfService(employee As Object) As Double
    ' Calculate years of service for an employee
    ' In a real class, this would be a Public Function

    Dim years As Double
    years = DateDiff("d", employee("HireDate"), Date) / 365.25

    GetYearsOfService = Round(years, 1)
End Function

Function CalculateBonus(employee As Object) As Double
    ' Calculate bonus based on salary and years of service
    ' In a real class, this would be a Public Function

    Dim years As Double
    Dim bonusRate As Double

    years = GetYearsOfService(employee)

    ' Bonus rate based on tenure
    Select Case years
        Case Is >= 10
            bonusRate = 0.15
        Case Is >= 5
            bonusRate = 0.1
        Case Is >= 2
            bonusRate = 0.05
        Case Else
            bonusRate = 0.02
    End Select

    CalculateBonus = employee("Salary") * bonusRate
End Function

'===============================================================================
' PRODUCT CLASS SIMULATION
'===============================================================================

Sub DemoProductInventory()
    ' Demonstrate inventory management with product "objects"

    Dim products As Collection
    Dim product As Object
    Dim row As Long

    ' Create collection of products
    Set products = New Collection

    ' Add products
    products.Add CreateProduct("Laptop", "TECH-001", 899.99, 15, 5)
    products.Add CreateProduct("Mouse", "TECH-002", 24.99, 50, 10)
    products.Add CreateProduct("Keyboard", "TECH-003", 79.99, 30, 8)
    products.Add CreateProduct("Monitor", "TECH-004", 299.99, 8, 5)
    products.Add CreateProduct("Headphones", "TECH-005", 149.99, 3, 5)

    ' Create inventory report
    Cells.Clear

    Range("A1").Value = "INVENTORY REPORT"
    Range("A1").Font.Size = 14
    Range("A1").Font.Bold = True

    Range("A3:F3").Value = Array("Product", "SKU", "Price", "Stock", "Min Stock", "Status")
    Range("A3:F3").Font.Bold = True
    Range("A3:F3").Interior.Color = RGB(217, 217, 217)

    row = 4
    For Each product In products
        Cells(row, 1).Value = product("Name")
        Cells(row, 2).Value = product("SKU")
        Cells(row, 3).Value = product("Price")
        Cells(row, 3).NumberFormat = "$#,##0.00"
        Cells(row, 4).Value = product("Stock")
        Cells(row, 5).Value = product("MinStock")

        ' Calculate status
        If product("Stock") = 0 Then
            Cells(row, 6).Value = "OUT OF STOCK"
            Cells(row, 6).Interior.Color = RGB(255, 199, 206) ' Red
            Cells(row, 6).Font.Bold = True
        ElseIf product("Stock") <= product("MinStock") Then
            Cells(row, 6).Value = "LOW STOCK"
            Cells(row, 6).Interior.Color = RGB(255, 235, 156) ' Yellow
        Else
            Cells(row, 6).Value = "In Stock"
            Cells(row, 6).Interior.Color = RGB(198, 239, 206) ' Green
        End If

        row = row + 1
    Next product

    ' Add borders
    Range("A3:F" & (row - 1)).Borders.LineStyle = xlContinuous

    Columns("A:F").AutoFit

    MsgBox "Product inventory report created with " & products.Count & " items!", vbInformation
End Sub

Function CreateProduct(prodName As String, sku As String, price As Double, _
                      stock As Integer, minStock As Integer) As Object
    ' Factory function to create product "object"

    Dim prod As Object
    Set prod = CreateObject("Scripting.Dictionary")

    prod.Add "Name", prodName
    prod.Add "SKU", sku
    prod.Add "Price", price
    prod.Add "Stock", stock
    prod.Add "MinStock", minStock

    Set CreateProduct = prod
End Function

'===============================================================================
' CUSTOMER CLASS SIMULATION
'===============================================================================

Sub DemoCustomerDatabase()
    ' Demonstrate customer management with object collection

    Dim customers As Collection
    Dim customer As Object
    Dim row As Long

    Set customers = New Collection

    ' Add customers with purchase history
    customers.Add CreateCustomer("ABC Corp", "john@abccorp.com", "(555) 123-4567", 15000, "Gold")
    customers.Add CreateCustomer("XYZ Inc", "sarah@xyzinc.com", "(555) 234-5678", 8000, "Silver")
    customers.Add CreateCustomer("Tech Startup", "mike@techstartup.com", "(555) 345-6789", 25000, "Platinum")
    customers.Add CreateCustomer("Local Biz", "emily@localbiz.com", "(555) 456-7890", 3000, "Bronze")

    ' Create customer report
    Cells.Clear

    Range("A1").Value = "CUSTOMER DATABASE"
    Range("A1").Font.Size = 14
    Range("A1").Font.Bold = True

    Range("A3:E3").Value = Array("Company", "Email", "Phone", "Total Purchases", "Tier")
    Range("A3:E3").Font.Bold = True
    Range("A3:E3").Interior.Color = RGB(217, 217, 217)

    row = 4
    For Each customer In customers
        Cells(row, 1).Value = customer("Company")
        Cells(row, 2).Value = customer("Email")
        Cells(row, 3).Value = customer("Phone")
        Cells(row, 4).Value = customer("TotalPurchases")
        Cells(row, 4).NumberFormat = "$#,##0"
        Cells(row, 5).Value = customer("Tier")

        ' Color code tiers
        Select Case customer("Tier")
            Case "Platinum"
                Cells(row, 5).Interior.Color = RGB(229, 228, 226) ' Platinum
            Case "Gold"
                Cells(row, 5).Interior.Color = RGB(255, 217, 102) ' Gold
            Case "Silver"
                Cells(row, 5).Interior.Color = RGB(192, 192, 192) ' Silver
            Case "Bronze"
                Cells(row, 5).Interior.Color = RGB(205, 127, 50) ' Bronze
        End Select

        row = row + 1
    Next customer

    Range("A3:E" & (row - 1)).Borders.LineStyle = xlContinuous

    Columns("A:E").AutoFit

    ' Summary statistics
    Range("A" & (row + 1)).Value = "Total Customers:"
    Range("A" & (row + 1)).Font.Bold = True
    Range("B" & (row + 1)).Value = customers.Count

    MsgBox "Customer database created with " & customers.Count & " customers!", vbInformation
End Sub

Function CreateCustomer(company As String, email As String, phone As String, _
                       purchases As Double, tier As String) As Object
    ' Factory function to create customer "object"

    Dim cust As Object
    Set cust = CreateObject("Scripting.Dictionary")

    cust.Add "Company", company
    cust.Add "Email", email
    cust.Add "Phone", phone
    cust.Add "TotalPurchases", purchases
    cust.Add "Tier", tier

    Set CreateCustomer = cust
End Function

'===============================================================================
' REAL CLASS MODULE INSTRUCTIONS
'===============================================================================

Sub ClassModuleInstructions()
    ' Display instructions for creating real class modules

    Dim instructions As String

    instructions = "HOW TO CREATE A REAL CLASS MODULE IN VBA:" & vbNewLine & vbNewLine
    instructions = instructions & "1. In VBA Editor, click Insert > Class Module" & vbNewLine
    instructions = instructions & "2. In Properties window, name it 'clsEmployee'" & vbNewLine
    instructions = instructions & "3. Add Private variables:" & vbNewLine
    instructions = instructions & "   Private mName As String" & vbNewLine
    instructions = instructions & "   Private mSalary As Double" & vbNewLine & vbNewLine
    instructions = instructions & "4. Add Property Let/Get procedures:" & vbNewLine
    instructions = instructions & "   Property Let Name(value As String)" & vbNewLine
    instructions = instructions & "      mName = value" & vbNewLine
    instructions = instructions & "   End Property" & vbNewLine & vbNewLine
    instructions = instructions & "   Property Get Name() As String" & vbNewLine
    instructions = instructions & "      Name = mName" & vbNewLine
    instructions = instructions & "   End Property" & vbNewLine & vbNewLine
    instructions = instructions & "5. Add Public methods:" & vbNewLine
    instructions = instructions & "   Public Function CalculateBonus() As Double" & vbNewLine
    instructions = instructions & "      CalculateBonus = mSalary * 0.1" & vbNewLine
    instructions = instructions & "   End Function" & vbNewLine & vbNewLine
    instructions = instructions & "6. Use in code:" & vbNewLine
    instructions = instructions & "   Dim emp As New clsEmployee" & vbNewLine
    instructions = instructions & "   emp.Name = ""John Smith""" & vbNewLine
    instructions = instructions & "   emp.Salary = 50000"

    MsgBox instructions, vbInformation, "Class Module Tutorial"
End Sub

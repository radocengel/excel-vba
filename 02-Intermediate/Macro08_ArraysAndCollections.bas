Attribute VB_Name = "Macro08_ArraysAndCollections"
'===============================================================================
' MACRO 08: Arrays and Collections
' Description: Working with arrays, dynamic arrays, and collections
' Difficulty: Intermediate
' Concepts: Arrays, ReDim, Collections, Dictionary objects
'===============================================================================

Sub BasicArrayExample()
    ' Demonstrate basic array usage
    Dim fruits(4) As String
    Dim i As Integer

    ' Populate array
    fruits(0) = "Apple"
    fruits(1) = "Banana"
    fruits(2) = "Orange"
    fruits(3) = "Grape"
    fruits(4) = "Mango"

    ' Write to Excel
    Range("A1").Value = "Fruits List"
    Range("A1").Font.Bold = True

    For i = 0 To 4
        Cells(i + 2, 1).Value = fruits(i)
    Next i

    MsgBox "Array of " & (UBound(fruits) - LBound(fruits) + 1) & " fruits written!", vbInformation
End Sub

Sub DynamicArray()
    ' Create and work with dynamic arrays
    Dim numbers() As Integer
    Dim size As Integer
    Dim i As Integer

    size = InputBox("How many random numbers to generate?", "Dynamic Array", "10")

    ' Dimension the array
    ReDim numbers(1 To size)

    ' Generate random numbers
    Randomize
    For i = 1 To size
        numbers(i) = Int(Rnd * 100) + 1 ' Random number 1-100
    Next i

    ' Write to Excel
    Range("A1:C1").Value = Array("Number", "Value", "Category")
    Range("A1:C1").Font.Bold = True

    For i = 1 To size
        Cells(i + 1, 1).Value = i
        Cells(i + 1, 2).Value = numbers(i)

        ' Categorize
        If numbers(i) >= 75 Then
            Cells(i + 1, 3).Value = "High"
            Cells(i + 1, 3).Interior.Color = RGB(255, 199, 206) ' Red
        ElseIf numbers(i) >= 50 Then
            Cells(i + 1, 3).Value = "Medium"
            Cells(i + 1, 3).Interior.Color = RGB(255, 235, 156) ' Yellow
        Else
            Cells(i + 1, 3).Value = "Low"
            Cells(i + 1, 3).Interior.Color = RGB(198, 239, 206) ' Green
        End If
    Next i

    Columns("A:C").AutoFit

    MsgBox size & " random numbers generated!", vbInformation
End Sub

Sub MultiDimensionalArray()
    ' Work with 2D arrays (like a table)
    Dim salesData(1 To 4, 1 To 3) As Variant
    Dim row As Integer
    Dim col As Integer

    ' Populate 2D array
    ' Row 1
    salesData(1, 1) = "John"
    salesData(1, 2) = "Q1"
    salesData(1, 3) = 50000
    ' Row 2
    salesData(2, 1) = "Sarah"
    salesData(2, 2) = "Q1"
    salesData(2, 3) = 62000
    ' Row 3
    salesData(3, 1) = "Mike"
    salesData(3, 2) = "Q1"
    salesData(3, 3) = 48000
    ' Row 4
    salesData(4, 1) = "Emily"
    salesData(4, 2) = "Q1"
    salesData(4, 3) = 71000

    ' Write headers
    Range("A1:C1").Value = Array("Salesperson", "Quarter", "Sales")
    Range("A1:C1").Font.Bold = True

    ' Write array to worksheet
    For row = 1 To 4
        For col = 1 To 3
            Cells(row + 1, col).Value = salesData(row, col)
        Next col
    Next row

    ' Format sales column
    Range("C2:C5").NumberFormat = "$#,##0"

    Columns("A:C").AutoFit

    MsgBox "2D array data written to worksheet!", vbInformation
End Sub

Sub ArrayFromRange()
    ' Read range into array for fast processing
    Dim dataArray As Variant
    Dim i As Long
    Dim total As Double
    Dim avg As Double

    ' Create sample data
    Range("A1").Value = "Values"
    Range("A1").Font.Bold = True
    Range("A2:A11").Formula = "=RANDBETWEEN(1,100)"

    ' Read range into array (much faster than looping through cells)
    dataArray = Range("A2:A11").Value

    ' Process array
    For i = 1 To UBound(dataArray, 1)
        total = total + dataArray(i, 1)
    Next i

    avg = total / UBound(dataArray, 1)

    ' Display results
    Range("C1").Value = "Statistics"
    Range("C1").Font.Bold = True
    Range("C2").Value = "Count:"
    Range("D2").Value = UBound(dataArray, 1)
    Range("C3").Value = "Total:"
    Range("D3").Value = total
    Range("C4").Value = "Average:"
    Range("D4").Value = avg
    Range("D3:D4").NumberFormat = "0.00"

    Columns("A:D").AutoFit

    MsgBox "Array processing complete!" & vbNewLine & _
           "Processed " & UBound(dataArray, 1) & " values", vbInformation
End Sub

Sub CollectionExample()
    ' Work with Collection object
    Dim employees As Collection
    Dim emp As Variant
    Dim i As Integer

    ' Create collection
    Set employees = New Collection

    ' Add items to collection
    employees.Add "John Smith"
    employees.Add "Sarah Johnson"
    employees.Add "Mike Davis"
    employees.Add "Emily Brown"
    employees.Add "Tom Wilson"

    ' Write to worksheet
    Range("A1").Value = "Employee List (Collection)"
    Range("A1").Font.Bold = True

    i = 2
    For Each emp In employees
        Cells(i, 1).Value = emp
        i = i + 1
    Next emp

    ' Collection info
    Range("C1").Value = "Collection Info"
    Range("C1").Font.Bold = True
    Range("C2").Value = "Count:"
    Range("D2").Value = employees.count

    Columns("A:D").AutoFit

    MsgBox "Collection contains " & employees.count & " employees!", vbInformation
End Sub

Sub DictionaryExample()
    ' Use Dictionary for key-value pairs (like a hash map)
    Dim productPrices As Object
    Dim product As Variant
    Dim i As Integer

    ' Create dictionary
    Set productPrices = CreateObject("Scripting.Dictionary")

    ' Add key-value pairs
    productPrices.Add "Laptop", 899.99
    productPrices.Add "Mouse", 24.99
    productPrices.Add "Keyboard", 79.99
    productPrices.Add "Monitor", 299.99
    productPrices.Add "Headphones", 149.99

    ' Write to worksheet
    Range("A1:B1").Value = Array("Product", "Price")
    Range("A1:B1").Font.Bold = True

    i = 2
    For Each product In productPrices.Keys
        Cells(i, 1).Value = product
        Cells(i, 2).Value = productPrices(product)
        Cells(i, 2).NumberFormat = "$#,##0.00"
        i = i + 1
    Next product

    Columns("A:B").AutoFit

    ' Demonstrate lookup
    Dim searchProduct As String
    searchProduct = "Laptop"

    If productPrices.Exists(searchProduct) Then
        MsgBox "Price of " & searchProduct & ": $" & _
               Format(productPrices(searchProduct), "0.00"), vbInformation
    End If
End Sub

Sub SortArray()
    ' Sort an array using bubble sort algorithm
    Dim numbers() As Variant
    Dim i As Integer
    Dim j As Integer
    Dim temp As Integer
    Dim swapped As Boolean

    ' Create unsorted array
    numbers = Array(64, 34, 25, 12, 22, 11, 90, 88, 45, 50)

    ' Write unsorted data
    Range("A1").Value = "Unsorted"
    Range("A1").Font.Bold = True
    For i = 0 To UBound(numbers)
        Cells(i + 2, 1).Value = numbers(i)
    Next i

    ' Bubble sort algorithm
    For i = LBound(numbers) To UBound(numbers) - 1
        swapped = False
        For j = LBound(numbers) To UBound(numbers) - i - 1
            If numbers(j) > numbers(j + 1) Then
                ' Swap
                temp = numbers(j)
                numbers(j) = numbers(j + 1)
                numbers(j + 1) = temp
                swapped = True
            End If
        Next j
        If Not swapped Then Exit For
    Next i

    ' Write sorted data
    Range("B1").Value = "Sorted"
    Range("B1").Font.Bold = True
    For i = 0 To UBound(numbers)
        Cells(i + 2, 2).Value = numbers(i)
    Next i

    Columns("A:B").AutoFit

    MsgBox "Array sorted using bubble sort algorithm!", vbInformation
End Sub

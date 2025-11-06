Attribute VB_Name = "Macro15_APIIntegration"
'===============================================================================
' MACRO 15: API Integration and Web Services
' Description: Connect to web APIs, parse JSON, automate web data retrieval
' Difficulty: Advanced
' Concepts: HTTP requests, JSON parsing, REST APIs, web scraping
'===============================================================================

' NOTE: These examples demonstrate API concepts
' Actual API calls require:
' - Microsoft XML, v6.0 reference (Tools > References)
' - Valid API endpoints and keys
' - Internet connectivity

'===============================================================================
' HTTP REQUEST EXAMPLES
'===============================================================================

Sub DemoHTTPRequest()
    ' Demonstrate making HTTP requests
    ' NOTE: This is a conceptual demonstration

    On Error GoTo ErrorHandler

    Dim http As Object
    Dim url As String
    Dim response As String

    ' Create HTTP request object
    Set http = CreateObject("MSXML2.XMLHTTP")

    ' Example API endpoint (this is just an example)
    url = "https://api.example.com/data"

    ' Conceptual demonstration of GET request
    ' In real scenario: http.Open "GET", url, False
    ' http.setRequestHeader "Content-Type", "application/json"
    ' http.send
    ' response = http.responseText

    ' Display information
    Range("A1").Value = "API REQUEST DEMONSTRATION"
    Range("A1").Font.Size = 14
    Range("A1").Font.Bold = True

    Range("A3").Value = "HTTP Methods:"
    Range("A3").Font.Bold = True

    Range("A4").Value = "GET"
    Range("B4").Value = "Retrieve data from API"

    Range("A5").Value = "POST"
    Range("B5").Value = "Send data to API to create new resource"

    Range("A6").Value = "PUT"
    Range("B6").Value = "Update existing resource"

    Range("A7").Value = "DELETE"
    Range("B7").Value = "Delete resource"

    Range("A9").Value = "Common HTTP Status Codes:"
    Range("A9").Font.Bold = True

    Range("A10:B10").Value = Array("200", "OK - Request successful")
    Range("A11:B11").Value = Array("201", "Created - Resource created successfully")
    Range("A12:B12").Value = Array("400", "Bad Request - Invalid request")
    Range("A13:B13").Value = Array("401", "Unauthorized - Authentication required")
    Range("A14:B14").Value = Array("404", "Not Found - Resource doesn't exist")
    Range("A15:B15").Value = Array("500", "Internal Server Error - Server error")

    Columns("A:B").AutoFit

    MsgBox "HTTP request concepts demonstrated!" & vbNewLine & vbNewLine & _
           "Actual API calls require:" & vbNewLine & _
           "- MSXML2.XMLHTTP object" & vbNewLine & _
           "- Valid API endpoint" & vbNewLine & _
           "- API authentication (often API key)", vbInformation

    Exit Sub

ErrorHandler:
    MsgBox "This is a demonstration of API concepts." & vbNewLine & _
           "Actual API integration requires proper setup.", vbInformation
End Sub

Sub DemoJSONParsing()
    ' Demonstrate JSON data structure and parsing
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ' Title
    ws.Range("A1").Value = "JSON DATA STRUCTURE EXAMPLES"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    ' Example 1: Simple JSON Object
    ws.Range("A3").Value = "Example 1: Simple JSON Object"
    ws.Range("A3").Font.Bold = True

    ws.Range("A4").Value = "{"
    ws.Range("A5").Value = "  ""name"": ""John Smith"","
    ws.Range("A6").Value = "  ""age"": 30,"
    ws.Range("A7").Value = "  ""city"": ""New York"""
    ws.Range("A8").Value = "}"

    ws.Range("A4:A8").Font.Name = "Courier New"
    ws.Range("A4:A8").Interior.Color = RGB(240, 240, 240)

    ' Example 2: JSON Array
    ws.Range("A10").Value = "Example 2: JSON Array"
    ws.Range("A10").Font.Bold = True

    ws.Range("A11").Value = "["
    ws.Range("A12").Value = "  {""id"": 1, ""product"": ""Laptop"", ""price"": 899.99},"
    ws.Range("A13").Value = "  {""id"": 2, ""product"": ""Mouse"", ""price"": 24.99},"
    ws.Range("A14").Value = "  {""id"": 3, ""product"": ""Keyboard"", ""price"": 79.99}"
    ws.Range("A15").Value = "]"

    ws.Range("A11:A15").Font.Name = "Courier New"
    ws.Range("A11:A15").Interior.Color = RGB(240, 240, 240)

    ' Example 3: Nested JSON
    ws.Range("A17").Value = "Example 3: Nested JSON"
    ws.Range("A17").Font.Bold = True

    ws.Range("A18").Value = "{"
    ws.Range("A19").Value = "  ""customer"": {"
    ws.Range("A20").Value = "    ""name"": ""ABC Corp"","
    ws.Range("A21").Value = "    ""email"": ""info@abccorp.com"""
    ws.Range("A22").Value = "  },"
    ws.Range("A23").Value = "  ""orders"": ["
    ws.Range("A24").Value = "    {""id"": 101, ""total"": 1500},"
    ws.Range("A25").Value = "    {""id"": 102, ""total"": 2300}"
    ws.Range("A26").Value = "  ]"
    ws.Range("A27").Value = "}"

    ws.Range("A18:A27").Font.Name = "Courier New"
    ws.Range("A18:A27").Interior.Color = RGB(240, 240, 240)

    ' Parsing tips
    ws.Range("C3").Value = "JSON PARSING TIPS:"
    ws.Range("C3").Font.Bold = True

    ws.Range("C4").Value = "• Use JsonConverter library for VBA"
    ws.Range("C5").Value = "• Or parse manually with Split/Mid functions"
    ws.Range("C6").Value = "• JSON.parse() in JavaScript-like syntax"
    ws.Range("C7").Value = "• Access nested properties with dot notation"
    ws.Range("C8").Value = "• Arrays are accessed by index"

    ws.Columns("A:C").AutoFit
    ws.Range("A4:A27").ColumnWidth = 50

    MsgBox "JSON structure examples created!" & vbNewLine & vbNewLine & _
           "JSON (JavaScript Object Notation) is the standard format" & vbNewLine & _
           "for API data exchange.", vbInformation
End Sub

Sub SimulateAPIDataImport()
    ' Simulate importing data from an API
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ' API Info
    ws.Range("A1").Value = "SIMULATED API DATA IMPORT"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    ws.Range("A2").Value = "API Endpoint: https://api.example.com/products"
    ws.Range("A2").Font.Italic = True

    ws.Range("A3").Value = "Method: GET"
    ws.Range("A3").Font.Italic = True

    ' Simulated API response (would come from actual API)
    ws.Range("A5:D5").Value = Array("ID", "Product Name", "Price", "Stock")
    ws.Range("A5:D5").Font.Bold = True
    ws.Range("A5:D5").Interior.Color = RGB(217, 217, 217)

    ' Simulated data
    ws.Range("A6:D6").Value = Array(1, "Laptop", 899.99, 15)
    ws.Range("A7:D7").Value = Array(2, "Mouse", 24.99, 50)
    ws.Range("A8:D8").Value = Array(3, "Keyboard", 79.99, 30)
    ws.Range("A9:D9").Value = Array(4, "Monitor", 299.99, 8)
    ws.Range("A10:D10").Value = Array(5, "Headphones", 149.99, 22)

    ' Format
    ws.Range("C6:C10").NumberFormat = "$#,##0.00"
    ws.Range("A5:D10").Borders.LineStyle = xlContinuous

    ' Metadata
    ws.Range("F5").Value = "Response Metadata:"
    ws.Range("F5").Font.Bold = True
    ws.Range("F6").Value = "Status Code:"
    ws.Range("G6").Value = "200 OK"
    ws.Range("F7").Value = "Records:"
    ws.Range("G7").Value = 5
    ws.Range("F8").Value = "Response Time:"
    ws.Range("G8").Value = "245 ms"
    ws.Range("F9").Value = "Timestamp:"
    ws.Range("G9").Value = Now
    ws.Range("G9").NumberFormat = "yyyy-mm-dd hh:mm:ss"

    ws.Columns("A:G").AutoFit

    MsgBox "API data import simulated!" & vbNewLine & vbNewLine & _
           "In a real scenario, this data would be retrieved from" & vbNewLine & _
           "a live API using HTTP GET request.", vbInformation
End Sub

Sub CreateAPIRequestTemplate()
    ' Create a template for API requests
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ws.Range("A1").Value = "VBA API REQUEST TEMPLATE"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    ' Code template
    Dim code As Variant
    code = Array( _
        "Sub CallAPI()", _
        "    Dim http As Object", _
        "    Dim url As String", _
        "    Dim apiKey As String", _
        "    Dim response As String", _
        "    ", _
        "    ' Create HTTP object", _
        "    Set http = CreateObject(""MSXML2.XMLHTTP"")", _
        "    ", _
        "    ' Configure request", _
        "    url = ""https://api.example.com/endpoint""", _
        "    apiKey = ""your_api_key_here""", _
        "    ", _
        "    ' Make GET request", _
        "    http.Open ""GET"", url, False", _
        "    http.setRequestHeader ""Authorization"", ""Bearer "" & apiKey", _
        "    http.setRequestHeader ""Content-Type"", ""application/json""", _
        "    http.send", _
        "    ", _
        "    ' Get response", _
        "    If http.Status = 200 Then", _
        "        response = http.responseText", _
        "        ' Parse response (would use JSON parser here)", _
        "        MsgBox ""Success: "" & response", _
        "    Else", _
        "        MsgBox ""Error: "" & http.Status & "" - "" & http.statusText", _
        "    End If", _
        "End Sub" _
    )

    Dim i As Long
    For i = 0 To UBound(code)
        ws.Cells(i + 3, 1).Value = code(i)
    Next i

    ws.Range("A3:A" & (UBound(code) + 3)).Font.Name = "Courier New"
    ws.Range("A3:A" & (UBound(code) + 3)).Font.Size = 10
    ws.Range("A3:A" & (UBound(code) + 3)).Interior.Color = RGB(240, 240, 240)

    ' Notes
    Dim noteRow As Long
    noteRow = UBound(code) + 5

    ws.Cells(noteRow, 1).Value = "IMPORTANT NOTES:"
    ws.Cells(noteRow, 1).Font.Bold = True

    ws.Cells(noteRow + 1, 1).Value = "1. Add reference: Tools > References > Microsoft XML, v6.0"
    ws.Cells(noteRow + 2, 1).Value = "2. Replace URL with actual API endpoint"
    ws.Cells(noteRow + 3, 1).Value = "3. Add your API key (never share publicly)"
    ws.Cells(noteRow + 4, 1).Value = "4. Install JSON parser library for parsing response"
    ws.Cells(noteRow + 5, 1).Value = "5. Add error handling for production use"

    ws.Columns("A:A").ColumnWidth = 70

    MsgBox "API request template created!" & vbNewLine & vbNewLine & _
           "Use this as a starting point for your API integrations.", vbInformation
End Sub

Sub PopularAPIExamples()
    ' Show examples of popular APIs
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ws.Range("A1").Value = "POPULAR API INTEGRATION EXAMPLES"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    ' Headers
    ws.Range("A3:D3").Value = Array("API", "Use Case", "Authentication", "Example Endpoint")
    ws.Range("A3:D3").Font.Bold = True
    ws.Range("A3:D3").Interior.Color = RGB(217, 217, 217)

    ' API examples
    ws.Range("A4").Value = "OpenWeatherMap"
    ws.Range("B4").Value = "Weather data"
    ws.Range("C4").Value = "API Key"
    ws.Range("D4").Value = "api.openweathermap.org/data/2.5/weather"

    ws.Range("A5").Value = "Google Maps"
    ws.Range("B5").Value = "Geocoding, directions"
    ws.Range("C5").Value = "API Key"
    ws.Range("D5").Value = "maps.googleapis.com/maps/api/geocode"

    ws.Range("A6").Value = "Alpha Vantage"
    ws.Range("B6").Value = "Stock market data"
    ws.Range("C6").Value = "API Key"
    ws.Range("D6").Value = "www.alphavantage.co/query"

    ws.Range("A7").Value = "NewsAPI"
    ws.Range("B7").Value = "News articles"
    ws.Range("C7").Value = "API Key"
    ws.Range("D7").Value = "newsapi.org/v2/everything"

    ws.Range("A8").Value = "GitHub"
    ws.Range("B8").Value = "Repository data"
    ws.Range("C8").Value = "OAuth / Token"
    ws.Range("D8").Value = "api.github.com/repos"

    ws.Range("A9").Value = "Twitter (X)"
    ws.Range("B9").Value = "Social media data"
    ws.Range("C9").Value = "OAuth 2.0"
    ws.Range("D9").Value = "api.twitter.com/2/tweets"

    ws.Range("A10").Value = "Stripe"
    ws.Range("B10").Value = "Payment processing"
    ws.Range("C10").Value = "API Key"
    ws.Range("D10").Value = "api.stripe.com/v1/charges"

    ws.Range("A11").Value = "SendGrid"
    ws.Range("B11").Value = "Email delivery"
    ws.Range("C11").Value = "API Key"
    ws.Range("D11").Value = "api.sendgrid.com/v3/mail/send"

    ' Format
    ws.Range("A3:D11").Borders.LineStyle = xlContinuous
    ws.Columns("A:D").AutoFit
    ws.Range("D4:D11").ColumnWidth = 40

    ' Notes
    ws.Range("A13").Value = "Getting Started with APIs:"
    ws.Range("A13").Font.Bold = True
    ws.Range("A14").Value = "1. Sign up for API service and get API key"
    ws.Range("A15").Value = "2. Read API documentation"
    ws.Range("A16").Value = "3. Test with simple GET requests first"
    ws.Range("A17").Value = "4. Handle rate limits and errors"
    ws.Range("A18").Value = "5. Keep API keys secure (don't share in code)"

    MsgBox "Popular API examples created!" & vbNewLine & vbNewLine & _
           "These APIs can be integrated with Excel VBA" & vbNewLine & _
           "for powerful automation.", vbInformation
End Sub

Sub APIConcepts()
    ' Explain key API concepts
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ws.Cells.Clear

    ws.Range("A1").Value = "API INTEGRATION CONCEPTS"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True

    ws.Range("A3").Value = "REST API"
    ws.Range("A3").Font.Bold = True
    ws.Range("A4").Value = "Representational State Transfer - most common API type"
    ws.Range("A5").Value = "Uses HTTP methods (GET, POST, PUT, DELETE)"
    ws.Range("A6").Value = "Returns data in JSON or XML format"

    ws.Range("A8").Value = "API Endpoint"
    ws.Range("A8").Font.Bold = True
    ws.Range("A9").Value = "URL where API service can be accessed"
    ws.Range("A10").Value = "Example: https://api.example.com/v1/users/123"

    ws.Range("A12").Value = "API Key / Authentication"
    ws.Range("A12").Font.Bold = True
    ws.Range("A13").Value = "Credentials to identify and authorize your application"
    ws.Range("A14").Value = "Common types: API Key, OAuth, Bearer Token"

    ws.Range("A16").Value = "Rate Limiting"
    ws.Range("A16").Font.Bold = True
    ws.Range("A17").Value = "Restrictions on number of requests per time period"
    ws.Range("A18").Value = "Example: 1000 requests per hour"

    ws.Range("A20").Value = "Response Codes"
    ws.Range("A20").Font.Bold = True
    ws.Range("A21").Value = "2xx = Success, 4xx = Client Error, 5xx = Server Error"

    ws.Range("A23").Value = "JSON (JavaScript Object Notation)"
    ws.Range("A23").Font.Bold = True
    ws.Range("A24").Value = "Standard format for API data exchange"
    ws.Range("A25").Value = "Lightweight and easy to parse"

    ws.Columns("A:A").ColumnWidth = 60

    MsgBox "API concepts guide created!", vbInformation
End Sub

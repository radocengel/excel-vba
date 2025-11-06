# Level 1: Basic Macros

## Overview
These macros introduce fundamental VBA concepts and are perfect for beginners.

## Macros Included

### Macro 01: Hello World & Message Boxes
**File:** `Macro01_HelloWorld.bas`

**Subroutines:**
- `HelloWorld()` - Classic first program with a message box
- `PersonalizedGreeting()` - Get user input and display custom greeting
- `MessageBoxTypes()` - Different message box styles (Info, Warning, Error, Yes/No)
- `CurrentDateTime()` - Display formatted date and time

**Concepts Learned:**
- MsgBox function
- InputBox function
- String concatenation
- Date formatting
- VbMsgBoxResult

---

### Macro 02: Basic Cell Manipulation
**File:** `Macro02_CellManipulation.bas`

**Subroutines:**
- `WriteToCells()` - Write data to cells using Range and Cells methods
- `ReadFromCells()` - Read values from cells
- `CalculateTotals()` - Calculate totals and find last row
- `ClearData()` - Clear worksheet with confirmation

**Concepts Learned:**
- Range object
- Cells property
- Value property
- Finding last row
- Basic calculations

---

### Macro 03: Basic Cell Formatting
**File:** `Macro03_FormattingBasics.bas`

**Subroutines:**
- `FormatHeaders()` - Create professional header row
- `AddSampleData()` - Add sample employee data
- `ApplyAlternatingRows()` - Zebra striping for readability
- `AddBorders()` - Add borders to tables
- `CompleteTableFormat()` - Run all formatting in sequence

**Concepts Learned:**
- Font properties (Bold, Size, Color)
- Interior.Color (RGB values)
- HorizontalAlignment and VerticalAlignment
- Borders
- NumberFormat
- ScreenUpdating

---

### Macro 04: Basic Loops and Iteration
**File:** `Macro04_LoopsBasics.bas`

**Subroutines:**
- `SimpleForLoop()` - Basic For...Next loop
- `MultiplicationTable()` - Nested loops to create multiplication table
- `LoopWithStep()` - Using Step keyword to skip values
- `DoWhileLoop()` - Do While loop demonstration
- `LoopThroughRange()` - For Each loop through cells

**Concepts Learned:**
- For...Next loops
- Nested loops
- Step keyword
- Do While loops
- For Each loops
- Conditional highlighting

---

### Macro 05: Worksheet Navigation
**File:** `Macro05_WorksheetNavigation.bas`

**Subroutines:**
- `CreateNewWorksheets()` - Create multiple named sheets
- `NavigateBetweenSheets()` - Activate and work with different sheets
- `CopyDataBetweenSheets()` - Copy data between worksheets
- `LoopThroughAllSheets()` - Display information about all sheets
- `RenameCurrentSheet()` - Rename active worksheet
- `DeleteUnusedSheets()` - Delete sheets with confirmation

**Concepts Learned:**
- Worksheets collection
- Worksheet.Add method
- Worksheet.Name property
- Activate method
- Copying data between sheets
- Error handling with On Error Resume Next
- DisplayAlerts property

---

## How to Practice

1. **Start with Macro 01** - Get comfortable with message boxes and user input
2. **Move to Macro 02** - Learn to read and write cell data
3. **Try Macro 03** - Make your data look professional
4. **Practice Macro 04** - Master loops for automation
5. **Finish with Macro 05** - Manage multiple worksheets

## Tips for Beginners

- Press `Alt + F11` to open the VBA Editor
- Use `F5` to run the current macro
- Use `F8` to step through code line by line
- Hover over variables to see their values while debugging
- Add `Debug.Print` statements to view values in the Immediate Window (`Ctrl + G`)

## Next Steps

Once you're comfortable with these basics, move on to **02-Intermediate** for more advanced data manipulation and automation techniques.

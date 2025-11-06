# Level 2: Intermediate Macros

## Overview
These macros build on basic concepts and introduce more advanced data manipulation, business logic, and file operations.

## Macros Included

### Macro 06: Data Validation and Cleaning
**File:** `Macro06_DataValidation.bas`

**Subroutines:**
- `ValidateEmailAddresses()` - Validate email format and highlight results
- `IsValidEmail()` - Custom function to check email validity
- `CleanPhoneNumbers()` - Format phone numbers consistently
- `FormatPhoneNumber()` - Custom function to clean phone format
- `RemoveDuplicates()` - Find and highlight duplicate entries
- `TrimAllCells()` - Remove extra whitespace

**Concepts Learned:**
- Data validation techniques
- Custom functions
- String manipulation (InStr, Mid, Left, Right)
- Dictionary object for duplicate detection
- Pattern matching

---

### Macro 07: Advanced Conditional Logic
**File:** `Macro07_ConditionalLogic.bas`

**Subroutines:**
- `GradeCalculator()` - Convert scores to letter grades
- `EmployeeBonus()` - Multi-criteria bonus calculation
- `SelectCaseExample()` - Demonstrate Select Case statement
- `CategorizeExpenses()` - Categorize by amount ranges
- `NestedConditions()` - Complex nested If logic for loan approval

**Concepts Learned:**
- Complex If-Then-Else statements
- Select Case for multiple conditions
- Logical operators (And, Or)
- Nested conditional logic
- Multi-criteria decision making

---

### Macro 08: Arrays and Collections
**File:** `Macro08_ArraysAndCollections.bas`

**Subroutines:**
- `BasicArrayExample()` - Fixed-size array basics
- `DynamicArray()` - ReDim and dynamic sizing
- `MultiDimensionalArray()` - 2D arrays for table data
- `ArrayFromRange()` - Fast data processing with arrays
- `CollectionExample()` - Collection object usage
- `DictionaryExample()` - Key-value pairs with Dictionary
- `SortArray()` - Bubble sort algorithm

**Concepts Learned:**
- Array declaration and indexing
- Dynamic arrays with ReDim
- Multi-dimensional arrays
- For Each loops
- Collection object
- Dictionary object (Scripting.Dictionary)
- Sorting algorithms

---

### Macro 09: File and Folder Operations
**File:** `Macro09_FileOperations.bas`

**Subroutines:**
- `ExportToCSV()` - Export data to CSV file
- `ImportFromCSV()` - Import CSV data into Excel
- `WriteToTextFile()` - Create formatted text files
- `ReadFromTextFile()` - Read text file content
- `ListFilesInFolder()` - Display folder contents
- `BackupWorkbook()` - Create timestamped backup
- `CheckFileExists()` - Verify file existence and properties

**Concepts Learned:**
- File I/O operations (Open, Print, Close)
- FileSystemObject
- File dialogs (GetOpenFilename, GetSaveAsFilename)
- CSV parsing with Split function
- File and folder properties
- Working with file paths

---

### Macro 10: Dynamic Reporting and Dashboards
**File:** `Macro10_DynamicReporting.bas`

**Subroutines:**
- `CreateSalesReport()` - Comprehensive formatted report
- `ProductSummary()` - Pivot-like data aggregation
- `CreateDashboard()` - KPI dashboard with cards
- `MonthlyTrendReport()` - Trend analysis with % change
- `ExportReport()` - Export formatted report to new workbook

**Concepts Learned:**
- Report generation and formatting
- Data aggregation techniques
- KPI visualization
- Dynamic formulas
- Color-coded conditional displays
- Professional report layouts
- Exporting formatted workbooks

---

## Skills Progression

By completing these intermediate macros, you'll master:
- ✅ Data validation and cleaning techniques
- ✅ Complex business logic implementation
- ✅ Arrays and collections for efficient data handling
- ✅ File system operations
- ✅ Professional report generation
- ✅ Dictionary objects for lookups
- ✅ Custom functions
- ✅ Error checking and data quality

## Practice Recommendations

1. **Start with Macro 06** - Learn to validate and clean data
2. **Progress to Macro 07** - Master complex decision logic
3. **Study Macro 08** - Understand arrays for performance
4. **Explore Macro 09** - Work with external files
5. **Complete with Macro 10** - Build professional reports

## Real-World Applications

- Customer data validation and cleanup
- Automated financial calculations
- Bulk data import/export operations
- Monthly/quarterly reporting
- Dashboard creation for management

## Next Steps

Ready for advanced topics? Move on to **03-Advanced** for:
- User Forms and custom interfaces
- Advanced error handling
- Database connections
- API integration
- Custom Excel Add-ins

# 📊 Excel — Complete Data Analysis Notes

> **Excel Fundamentals & Data Analysis Reference**
>
> A structured reference covering Excel basics, formulas, functions, data cleaning, tables, PivotTables, charts, validation, shortcuts, and practical data-analysis techniques.

---

## 📚 Table of Contents

1. [Excel Basics](#1-excel-basics)
2. [Data Types](#2-data-types)
3. [Cell References](#3-cell-references)
4. [Operators](#4-operators)
5. [Formulas](#5-formulas)
6. [Basic Functions](#6-basic-functions)
7. [Logical Functions](#7-logical-functions)
8. [Conditional Functions](#8-conditional-functions)
9. [Text Functions](#9-text-functions)
10. [Date & Time](#10-date--time)
11. [Lookup & Reference](#11-lookup--reference)
12. [Mathematical & Statistical Functions](#12-mathematical--statistical-functions)
13. [Dynamic Array Functions](#13-dynamic-array-functions)
14. [Excel Range](#14-excel-range)
15. [Excel Table](#15-excel-table)
16. [Data Cleaning](#16-data-cleaning)
17. [Sorting & Filtering](#17-sorting--filtering)
18. [Conditional Formatting](#18-conditional-formatting)
19. [Data Validation](#19-data-validation)
20. [PivotTable](#20-pivottable)
21. [PivotChart](#21-pivotchart)
22. [Charts](#22-charts)
23. [Excel Functions for Data Analysis](#23-excel-functions-for-data-analysis)
24. [Error Types](#24-error-types)
25. [Useful Excel Shortcuts](#25-useful-excel-shortcuts)
26. [Practical Examples](#26-practical-examples)
27. [Tasks & Assignments](#27-tasks--assignments)

---

# 1. Excel Basics

Excel organizes data inside workbooks, worksheets, rows, columns, cells, and ranges.

### 📘 Workbook
The complete Excel file. It can contain multiple worksheets.

**Example:** `Sales_Analysis.xlsx`

### 📄 Worksheet
A single sheet inside a workbook where data is stored and analyzed.

### ➡️ Row
A horizontal line of cells identified by numbers.

**Example:** Row `5`

### ⬇️ Column
A vertical line of cells identified by letters.

**Example:** Column `C`

### 🔲 Cell
The intersection of a row and a column.

**Example:** `C5`

### 📦 Range
A group of cells.

**Example:** `A1:C10`

---

# 2. Data Types

Correct data types are important because Excel treats each type differently.

| Data Type | Example | Common Use |
|---|---|---|
| Text | `Ahmed` | Names, categories |
| Number | `1500` | Quantities, prices |
| Date | `19/08/2026` | Transactions |
| Time | `14:30` | Time tracking |
| Percentage | `25%` | Growth, rates |
| Currency | `$1,500` | Revenue, cost |
| Boolean | `TRUE / FALSE` | Conditions |

> 💡 **Tip:** A value that looks like a number may actually be stored as text. This can cause formulas and sorting to behave unexpectedly.

---

# 3. Cell References

Cell references tell Excel which cells should be used in a formula.

### 🔹 Relative Reference

Changes when the formula is copied.

```excel
=A2*B2
```

Copying it one row down becomes:

```excel
=A3*B3
```

### 🔒 Absolute Reference

Does not change when copied.

```excel
=A2*$B$1
```

`$B$1` remains fixed.

### 🔀 Mixed Reference

One part is fixed and the other can change.

```excel
=$A2
=A$2
```

- `$A2` → column fixed, row changes.
- `A$2` → row fixed, column changes.

---

# 4. Operators

Operators tell Excel what operation to perform.

### ➕ Arithmetic Operators

| Operator | Meaning | Example |
|---|---|---|
| `+` | Addition | `A1+B1` |
| `-` | Subtraction | `A1-B1` |
| `*` | Multiplication | `A1*B1` |
| `/` | Division | `A1/B1` |
| `^` | Power | `A1^2` |
| `%` | Percentage | `10%` |

### ⚖️ Comparison Operators

```text
=     Equal
<>    Not equal
>     Greater than
<     Less than
>=    Greater than or equal
<=    Less than or equal
```

Example:

```excel
=A2>=100
```

### 🧠 Logical Operators

Excel commonly combines conditions with:

```excel
AND()
OR()
NOT()
```

### 🔤 Text Operator

`&` joins text.

```excel
=A2&" "&B2
```

Result:

```text
Ahmed Mohamed
```

---

# 5. Formulas

A formula normally starts with `=`.

### Basic Structure

```excel
=SUM(A1:A10)
```

### Order of Operations

Excel generally follows:

1. Parentheses `()`
2. Exponents `^`
3. Multiplication / Division `* /`
4. Addition / Subtraction `+ -`

Example:

```excel
=10+5*2
```

Result:

```text
20
```

But:

```excel
=(10+5)*2
```

Result:

```text
30
```

### 🪆 Nested Formulas

A formula can contain another function.

```excel
=IF(AVERAGE(B2:B10)>=50,"Pass","Fail")
```

---

# 6. Basic Functions

| Function | Purpose | Example |
|---|---|---|
| `SUM` | Adds values | `=SUM(A2:A10)` |
| `AVERAGE` | Calculates average | `=AVERAGE(A2:A10)` |
| `MIN` | Smallest value | `=MIN(A2:A10)` |
| `MAX` | Largest value | `=MAX(A2:A10)` |
| `COUNT` | Counts numbers | `=COUNT(A2:A10)` |
| `COUNTA` | Counts non-empty cells | `=COUNTA(A2:A10)` |
| `COUNTBLANK` | Counts empty cells | `=COUNTBLANK(A2:A10)` |

> ⚠️ `COUNT` counts numeric values, while `COUNTA` counts cells containing any value.

---

# 7. Logical Functions

### IF

Returns one result when a condition is TRUE and another when FALSE.

```excel
=IF(B2>=50,"Pass","Fail")
```

### IFS

Tests multiple conditions.

```excel
=IFS(B2>=90,"A",B2>=80,"B",B2>=70,"C",TRUE,"D")
```

### AND

Returns TRUE when all conditions are TRUE.

```excel
=AND(B2>=50,C2="Yes")
```

### OR

Returns TRUE when at least one condition is TRUE.

```excel
=OR(B2>=90,C2="Yes")
```

### NOT

Reverses TRUE/FALSE.

```excel
=NOT(A2="Yes")
```

### IFERROR

Replaces any formula error with another result.

```excel
=IFERROR(A2/B2,0)
```

### IFNA

Handles specifically `#N/A`.

```excel
=IFNA(XLOOKUP(E2,A:A,B:B),"Not Found")
```

---

# 8. Conditional Functions

These functions calculate values based on conditions.

### COUNTIF

Counts cells matching one condition.

```excel
=COUNTIF(B2:B100,"Sales")
```

### COUNTIFS

Counts cells matching multiple conditions.

```excel
=COUNTIFS(B:B,"Sales",C:C,">10000")
```

### SUMIF

Adds values based on one condition.

```excel
=SUMIF(B:B,"Sales",C:C)
```

### SUMIFS

Adds values based on multiple conditions.

```excel
=SUMIFS(D:D,B:B,"Sales",C:C,">10000")
```

### AVERAGEIF

Calculates an average based on one condition.

```excel
=AVERAGEIF(B:B,"Sales",C:C)
```

### AVERAGEIFS

Calculates an average based on multiple conditions.

```excel
=AVERAGEIFS(D:D,B:B,"Sales",C:C,">10000")
```

---

# 9. Text Functions

Text functions are extremely useful for cleaning and transforming datasets.

| Function | Purpose |
|---|---|
| `LEFT` | Gets characters from the left |
| `RIGHT` | Gets characters from the right |
| `MID` | Gets characters from the middle |
| `LEN` | Counts characters |
| `TRIM` | Removes extra spaces |
| `UPPER` | Converts to uppercase |
| `LOWER` | Converts to lowercase |
| `PROPER` | Capitalizes words |
| `CONCAT` | Joins text |
| `TEXTJOIN` | Joins text with a delimiter |
| `FIND` | Finds text, case-sensitive |
| `SEARCH` | Finds text, not case-sensitive |
| `SUBSTITUTE` | Replaces matching text |
| `REPLACE` | Replaces text by position |
| `TEXT` | Formats a value as text |

### Examples

```excel
=LEFT(A2,3)
=RIGHT(A2,4)
=MID(A2,2,5)
=LEN(A2)
=TRIM(A2)
=UPPER(A2)
=LOWER(A2)
=PROPER(A2)
```

Join two cells:

```excel
=CONCAT(A2," ",B2)
```

Join a range:

```excel
=TEXTJOIN(", ",TRUE,A2:A10)
```

Format a number:

```excel
=TEXT(A2,"$#,##0")
```

> 💡 `FIND` is case-sensitive; `SEARCH` is not.

---

# 10. Date & Time

Excel stores dates as serial numbers, which allows calculations between dates.

| Function | Purpose |
|---|---|
| `TODAY()` | Current date |
| `NOW()` | Current date and time |
| `DATE()` | Creates a date |
| `YEAR()` | Extracts year |
| `MONTH()` | Extracts month |
| `DAY()` | Extracts day |
| `HOUR()` | Extracts hour |
| `MINUTE()` | Extracts minute |
| `SECOND()` | Extracts second |
| `DATEDIF()` | Calculates difference between dates |
| `DAYS()` | Number of days between dates |
| `EDATE()` | Moves date by months |
| `EOMONTH()` | Returns end of month |
| `WEEKDAY()` | Returns day-of-week number |
| `WEEKNUM()` | Returns week number |

### Examples

```excel
=TODAY()
=NOW()
=YEAR(A2)
=MONTH(A2)
=DAY(A2)
=DAYS(B2,A2)
=EDATE(A2,3)
=EOMONTH(A2,0)
=WEEKDAY(A2)
=WEEKNUM(A2)
```

Example:

```excel
=DATEDIF(A2,TODAY(),"Y")
```

Can calculate completed years between two dates.

---

# 11. Lookup & Reference

Lookup functions retrieve information from a dataset.

## XLOOKUP ⭐

Modern and flexible lookup function.

```excel
=XLOOKUP(E2,A2:A100,B2:B100,"Not Found")
```

Meaning:

- Search for `E2`
- Inside `A2:A100`
- Return the matching value from `B2:B100`
- Return `"Not Found"` if no match exists

## VLOOKUP

Searches vertically.

```excel
=VLOOKUP(E2,A2:D100,4,FALSE)
```

> ⚠️ VLOOKUP traditionally searches in the first column of the selected table and returns a value to the right.

## HLOOKUP

Searches horizontally.

```excel
=HLOOKUP(B1,A1:F5,4,FALSE)
```

## INDEX

Returns a value based on a row/column position.

```excel
=INDEX(B2:B10,5)
```

## MATCH

Returns the position of a value.

```excel
=MATCH(E2,A2:A100,0)
```

## INDEX + MATCH

A classic flexible lookup combination.

```excel
=INDEX(B2:B100,MATCH(E2,A2:A100,0))
```

---

# 12. Mathematical & Statistical Functions

| Function | Purpose |
|---|---|
| `ROUND` | Rounds normally |
| `ROUNDUP` | Always rounds upward |
| `ROUNDDOWN` | Always rounds downward |
| `INT` | Returns integer portion |
| `MOD` | Returns remainder |
| `ABS` | Absolute value |
| `MEDIAN` | Middle value |
| `LARGE` | nth largest value |
| `SMALL` | nth smallest value |
| `RANK` | Ranking |
| `COUNT` | Counts numbers |

### Examples

```excel
=ROUND(A2,2)
=ROUNDUP(A2,0)
=ROUNDDOWN(A2,0)
=INT(A2)
=MOD(A2,2)
=ABS(A2)
=MEDIAN(A2:A20)
=LARGE(A2:A20,3)
=SMALL(A2:A20,2)
=RANK(A2,A2:A20,0)
```

---

# 13. Dynamic Array Functions

Dynamic arrays can return multiple results from one formula.

### FILTER

Returns records meeting a condition.

```excel
=FILTER(A2:D100,C2:C100="Sales")
```

### SORT

Sorts a range.

```excel
=SORT(A2:D100,2,1)
```

### SORTBY

Sorts one range based on another range.

```excel
=SORTBY(A2:D100,D2:D100,-1)
```

### UNIQUE

Returns unique values.

```excel
=UNIQUE(A2:A100)
```

### SEQUENCE

Generates a sequence of numbers.

```excel
=SEQUENCE(10)
```

> 🚀 These functions are especially useful in modern Excel versions and can reduce the need for helper columns.

---

# 14. Excel Range

A range represents one or more cells.

### Single Cell

```text
A1
```

### Row Range

```text
A1:F1
```

### Column Range

```text
A:A
```

### Multiple Ranges

```excel
=SUM(A1:A10,C1:C10)
```

### Named Ranges

A range can be given a meaningful name.

Example:

```text
Sales_Data
```

Then:

```excel
=SUM(Sales_Data)
```

> 💡 Named ranges make complex workbooks easier to understand.

---

# 15. Excel Table

An Excel Table turns a dataset into a structured object.

### Creating a Table

Select your dataset and use:

```text
Ctrl + T
```

### Table Structure

A typical table contains:

- Headers
- Data rows
- Optional Total Row
- Filters
- Structured References

### Structured References

Instead of:

```excel
=SUM(C2:C100)
```

A Table can use:

```excel
=SUM(Sales[Revenue])
```

### Total Row

Useful for:

- Sum
- Average
- Count
- Minimum
- Maximum

### Sorting & Filtering

Tables automatically provide filter controls in headers.

### Table Formulas

When a formula is entered into a table column, Excel can automatically fill the column.

> ⭐ **Best practice:** Use Excel Tables for datasets that will grow over time.

---

# 16. Data Cleaning

Data cleaning prepares raw data for reliable analysis.

### Remove Duplicates

Removes repeated records.

### TRIM

Removes unnecessary spaces.

```excel
=TRIM(A2)
```

### CLEAN

Removes non-printable characters.

```excel
=CLEAN(A2)
```

### Find & Replace

Useful for correcting repeated values.

```text
Ctrl + H
```

### Text to Columns

Splits data into multiple columns.

Example:

```text
Ahmed Mohamed
```

can become:

```text
Ahmed | Mohamed
```

### Flash Fill

Excel detects a pattern and fills the remaining records.

```text
Ctrl + E
```

### Handling Blanks

Decide whether blanks mean:

- Missing data
- Not applicable
- Zero
- Unknown

Never automatically replace every blank with zero without understanding its meaning.

### Handling Errors

Common strategies:

```excel
=IFERROR(formula,"")
```

or

```excel
=IFNA(formula,"Not Found")
```

---

# 17. Sorting & Filtering

### Sort

Sort data:

- A → Z
- Z → A
- Smallest → Largest
- Largest → Smallest

### Multi-level Sort

Example:

1. Sort by Department
2. Then by Salary
3. Then by Employee Name

### Filter

Displays only records matching selected conditions.

### Advanced Filter

Useful for more complex filtering scenarios and extracting matching records.

> 💡 Filtering hides records; it does not delete them.

---

# 18. Conditional Formatting

Conditional Formatting visually highlights important patterns.

### Highlight Cells

Examples:

- Values greater than `10000`
- Dates before today
- Negative numbers

### Duplicate Values

Quickly identify repeated records.

### Top/Bottom Rules

Highlight:

- Top 10
- Bottom 10
- Top 10%
- Bottom 10%

### Data Bars

Visual bars represent the relative size of values.

### Color Scales

Uses colors to represent low → high values.

### Icon Sets

Adds icons such as:

- Arrows
- Ratings
- Traffic lights

### Formula-based Formatting

Example:

```excel
=$D2="Late"
```

This can highlight an entire row based on the value in column D.

---

# 19. Data Validation

Data Validation controls what users can enter.

### Drop-down List

Example:

```text
Sales
Marketing
HR
IT
```

### Whole Number

Restrict input to integers.

Example:

```text
1–100
```

### Decimal

Restrict decimal values.

### Date

Allow only dates within a specific range.

### Text Length

Restrict the number of characters.

### Custom Validation

Create a formula-based rule.

Example:

```excel
=COUNTIF($A:$A,A2)=1
```

Can help prevent duplicate entries.

> 🎯 Data Validation improves data consistency before analysis begins.

---

# 20. PivotTable

PivotTables are one of Excel's most powerful tools for data analysis.

They summarize large datasets without requiring many formulas.

## Main Areas

### Rows

Categorizes records vertically.

Example:

```text
Department
```

### Columns

Creates categories horizontally.

Example:

```text
Year
```

### Values

Contains calculations such as:

- Sum
- Count
- Average
- Minimum
- Maximum

### Filters

Filters the entire PivotTable.

### Slicers

Interactive visual filters.

### Grouping

Can group:

- Dates by Year / Quarter / Month
- Numbers into ranges

### Calculated Fields

Creates calculations based on PivotTable fields where supported.

### Value Field Settings

Change the calculation:

```text
Sum
Count
Average
Max
Min
% of Grand Total
Difference From
Running Total
```

### Refresh

When source data changes, refresh the PivotTable.

```text
Right Click → Refresh
```

> ⭐ **Typical Data Analysis Workflow:**
>
> `Raw Data → Clean Data → Table → PivotTable → PivotChart → Dashboard`

---

# 21. PivotChart

A PivotChart is a chart connected to a PivotTable.

It allows interactive visualization of summarized data.

Common uses:

- Sales by month
- Revenue by department
- Customers by region
- Product performance

PivotCharts work especially well with:

- PivotTable Filters
- Slicers
- Timelines

---

# 22. Charts

Charts turn numerical data into visual insights.

| Chart | Best Use |
|---|---|
| Column | Compare categories |
| Bar | Compare categories with long labels |
| Line | Trends over time |
| Pie | Simple part-to-whole |
| Area | Trends and cumulative magnitude |
| Scatter | Relationship between two variables |
| Combo | Compare different measures |

### 📊 Column Chart

Best for comparing categories.

### 📈 Line Chart

Best for time-series trends.

### 🥧 Pie Chart

Best when there are few categories and the part-to-whole relationship is important.

### 🔵 Scatter Chart

Useful for analyzing relationships such as:

```text
Advertising Spend ↔ Sales
```

### 🔀 Combo Chart

Combines chart types.

Example:

```text
Revenue → Column
Growth % → Line
```

> ⚠️ Avoid unnecessary 3D effects and excessive colors. The goal is to communicate the insight, not decorate the chart.

---

# 23. Excel Functions for Data Analysis

A strong Excel data analyst usually combines multiple categories of functions.

### 🔎 Data Retrieval

```excel
XLOOKUP
INDEX
MATCH
FILTER
```

### 📊 Aggregation

```excel
SUM
AVERAGE
COUNT
COUNTIF
COUNTIFS
SUMIF
SUMIFS
AVERAGEIF
AVERAGEIFS
```

### 🧹 Cleaning

```excel
TRIM
CLEAN
SUBSTITUTE
REPLACE
TEXT
```

### 🧠 Logic

```excel
IF
IFS
AND
OR
NOT
IFERROR
IFNA
```

### 📅 Time Analysis

```excel
TODAY
YEAR
MONTH
DAY
DATEDIF
EOMONTH
WEEKNUM
```

### 📈 Statistics

```excel
MEDIAN
LARGE
SMALL
RANK
```

> 🎯 The goal is not to memorize hundreds of functions. The important skill is knowing **which function solves which analytical problem**.

---

# 24. Error Types

Excel errors provide information about what went wrong.

| Error | Meaning |
|---|---|
| `#DIV/0!` | Division by zero |
| `#N/A` | Value not available / lookup not found |
| `#VALUE!` | Wrong type of value |
| `#REF!` | Invalid cell reference |
| `#NAME?` | Excel doesn't recognize a name/function |
| `#NUM!` | Invalid numeric result |
| `#NULL!` | Invalid intersection/operator usage |

### Example

```excel
=10/0
```

Returns:

```text
#DIV/0!
```

Handle it:

```excel
=IFERROR(10/0,0)
```

---

# 25. Useful Excel Shortcuts

| Shortcut | Action |
|---|---|
| `Ctrl + C` | Copy |
| `Ctrl + V` | Paste |
| `Ctrl + X` | Cut |
| `Ctrl + Z` | Undo |
| `Ctrl + Y` | Redo |
| `Ctrl + S` | Save |
| `Ctrl + F` | Find |
| `Ctrl + H` | Find & Replace |
| `Ctrl + A` | Select all |
| `Ctrl + T` | Create Table |
| `Ctrl + E` | Flash Fill |
| `Ctrl + 1` | Format Cells |
| `Ctrl + Arrow` | Move to edge of data |
| `Shift + Arrow` | Extend selection |
| `Ctrl + Shift + Arrow` | Select data region |
| `F2` | Edit active cell |
| `F4` | Toggle reference locking / repeat action |
| `Alt + =` | AutoSum |

### ⭐ High-value shortcuts for analysts

```text
Ctrl + T       → Table
Ctrl + Shift + L → Filters
Ctrl + Arrow   → Navigate dataset
Ctrl + 1       → Format Cells
Alt + =        → AutoSum
F4             → Lock references
Ctrl + E       → Flash Fill
```

---

# 26. Practical Examples

## Example 1 — Total Sales

Suppose:

| Product | Sales |
|---|---:|
| A | 1000 |
| B | 1500 |
| C | 2000 |

Formula:

```excel
=SUM(B2:B4)
```

Result:

```text
4500
```

---

## Example 2 — Pass / Fail

```excel
=IF(B2>=50,"Pass","Fail")
```

---

## Example 3 — Sales Performance

```excel
=IF(B2>=10000,"Excellent",IF(B2>=5000,"Good","Needs Improvement"))
```

---

## Example 4 — Total Sales for a Department

```excel
=SUMIF(A:A,"Sales",C:C)
```

---

## Example 5 — Find Employee Salary

```excel
=XLOOKUP(E2,A:A,C:C,"Not Found")
```

---

## Example 6 — Clean Employee Name

```excel
=PROPER(TRIM(A2))
```

---

## Example 7 — Extract First 3 Characters

```excel
=LEFT(A2,3)
```

---

## Example 8 — Find Employees Above a Salary

```excel
=FILTER(A2:D100,D2:D100>10000)
```

---

## Example 9 — Calculate Age

If date of birth is in `A2`:

```excel
=DATEDIF(A2,TODAY(),"Y")
```

---

## Example 10 — Sales Analysis Workflow

A realistic workflow can look like:

```text
Raw Dataset
     ↓
Inspect Data
     ↓
Remove Duplicates
     ↓
Clean Text
     ↓
Handle Missing Values
     ↓
Create Excel Table
     ↓
Use Formulas / Functions
     ↓
Create PivotTable
     ↓
Create PivotChart
     ↓
Build Dashboard
     ↓
Extract Insights
```

---


# 🧠 Excel Data Analysis Cheat Sheet

## Formula → Purpose

```text
SUM        → Total
AVERAGE    → Average
COUNT      → Count numbers
COUNTA     → Count non-empty cells
COUNTIF    → Count with condition
COUNTIFS   → Count with multiple conditions
SUMIF      → Sum with condition
SUMIFS     → Sum with multiple conditions
AVERAGEIF  → Average with condition
IF         → Decision
AND        → All conditions
OR         → Any condition
IFERROR    → Handle errors
XLOOKUP    → Lookup
INDEX/MATCH→ Flexible lookup
FILTER     → Return matching rows
UNIQUE     → Remove repeated values dynamically
SORT       → Sort data dynamically
TRIM       → Remove extra spaces
TEXTJOIN   → Combine text
DATEDIF    → Date difference
EOMONTH    → End of month
ROUND      → Rounding
MEDIAN     → Middle value
RANK       → Ranking
```

---

# 🎯 Recommended Excel Analysis Workflow

```text
1. Understand the dataset
        ↓
2. Check data types
        ↓
3. Clean the data
        ↓
4. Remove duplicates
        ↓
5. Handle blanks & errors
        ↓
6. Convert data to an Excel Table
        ↓
7. Apply formulas/functions
        ↓
8. Analyze using PivotTables
        ↓
9. Visualize using Charts
        ↓
10. Build Dashboard
        ↓
11. Extract Business Insights
```

---

## 🏁 Final Note

Excel is not just a spreadsheet application.

For a Data Analyst, Excel is a complete tool for:

**Data Entry → Data Cleaning → Data Transformation → Calculation → Analysis → Visualization → Reporting**

The most important skill is not memorizing every function.

> **Understand the problem → choose the right Excel tool → build the solution → interpret the result.**

---

### 📌 Learning Progress

- [ ] Excel Basics
- [ ] Data Types
- [ ] Cell References
- [ ] Operators & Formulas
- [ ] Basic Functions
- [ ] Logical Functions
- [ ] Conditional Functions
- [ ] Text Functions
- [ ] Date & Time Functions
- [ ] Lookup Functions
- [ ] Mathematical & Statistical Functions
- [ ] Dynamic Arrays
- [ ] Excel Tables
- [ ] Data Cleaning
- [ ] Sorting & Filtering
- [ ] Conditional Formatting
- [ ] Data Validation
- [ ] PivotTables
- [ ] PivotCharts
- [ ] Charts
- [ ] Practical Analysis
- [ ] Tasks & Assignments

---

**📖 Excel Fundamentals — Data Analysis Learning Notes**

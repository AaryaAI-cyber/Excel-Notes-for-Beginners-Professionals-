# 26 · Macros and VBA

> Automate repetitive Excel work by recording macros and writing small, safe VBA procedures.

| | |
|---|---|
| **Level** | 🔴 Advanced |
| **Best for** | Analysts · Finance · Operations · Software Engineers · Power Users |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 90–120 minutes |
| **Prerequisite** | Module 25 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of building a macro: record it, read the code, improve it, test it on a copy, and share it as a macro-enabled workbook from a trusted source.](images/26_macro_flow.png)

## 🎯 Objective & Business Use Case

Many jobs repeat the same twenty clicks every Monday: copy data, format, filter, export. A macro does it in one click. Finance teams, operations teams and analysts save hours each week. VBA is also a good first step to programming, because you see the result in the sheet immediately.

**By the end of this module you will be able to:**

- Show the Developer tab and save as .xlsm
- Record a macro first
- Read the structure of VBA
- Your first useful macro
- Use Excel functions inside VBA and build a summary
- Handle errors, test and share safely

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Macro**: a saved set of actions that Excel can repeat.
> - **VBA**: Visual Basic for Applications, the programming language behind macros.
> - **Procedure (Sub)**: a block of VBA code that does one job. It starts with Sub and ends with End Sub.
> - **VBE**: the Visual Basic Editor, where you read and write code (Alt + F11).
> - **Object**: a thing VBA can control: a Workbook, a Worksheet, a Range.
> - **Trust Center**: Excel's security settings for macros.

## 🪜 Step-by-Step Practical Walkthrough

![Sales sheet that the HighlightBigOrders macro reads and colours.](images/26_sales_grid.png)

_A macro loops down these rows and checks the Units column (G)._

### Step 1. Show the Developer tab and save as .xlsm

File, Options, Customize Ribbon, tick Developer. Save macro files as Excel Macro-Enabled Workbook (.xlsm). Macros from files downloaded from the internet are blocked by default in Microsoft 365 on Windows. If you trust the file, right-click it, Properties, tick Unblock, then open it again.

### Step 2. Record a macro first

Developer, Record Macro. Name it (no spaces), do the task once, then Stop Recording. Press `Alt + F8` to run it. Then press `Alt + F11` and read the code that Excel wrote. It is like watching a recording of your own hands. Recorded code is long and clumsy but a perfect way to learn the object names.

### Step 3. Read the structure of VBA

A procedure looks like `Sub Name()` ... `End Sub`. `Dim x As Long` declares a variable. `For r = 2 To lastRow ... Next r` loops. `If ... Then ... End If` decides. `Range("A1")` and `Cells(row, column)` point at cells. `Worksheets("Sales")` points at a sheet. Add `Option Explicit` at the top of a module so that a typing mistake in a variable name is caught.

### Step 4. Your first useful macro

This macro colours every order with 10 or more units:
```vb
Sub HighlightBigOrders()
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long
    Set ws = ThisWorkbook.Worksheets("Sales")
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    Application.ScreenUpdating = False
    For r = 2 To lastRow
        If ws.Cells(r, "G").Value >= 10 Then
            ws.Range("A" & r & ":J" & r).Interior.Color = RGB(255, 242, 204)
        End If
    Next r
    Application.ScreenUpdating = True
    MsgBox "Done. Last row checked: " & lastRow
End Sub
```
`End(xlUp)` jumps up from the bottom of column A to the last filled cell, like pressing `Ctrl + Up`. Turning ScreenUpdating off makes the macro faster.

### Step 5. Use Excel functions inside VBA and build a summary

This macro writes a revenue summary to a new sheet (run it once; it fails if the sheet RegionSummary already exists):
```vb
Sub RegionSummary()
    Dim wsData As Worksheet, wsOut As Worksheet
    Dim regions As Variant, i As Long
    Set wsData = ThisWorkbook.Worksheets("Sales")
    Set wsOut = ThisWorkbook.Worksheets.Add(After:=wsData)
    wsOut.Name = "RegionSummary"
    regions = Array("North", "South", "East", "West")
    wsOut.Range("A1:B1").Value = Array("Region", "Revenue")
    For i = LBound(regions) To UBound(regions)
        wsOut.Cells(i + 2, 1).Value = regions(i)
        wsOut.Cells(i + 2, 2).Value = Application.WorksheetFunction.SumIfs( _
            wsData.Range("J2:J41"), wsData.Range("C2:C41"), regions(i))
    Next i
End Sub
```

### Step 6. Handle errors, test and share safely

Wrap risky code with error handling:
```vb
Sub ExportDashboardPdf()
    On Error GoTo Fail
    ThisWorkbook.Worksheets("Dashboard").ExportAsFixedFormat Type:=xlTypePDF, _
        Filename:=ThisWorkbook.Path & Application.PathSeparator & "Dashboard.pdf"
    MsgBox "PDF saved next to the workbook."
    Exit Sub
Fail:
    MsgBox "Could not export: " & Err.Description
End Sub
```
Test on a copy of your data. Press `F8` in the editor to step through one line at a time. Only run macros from sources you trust, because a macro can do anything you can do. Consider Office Scripts or Power Query when your colleagues use Excel for the web.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Last used row

**Scenario:** What would ws.Cells(ws.Rows.Count,"A").End(xlUp).Row return?

```excel
=COUNTA(Sales!A:A)
```
**Result:** `41`  
**What happened:** With a header in row 1 and 40 orders, the last used row is 41.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Rows a loop must visit

**Scenario:** How many data rows does For r = 2 To lastRow check?

```excel
=ROWS(Sales!$A$2:$A$41)
```
**Result:** `40`  
**What happened:** The loop visits rows 2 to 41, which is 40 rows.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Rows the macro will colour

**Scenario:** How many orders have 10 or more units?

```excel
=COUNTIF(Sales!$G$2:$G$41,">=10")
```
**Result:** `18`  
**What happened:** The macro should colour exactly this many rows.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Number of used columns

**Scenario:** How many columns does the header row use?

```excel
=COUNTA(Sales!1:1)
```
**Result:** `10`  
**What happened:** A macro can find the last column the same way with End(xlToLeft).  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Next empty row

**Scenario:** Where would a macro add a new order?

```excel
=COUNTA(Sales!A:A)+1
```
**Result:** `42`  
**What happened:** The row after the last filled row.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Macro output check: West

**Scenario:** The West revenue that a SumIfs macro must write.

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"West")
```
**Result:** `15,552.5`  
**What happened:** Compare the macro output with this formula to test it.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Macro output check: total

**Scenario:** The four region values must add up to this total.

```excel
=SUM(Sales!$J$2:$J$41)
```
**Result:** `47,476.75`  
**What happened:** A simple reconciliation test for any summary macro.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Colour test

**Scenario:** Would the first order be coloured by the macro?

```excel
=Sales!G2>=10
```
**Result:** `FALSE`  
**What happened:** The If test inside the macro, written as a formula.  
_Find it in sheet `Demo`, cell `D11`._

## ⚠️ Common Pitfalls & Performance Tips

- Writing macros that depend on Select and ActiveSheet. Point directly at the sheet and range.
- Hard-coding row numbers (such as 41). Find the last row in code.
- Running a macro that changes data without testing on a copy. You cannot undo a macro with Ctrl + Z.
- Not saving as .xlsm. The macros are removed when you save as .xlsx.
- Enabling macros from unknown sources.

### 💡 Pro Tips

- Use `Option Explicit` and name variables clearly (lastRow, not x).
- Set Application.ScreenUpdating to False at the start of a long macro and to True at the end.
- Put macros you use everywhere in the Personal Macro Workbook.
- Add a button (Developer, Insert, Button) and assign the macro for colleagues who do not know shortcuts.
- Press `F5` in the editor to run the current procedure and `F8` to step through it.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

VBA is in the desktop Excel apps on Windows and Mac. It does not run in Excel for the web, which uses Office Scripts instead (see topic 27). Macro-enabled files use the .xlsm extension. This practice workbook is .xlsx so it contains no macros. Copy the code from this lesson into your own .xlsm file.

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What is the difference between recording a macro and writing VBA?</b></summary>

Recording captures your clicks as code with no thinking. Writing VBA lets you add loops, decisions, error handling and flexibility. Many people record first, then clean the code.

</details>

<details>
<summary><b>Q2. How do you find the last used row in column A in VBA?</b></summary>

ws.Cells(ws.Rows.Count, "A").End(xlUp).Row. It starts at the bottom and moves up to the first filled cell.

</details>

<details>
<summary><b>Q3. Why are macros a security risk?</b></summary>

A macro can run any code the user can run, including deleting files or sending data. Only enable macros from trusted sources and keep the Trust Center defaults.

</details>

<details>
<summary><b>Q4. What file type do you use for workbooks with macros?</b></summary>

.xlsm (macro-enabled workbook). A normal .xlsx cannot store macros.

</details>

<details>
<summary><b>Q5. When would you choose Power Query or Office Scripts instead of VBA?</b></summary>

Use Power Query for repeated data import and clean-up. Use Office Scripts for Excel on the web and cloud automation. VBA remains the tool for desktop automation and older files.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

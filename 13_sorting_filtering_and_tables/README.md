# 13 · Sorting, Filtering and Excel Tables

> Sort and filter data safely, then turn it into an Excel Table so formulas, filters and formatting grow with your data.

| | |
|---|---|
| **Level** | 🟢 Beginner |
| **Best for** | Students · Analysts · Managers · Operations |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 45–60 minutes |
| **Prerequisite** | Module 12 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram: clean the list, sort it, filter it, convert it to a Table with Ctrl+T and use structured references.](images/13_table_flow.png)

## 🎯 Objective & Business Use Case

Managers ask "show me only the West region, biggest orders first". Sorting and filtering answer this in seconds. Excel Tables then make the data self-managing: new rows join the table, formulas fill down, and formulas read like words (`tblSales[Revenue]`). Good tables are the base for pivot tables, charts and Power Query.

**By the end of this module you will be able to:**

- Prepare the data
- Sort safely
- Filter to focus
- Advanced and formula-based filtering
- Turn the list into a Table
- Count only what you see

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Sort**: put rows in order (A to Z, smallest to largest, newest to oldest).
> - **Filter**: show only the rows that meet a rule and hide the others (the data is not deleted).
> - **Excel Table**: a named, formatted block of data with filters and automatic growth (Ctrl + T).
> - **Structured reference**: a formula reference by table and column name, like tblSales[Revenue].
> - **Calculated column**: a column in a table where one formula fills the whole column.
> - **Slicer**: a set of buttons that filter a table or pivot table with a click.

## 🪜 Step-by-Step Practical Walkthrough

![Sales sheet stored as an Excel Table named tblSales with filter buttons and banded rows in Excel.](images/13_sales_grid.png)

_The Sales sheet becomes a Table named tblSales. In Excel the header shows filter buttons._

### Step 1. Prepare the data

A clean list has one header row, no blank rows or columns, no merged cells and one type of data per column. Click any cell inside the list before sorting or filtering so Excel finds the whole list.

### Step 2. Sort safely

Select a cell in the column, then Data, Sort A to Z (or Z to A). Excel moves whole rows together, like re-ordering index cards. For several levels use Data, Sort, Add Level: for example Region A to Z, then Revenue largest to smallest. Sort by colour or by a custom list (Low, Medium, High) when needed.

![Demo sheet with structured-reference examples and their results.](images/13_demo_grid.png)

### Step 3. Filter to focus

Press `Ctrl + Shift + L` to turn on filter buttons. Click the arrow to pick values, or use Text Filters, Number Filters (greater than, top 10) and Date Filters (this month, between). Filters on different columns work together as AND. The row numbers turn blue and the status bar shows how many rows match. Clear with Data, Clear.

### Step 4. Advanced and formula-based filtering

Data, Advanced copies filtered results to another place and supports OR rules on a criteria range. In Excel 2021 and 365 you can use the `FILTER` and `SORT` functions to do the same with a live formula (topic 09).

### Step 5. Turn the list into a Table

Click inside the data and press `Ctrl + T` (tick "My table has headers"). Name it on the Table Design tab (for example tblSales). You get banded rows, filter buttons, automatic growth, a Total Row option and slicers (Table Design, Insert Slicer). Formulas use names: `=SUM(tblSales[Revenue])` and `=SUMIFS(tblSales[Revenue],tblSales[Region],"North")`.

### Step 6. Count only what you see

`SUM` adds hidden rows too. `SUBTOTAL(109, range)` adds only visible rows (109 is SUM that ignores filtered and hidden rows) and `SUBTOTAL(103, range)` counts visible rows. The Total Row of a table uses SUBTOTAL for you.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Table total

**Scenario:** Total revenue using the table column name.

```excel
=SUM(tblSales[Revenue])
```
**Result:** `47,476.75`  
**What happened:** The name tblSales[Revenue] always means the whole Revenue column, even after new rows are added.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Table SUMIFS

**Scenario:** Revenue of the North region with structured references.

```excel
=SUMIFS(tblSales[Revenue],tblSales[Region],"North")
```
**Result:** `7974`  
**What happened:** Same SUMIFS, but the ranges are table columns, so they grow with the table.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Number of rows in the table

**Scenario:** How many orders are in the table?

```excel
=ROWS(tblSales[OrderID])
```
**Result:** `40`  
**What happened:** ROWS counts the rows of a column.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Visible total

**Scenario:** Total revenue of the visible rows (all rows are visible now).

```excel
=SUBTOTAL(109,tblSales[Revenue])
```
**Result:** `47,476.75`  
**What happened:** After you filter the table this number changes while SUM stays the same.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Visible count

**Scenario:** Count the visible rows.

```excel
=SUBTOTAL(103,tblSales[OrderID])
```
**Result:** `40`  
**What happened:** Function 103 counts visible non-empty cells.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. First salesperson

**Scenario:** Read the first value of a table column.

```excel
=INDEX(tblSales[Salesperson],1)
```
**Result:** `Ravi`  
**What happened:** INDEX with a row number reads one cell from the column.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Largest order

**Scenario:** Biggest revenue in the table.

```excel
=MAX(tblSales[Revenue])
```
**Result:** `2880`  
**What happened:** Any function can use a table column.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Two-rule count

**Scenario:** Count West orders in the Hardware category.

```excel
=COUNTIFS(tblSales[Region],"West",tblSales[Category],"Hardware")
```
**Result:** `5`  
**What happened:** COUNTIFS with two table columns.  
_Find it in sheet `Demo`, cell `D11`._

## ⚠️ Common Pitfalls & Performance Tips

- Sorting only one column. The other columns stay where they are and the rows no longer match. Always select one cell and let Excel pick the whole list.
- Leaving blank rows inside the list. Excel stops the list at the blank row.
- Merged cells in the header or data. Sorting and filtering fail.
- Using SUM on a filtered list and thinking it follows the filter. Use SUBTOTAL.
- Converting to a Table and then expecting spilled formulas to work inside it. Dynamic arrays cannot spill in a Table.

### 💡 Pro Tips

- Name every Table. `tblSales` is easier to read than Table1.
- Right-click a cell, Filter, Filter by Selected Cell's Value is a fast way to filter.
- Add a slicer to a Table (Table Design, Insert Slicer) for click-to-filter buttons.
- Press `Alt + Down Arrow` in a header cell to open its filter menu from the keyboard.
- Before sorting data with formulas, check that references point inside the same row.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What is the difference between sorting and filtering?</b></summary>

Sorting reorders all rows. Filtering hides rows that do not meet a rule, without deleting them.

</details>

<details>
<summary><b>Q2. What are the benefits of Excel Tables?</b></summary>

They grow automatically, fill formulas down, keep formatting, have built-in filters, support structured references and slicers, and feed pivot tables and Power Query cleanly.

</details>

<details>
<summary><b>Q3. Why does SUBTOTAL(109, ...) behave differently from SUM?</b></summary>

It ignores rows hidden by a filter (and manually hidden rows with 109), while SUM adds everything.

</details>

<details>
<summary><b>Q4. How do you sort by more than one column?</b></summary>

Data, Sort, Add Level. Put the main column first, then the next level, each with its own order.

</details>

<details>
<summary><b>Q5. What is a structured reference?</b></summary>

A reference that uses the table and column names, for example tblSales[Revenue]. It adjusts automatically when the table changes.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

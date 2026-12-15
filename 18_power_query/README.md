# 18 · Power Query: Get, Clean and Combine Data

> Import data from files, the web and APIs, clean it with recorded steps, and refresh it with one click.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Analysts · Finance · Operations · Software Engineers · Researchers |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 17 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of Power Query: get data, transform, combine, load, and refresh with one click.](images/18_pq_flow.png)

## 🎯 Objective & Business Use Case

Analysts often repeat the same clean-up every month: open the file, delete columns, fix dates, join tables. Power Query records those steps once, and then repeats them on the next file with Refresh. It also reads data that is too big or too messy for ordinary formulas: many CSV files, JSON from an API, or a folder of monthly reports.

**By the end of this module you will be able to:**

- Get data from a source
- Clean with point-and-click steps
- Combine tables
- Reshape and summarise
- Load and refresh
- Peek at the M code

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Power Query**: Excel's built-in tool (Data tab, Get & Transform Data) for importing and shaping data.
> - **Query**: a saved recipe of steps that produces a table.
> - **Applied Steps**: the list of recorded steps on the right of the Power Query Editor.
> - **M language**: the formula language behind the steps. You can read and edit it.
> - **Load**: send the finished query result to a worksheet or to the data model.
> - **Merge and Append**: Merge joins tables side by side (like a lookup). Append stacks tables on top of each other.
> - **Unpivot**: turn many columns (such as Q1, Q2, Q3) into rows so the data is tidy.

## 🪜 Step-by-Step Practical Walkthrough

![Sales sheet that would be the source table for a Power Query.](images/18_sales_grid.png)

_The source data. Power Query reads it and records each clean-up step._

### Step 1. Get data from a source

On the Data tab choose Get Data, then a source: From File (Workbook, Text/CSV, JSON, XML, From Folder), From Web, or From Table/Range for data already in Excel. A preview window opens. Choose Transform Data to open the Power Query Editor. Power Query is built into Excel 2016 and later on Windows. Features differ on Mac, so check Microsoft's documentation for your version.

### Step 2. Clean with point-and-click steps

Every click becomes an entry in Applied Steps, like a macro without code. Common steps: Use First Row as Headers, Change Type, Remove Columns, Filter Rows (for example Units 10 or more), Trim and Clean (Transform tab), Replace Values, Split Column by delimiter, Fill Down and Remove Duplicates. You can click an earlier step to see the data at that stage, or delete a step to undo it.

![Demo sheet with formulas that check Power Query steps.](images/18_demo_grid.png)

### Step 3. Combine tables

Merge Queries joins two tables on a key column (like VLOOKUP, but it can bring many columns and handles all join types). Append Queries stacks tables with the same columns, for example twelve monthly files. From Folder reads every file in a folder and appends them automatically.

### Step 4. Reshape and summarise

Unpivot Columns turns a wide table into a tidy one. Pivot Column does the opposite. Group By builds totals per group, like a mini pivot table. Add Column, Custom Column creates a calculated column with M formulas.

### Step 5. Load and refresh

Close & Load sends the result to a worksheet table. Use Close & Load To to choose Table, Only Create Connection, or Add to the Data Model. Refresh with Data, Refresh All (`Ctrl + Alt + F5`). New rows in the source appear after a refresh, and your steps run again.

### Step 6. Peek at the M code

Open Advanced Editor to see the recipe. A small example that filters the Sales table and totals revenue by region:
```text
let
    Source = Excel.CurrentWorkbook(){[Name="tblSales"]}[Content],
    Typed = Table.TransformColumnTypes(Source, {{"Units", Int64.Type}, {"Revenue", type number}}),
    Filtered = Table.SelectRows(Typed, each [Units] >= 10),
    Grouped = Table.Group(Filtered, {"Region"}, {{"Revenue", each List.Sum([Revenue]), type number}})
in
    Grouped
```
Other useful recipes: a CSV file with `Csv.Document(File.Contents("data\orders.csv"), [Delimiter=",", Encoding=65001])` then `Table.PromoteHeaders`, a merge with `Table.NestedJoin(Sales, {"Product"}, Prices, {"Product"}, "PriceInfo", JoinKind.LeftOuter)`, and an unpivot with `Table.UnpivotOtherColumns(Source, {"Region"}, "Quarter", "Target")`.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Rows before filtering

**Scenario:** The Sales source has how many rows?

```excel
=ROWS(Sales!$A$2:$A$41)
```
**Result:** `40`  
**What happened:** The starting row count helps you check the query later.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Rows after Filter Rows

**Scenario:** How many rows remain after the step Units 10 or more?

```excel
=COUNTIF(Sales!$G$2:$G$41,">=10")
```
**Result:** `18`  
**What happened:** The Power Query step Table.SelectRows(each [Units] >= 10) keeps the same rows.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Group By total

**Scenario:** What Group By gives for the West region (sum of revenue).

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"West")
```
**Result:** `15,552.5`  
**What happened:** The Group By step and SUMIFS must give the same number.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Distinct regions

**Scenario:** How many rows would Remove Duplicates leave on the Region column?

```excel
=SUMPRODUCT(1/COUNTIF(Sales!$C$2:$C$41,Sales!$C$2:$C$41))
```
**Result:** `4`  
**What happened:** Each value counts 1 divided by how often it appears, so the sum is the number of distinct values.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Trim and Capitalise

**Scenario:** What Transform, Format, Trim then Capitalize Each Word does to Contacts!A2.

```excel
=PROPER(TRIM(Contacts!A2))
```
**Result:** `Priya Sharma`  
**What happened:** Power Query steps replace the formulas you wrote in topic 06.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Split column by delimiter

**Scenario:** What Split Column by Delimiter (@) gives as the first part of Contacts!B2.

```excel
=LEFT(TRIM(Contacts!B2),FIND("@",TRIM(Contacts!B2))-1)
```
**Result:** `Priya.Sharma`  
**What happened:** The same cut done with a formula.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Change type to number

**Scenario:** What Change Type, Decimal Number does to Contacts!E2 (after removing $ and commas).

```excel
=VALUE(SUBSTITUTE(SUBSTITUTE(Contacts!E2,"$",""),",",""))
```
**Result:** `1250`  
**What happened:** Power Query handles the symbols with Replace Values and then converts.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Merge with a price list

**Scenario:** What a Merge Queries left join brings in for the first order's product.

```excel
=VLOOKUP(Sales!E2,Prices!$A$2:$C$7,3,FALSE)
```
**Result:** `45`  
**What happened:** A merge on Product returns the list price, like a lookup.  
_Find it in sheet `Demo`, cell `D11`._

## ⚠️ Common Pitfalls & Performance Tips

- Typing over the loaded table. The next refresh overwrites it. Make changes in the query.
- Changing a column name in the source and then refreshing. The step that used the old name fails. Fix the step or keep names stable.
- Forgetting Change Type. Dates and numbers may load as text.
- Loading every query to a sheet. Use Only Create Connection for helper queries.
- Leaving personal file paths inside queries that you share. Use a Parameter or relative folder.

### 💡 Pro Tips

- Rename each step with a clear name (Right-click, Rename), such as Remove blank rows.
- Press `Ctrl + Alt + F5` to refresh all queries and pivots.
- Use From Folder when you get one file per month. New files are picked up on refresh.
- Put the heavy cleaning in Power Query and keep the worksheet light and fast.
- Check the row count after each major step and compare it with a formula.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What is Power Query and when would you use it instead of formulas?</b></summary>

A tool to import, clean and combine data using recorded steps. Use it for repeated clean-ups, large or messy sources, combining files and anything that must be refreshed.

</details>

<details>
<summary><b>Q2. What is the difference between Merge and Append?</b></summary>

Merge joins two tables side by side on a key (like a lookup or SQL JOIN). Append stacks tables with the same columns on top of each other (like UNION).

</details>

<details>
<summary><b>Q3. What does unpivot do?</b></summary>

It turns column headings into values in one column, giving a tidy table with one measure per row. It is needed for summarising data that came as Q1, Q2, Q3 columns.

</details>

<details>
<summary><b>Q4. How do you refresh a query?</b></summary>

Data, Refresh All, or Ctrl + Alt + F5. You can also set a query to refresh when the file opens or every few minutes.

</details>

<details>
<summary><b>Q5. What is M?</b></summary>

The functional language that Power Query writes for each step. You can read and edit it in the Advanced Editor.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Contacts, Prices, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

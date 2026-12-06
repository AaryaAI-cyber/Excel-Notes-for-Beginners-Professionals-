# 09 · Dynamic Arrays: FILTER, SORT, UNIQUE and SEQUENCE

> Use one formula to filter, sort, de-duplicate and generate lists that grow and shrink by themselves.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Analysts · Finance · Software Engineers · Researchers |
| **Excel version** | Excel 2021 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 08 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of dynamic arrays: start with data, filter rows, sort them, remove repeats, and the result spills into the cells.](images/09_dynamic_flow.png)

## 🎯 Objective & Business Use Case

Before dynamic arrays you needed helper columns, copy-paste or pivot tables to filter and sort data. Now one formula returns a whole live list. Reports update the moment data changes. Analysts use FILTER for "show me only the late orders" and UNIQUE for a clean list of customers.

**By the end of this module you will be able to:**

- One formula, many cells
- FILTER keeps rows that pass a test
- SORT and SORTBY put things in order
- UNIQUE removes duplicates
- SEQUENCE builds number lists
- Refer to a whole spill with #

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Array**: a list or block of values handled together.
> - **Spill**: when one formula writes its answer into several cells at once. The blue border shows the spill range.
> - **Spill range**: the cells the formula fills. Keep them empty or you get #SPILL!.
> - **Dynamic array**: a formula whose result resizes automatically when the data changes.
> - **Include argument**: in FILTER, the TRUE/FALSE test that decides which rows stay.
> - **Implicit intersection**: the old behaviour where Excel quietly picked one value from a range. The @ sign marks it.

## 🪜 Step-by-Step Practical Walkthrough

![Spill sheet showing a FILTER formula that fills a block of cells with the North orders.](images/09_spill_grid.png)

_One FILTER formula in A4 fills the whole block. Excel shows the same formula in the formula bar._

### Step 1. One formula, many cells

Type a formula in one cell and press Enter. If the answer has more than one value, Excel spills it down and across. Think of pouring water into a tray of ice-cube moulds: it fills as many cells as it needs. Click any spilled cell and the formula appears greyed out because it belongs to the top-left cell.

### Step 2. FILTER keeps rows that pass a test

`=FILTER(array, include, [if_empty])`. Example: `=FILTER(A2:J41, C2:C41="North")` returns every North order with all columns. Combine tests with `*` for AND and `+` for OR. Give a third argument ("No orders") for a friendly message when nothing matches.

![Demo sheet showing the dynamic array examples and their results.](images/09_demo_grid.png)

### Step 3. SORT and SORTBY put things in order

`=SORT(array, sort_index, sort_order)` sorts by a column number (1 for ascending, -1 for descending). `SORTBY(array, by_array, order)` sorts by a column that is not part of the result. Wrap FILTER in SORT to get a sorted report: `=SORT(FILTER(...),10,-1)`.

### Step 4. UNIQUE removes duplicates

`=UNIQUE(C2:C41)` returns a list of each region once. `=UNIQUE(range,,TRUE)` returns the values that appear only once. `SORT(UNIQUE(...))` gives a clean sorted dropdown list. It replaces the Remove Duplicates button and updates itself.

### Step 5. SEQUENCE builds number lists

`=SEQUENCE(rows, columns, start, step)` makes lists such as 1 to 10 or a calendar. Use it inside other functions, for example `INDEX(SORT(...),SEQUENCE(3))` returns the top three items.

### Step 6. Refer to a whole spill with #

If a spill starts in E2, `E2#` means "the whole spilled range". Use `=SUM(E2#)` or `=ROWS(E2#)` and the formula grows with the list. A chart or data validation list can point to `E2#` as well.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Count rows with FILTER

**Scenario:** How many orders come from the North region?

```excel
=ROWS(FILTER(Sales!$A$2:$J$41,Sales!$C$2:$C$41="North"))
```
**Result:** `8`  
**What happened:** FILTER keeps only North rows and ROWS counts them.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Sum with two tests

**Scenario:** Total revenue of East orders with 10 or more units.

```excel
=SUM(FILTER(Sales!$J$2:$J$41,(Sales!$C$2:$C$41="East")*(Sales!$G$2:$G$41>=10),0))
```
**Result:** `6,013.5`  
**What happened:** The star means AND. The 0 is what to return if no rows match.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Unique and sorted list

**Scenario:** List the regions once each, in order.

```excel
=TEXTJOIN(", ",TRUE,SORT(UNIQUE(Sales!$C$2:$C$41)))
```
**Result:** `East, North, South, West`  
**What happened:** UNIQUE removes repeats and SORT puts them in order. TEXTJOIN shows them in one cell.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Count unique salespeople

**Scenario:** How many different salespeople sold something?

```excel
=COUNTA(UNIQUE(Sales!$D$2:$D$41))
```
**Result:** `5`  
**What happened:** UNIQUE returns each name once. COUNTA counts them.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Biggest order

**Scenario:** Which order ID has the biggest revenue?

```excel
=INDEX(SORT(Sales!$A$2:$J$41,10,-1),1,1)
```
**Result:** `ORD-1003`  
**What happened:** SORT puts the biggest revenue first (column 10, descending). INDEX takes row 1, column 1, the order ID.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Three smallest salaries

**Scenario:** List the three lowest salaries.

```excel
=TEXTJOIN(", ",TRUE,INDEX(SORT(Employees!$F$2:$F$25),SEQUENCE(3)))
```
**Result:** `48000, 54000, 56000`  
**What happened:** SORT orders the salaries from low to high. SEQUENCE(3) picks positions 1, 2 and 3.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. SEQUENCE sum

**Scenario:** Add the numbers 1 to 10.

```excel
=SUM(SEQUENCE(10))
```
**Result:** `55`  
**What happened:** SEQUENCE(10) makes the list 1 to 10 and SUM adds it.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Step through numbers

**Scenario:** Make five numbers starting at 2 with a step of 2.

```excel
=TEXTJOIN(",",TRUE,SEQUENCE(1,5,2,2))
```
**Result:** `2,4,6,8,10`  
**What happened:** The arguments are rows, columns, start and step.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Friendly empty result

**Scenario:** Show orders with more than 100 units (none exist).

```excel
=FILTER(Sales!$A$2:$A$41,Sales!$G$2:$G$41>100,"No orders")
```
**Result:** `No orders`  
**What happened:** The third argument is returned when nothing passes the test.  
_Find it in sheet `Demo`, cell `D12`._

## ⚠️ Common Pitfalls & Performance Tips

- Leaving something in the cells where the result needs to spill. Excel shows #SPILL!. Clear the blocking cells.
- Using these functions in a file that colleagues open in Excel 2019. They will see #NAME?.
- Writing FILTER tests with the wrong shape. The test must have the same number of rows as the data.
- Typing a spill reference with a space (`E2 #`). Write `E2#`.
- Putting a dynamic array inside an Excel Table. Spills are not allowed in Tables.

### 💡 Pro Tips

- Use `SORT(FILTER(...))` for a live top-N list that needs no pivot table.
- Pair UNIQUE with data validation. Point the dropdown list at `E2#` and the list updates with the data.
- To get just the first column of a FILTER result, use `INDEX(result,,1)`.
- Press `Ctrl + Shift + Enter` only in old Excel. In Excel 365 a normal Enter is enough.
- Wrap a spill in a function that returns one value (ROWS, SUM, TEXTJOIN) when you only need a number.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2021 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ❌ | ❌ | ✅ | ✅ | ✅ |

FILTER, SORT, SORTBY, UNIQUE, SEQUENCE and XLOOKUP need Excel 2021, Excel 2024 or Microsoft 365. They are not in Excel 2019 or 2016. A file that uses them shows #NAME? in older versions.

_Verified as of November 7, 2026. FILTER, SORT, UNIQUE and SEQUENCE are in Excel 2021, Excel 2024 and Microsoft 365. Google Sheets has FILTER, SORT, UNIQUE and SEQUENCE too._

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What is a spill range?</b></summary>

The block of cells a dynamic array formula fills automatically. It resizes when the source data changes.

</details>

<details>
<summary><b>Q2. What causes #SPILL!?</b></summary>

Something blocks the spill range: a non-empty cell, a merged cell, a Table, or a result that is too big. Clear the obstacle.

</details>

<details>
<summary><b>Q3. How do you combine two conditions in FILTER?</b></summary>

Multiply the tests for AND, for example (C2:C41="North")*(G2:G41>=10). Add them for OR.

</details>

<details>
<summary><b>Q4. How does UNIQUE differ from Remove Duplicates?</b></summary>

UNIQUE is a formula and leaves the original data alone. It updates when data changes. Remove Duplicates deletes rows once and does not update.

</details>

<details>
<summary><b>Q5. Which Excel versions support FILTER and SORT?</b></summary>

Excel 2021, Excel 2024 and Microsoft 365. Not Excel 2019 or 2016.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Employees, Spill, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

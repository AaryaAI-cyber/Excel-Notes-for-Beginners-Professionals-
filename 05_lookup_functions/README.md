# 05 · Lookup Functions: VLOOKUP, HLOOKUP, XLOOKUP and INDEX-MATCH

> Find and pull matching data from another table with VLOOKUP, HLOOKUP, INDEX-MATCH and XLOOKUP.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Analysts · Finance · HR · Operations · Software Engineers |
| **Excel version** | Excel 2021 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 04 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of INDEX and MATCH: take a lookup value, MATCH finds its position, INDEX reads the answer at that position.](images/05_index_match_flow.png)

## 🎯 Objective & Business Use Case

Real data lives in many tables: employees in one, salaries in another, prices in a third. A lookup is how you join them. Finance looks up exchange rates, HR looks up an employee's department, sales looks up the list price of a product. Lookup skills are the most asked about Excel topic in interviews.

**By the end of this module you will be able to:**

- VLOOKUP looks right
- HLOOKUP looks down
- INDEX and MATCH work as a team
- Approximate match for bands and slabs
- XLOOKUP is the modern answer
- Handle missing values

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Lookup value**: the thing you search for, such as an employee ID.
> - **Table array**: the range that holds the data you search in.
> - **Exact match**: the lookup must find exactly the value you gave (FALSE in VLOOKUP, 0 in MATCH).
> - **Approximate match**: the lookup finds the closest value that is not bigger than yours. The table must be sorted from small to large.
> - **Column index number**: the number of the column in the table that holds the answer (the 1st column is 1).
> - **Key column**: a column of unique IDs used to match two tables.

## 🪜 Step-by-Step Practical Walkthrough

![Employees sheet used as the lookup table.](images/05_employees_grid.png)

_The lookup table. The ID column (A) is the key._

### Step 1. VLOOKUP looks right

Imagine a phone book. You find the name in the first column and read across to the phone number. `=VLOOKUP(lookup_value, table, column_number, FALSE)`. The search column must be the **first** column of the table. Always end with `FALSE` for an exact match.

### Step 2. HLOOKUP looks down

It is VLOOKUP turned on its side. The search value sits in the **top row** and the answer is read down by row number. Use it for tables where headings run across the top, like quarters across and regions down.

![Targets sheet used for HLOOKUP and two-way lookups.](images/05_targets_grid.png)

### Step 3. INDEX and MATCH work as a team

`MATCH` finds the position of the value (like finding the seat number). `INDEX` returns what sits at that position in another column (like reading the name on that seat). `=INDEX(answer_column, MATCH(value, search_column, 0))`. They can look left, they do not break when you insert a column, and they are fast.

### Step 4. Approximate match for bands and slabs

Tax slabs, grades and discount bands use ranges. List the starting value of each band from small to large, then use `VLOOKUP(value, table, 2, TRUE)`. Excel returns the row of the largest start value that is not bigger than your number.

### Step 5. XLOOKUP is the modern answer

`=XLOOKUP(value, search_range, return_range, "Not found")` looks in any direction, defaults to exact match and has a built-in not-found message. No column numbers to count. Use it when your colleagues also have Excel 2021 or 365.

### Step 6. Handle missing values

A lookup that finds nothing returns #N/A. Wrap it in `IFERROR(...,"Not found")` (or `IFNA`) so reports stay clean. But do not hide real errors: check that the IDs really exist and have no extra spaces.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. VLOOKUP exact match

**Scenario:** Find the salary of employee E105.

```excel
=VLOOKUP("E105",Employees!$A$2:$H$25,6,FALSE)
```
**Result:** `67,000`  
**What happened:** Excel finds E105 in column A and returns the 6th column of the table, the salary.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. VLOOKUP to a price list

**Scenario:** Pull the list price for the product on the first order.

```excel
=VLOOKUP(Sales!E2,Prices!$A$2:$C$7,3,FALSE)
```
**Result:** `45`  
**What happened:** The product name is the lookup value and the price is column 3 of the price list.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. HLOOKUP

**Scenario:** Find the Q2 target of the East region.

```excel
=HLOOKUP("East",Targets!$A$1:$E$5,3,FALSE)
```
**Result:** `38,000`  
**What happened:** East is found in the top row. Row 3 of the table is Q2.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. INDEX and MATCH

**Scenario:** Find the salary of employee E110.

```excel
=INDEX(Employees!$F$2:$F$25,MATCH("E110",Employees!$A$2:$A$25,0))
```
**Result:** `59,000`  
**What happened:** MATCH returns the position of E110. INDEX returns the salary at that position.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Look left with INDEX and MATCH

**Scenario:** Find the ID of Tara Roy (the ID is to the left of the name).

```excel
=INDEX(Employees!$A$2:$A$25,MATCH("Tara Roy",Employees!$B$2:$B$25,0))
```
**Result:** `E123`  
**What happened:** VLOOKUP cannot look left. INDEX and MATCH can.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Approximate match

**Scenario:** Find the tax rate for an income of 55,000 from the slab table.

```excel
=VLOOKUP(55000,Slabs!$A$2:$B$5,2,TRUE)
```
**Result:** `20.0%`  
**What happened:** 55,000 is not in the table, so Excel uses the largest start value below it (40,000) and returns its rate.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Two-way lookup

**Scenario:** Find the Q3 target of the West region.

```excel
=INDEX(Targets!$B$2:$E$5,MATCH("Q3",Targets!$A$2:$A$5,0),MATCH("West",Targets!$B$1:$E$1,0))
```
**Result:** `37,000`  
**What happened:** The first MATCH finds the row (Q3) and the second finds the column (West). INDEX returns the cell where they meet.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Safe lookup

**Scenario:** Look up an ID that does not exist.

```excel
=IFERROR(VLOOKUP("E999",Employees!$A$2:$H$25,6,FALSE),"Not found")
```
**Result:** `Not found`  
**What happened:** Without IFERROR the result would be #N/A.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. XLOOKUP

**Scenario:** Find the salary of E110 with XLOOKUP.

```excel
=XLOOKUP("E110",Employees!$A$2:$A$25,Employees!$F$2:$F$25,"Not found")
```
**Result:** `59,000`  
**What happened:** Search range, return range and a not-found text. No column number needed.  
_Find it in sheet `Demo`, cell `D12`._

### Example 10. XLOOKUP looking left

**Scenario:** Find the ID of Tara Roy with XLOOKUP.

```excel
=XLOOKUP("Tara Roy",Employees!$B$2:$B$25,Employees!$A$2:$A$25)
```
**Result:** `E123`  
**What happened:** XLOOKUP can return a column that sits left of the search column.  
_Find it in sheet `Demo`, cell `D13`._

## ⚠️ Common Pitfalls & Performance Tips

- Leaving out the fourth VLOOKUP argument. The default is an approximate match and can return a wrong answer without any error.
- Hard-coding the column number. Insert a column in the table and the lookup returns the wrong column. INDEX-MATCH and XLOOKUP do not have this problem.
- Not locking the table with `$` (`A2:H25` instead of `$A$2:$H$25`). The table slides down as you copy the formula.
- IDs that look equal but differ: extra spaces, or one is text and one is a number. Clean with TRIM and VALUE.
- Using approximate match on an unsorted table.

### 💡 Pro Tips

- For two-way tables, learn INDEX with two MATCH functions. It replaces many nested IFs.
- Turn your lookup table into a named range or an Excel Table. The formula then reads like `=VLOOKUP(A2,PriceList,3,FALSE)`.
- Use `IFNA` rather than `IFERROR` when you only want to hide #N/A and still see real errors.
- To pull more than one column, use several lookups or one XLOOKUP that returns a whole range (Excel 365 and 2021).
- Check a new lookup by testing an ID you know and an ID you know is missing.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2021 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ❌ | ❌ | ✅ | ✅ | ✅ |

VLOOKUP, HLOOKUP, INDEX and MATCH work in every version. XLOOKUP needs Excel 2021 or Microsoft 365. Excel 2016 and 2019 users should use INDEX-MATCH.

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. Why is FALSE (or 0) used in VLOOKUP?</b></summary>

It asks for an exact match. Without it Excel does an approximate match, which needs a sorted table and can return wrong results.

</details>

<details>
<summary><b>Q2. What are the limits of VLOOKUP?</b></summary>

It can only look to the right of the search column, it breaks when columns are inserted if the column number is typed, and by default it finds only the first match.

</details>

<details>
<summary><b>Q3. Why do many analysts prefer INDEX-MATCH to VLOOKUP?</b></summary>

It can look left, it does not depend on a column number, it is faster on large data and it still works in older Excel versions.

</details>

<details>
<summary><b>Q4. What does XLOOKUP add over VLOOKUP?</b></summary>

It looks in any direction, uses exact match by default, has a built-in if-not-found argument, can search from the bottom, and does not need a column number.

</details>

<details>
<summary><b>Q5. When would you use an approximate match?</b></summary>

For bands and slabs such as tax brackets, grades or commission tiers where you want the row with the largest start value not above the lookup value. The table must be sorted ascending.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Employees, Prices, Sales, Targets, Slabs, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

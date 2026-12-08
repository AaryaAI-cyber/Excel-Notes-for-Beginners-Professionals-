# 11 · Error Handling: IFERROR and Every Error Type

> Understand each Excel error, fix the cause, and handle expected errors with IFERROR, IFNA and AGGREGATE.

| | |
|---|---|
| **Level** | 🟢 Beginner |
| **Best for** | Students · Analysts · Finance · Managers |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 45–60 minutes |
| **Prerequisite** | Module 10 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram for handling errors: read the error, find the cause, fix the data, trap only expected errors, and check the totals.](images/11_error_flow.png)

## 🎯 Objective & Business Use Case

Errors in a report make people stop trusting the numbers. A manager who sees #N/A in a board pack wonders what else is wrong. Knowing what each error means lets you fix the real problem fast, and handling the expected ones keeps reports clean without hiding bugs.

**By the end of this module you will be able to:**

- Read the error, do not fear it
- The seven classic errors
- Newer errors in Microsoft 365
- Fix first, trap second
- IFERROR and IFNA
- Prevent errors with IF and aggregate around them

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Error value**: a special result such as #DIV/0! that tells you something went wrong in a formula.
> - **Error trapping**: wrapping a formula so that an error is replaced with a chosen value.
> - **Circular reference**: a formula that refers to its own cell, directly or through other cells.
> - **Precedent**: a cell that a formula depends on.
> - **Spill error**: #SPILL!, when a dynamic array cannot fill its range.
> - **Silent error**: a wrong result that shows no error, usually the most dangerous kind.

## 🪜 Step-by-Step Practical Walkthrough

![Errors sheet where cell A4 holds a deliberate #DIV/0! error.](images/11_errors_grid.png)

_A4 shows #DIV/0! on purpose, so you can practise AGGREGATE._

### Step 1. Read the error, do not fear it

An error is Excel's way of saying "I cannot do this, and here is why". Click the cell and read the little warning icon, or use Formulas, Error Checking. Then use the table below.

### Step 2. The seven classic errors

`#DIV/0!` you divided by zero or an empty cell. `#N/A` a lookup found nothing. `#NAME?` Excel does not know a name (typo in a function name, missing quotes). `#NULL!` a wrong range operator, such as a space between ranges. `#NUM!` an impossible number (square root of a negative). `#REF!` a reference was deleted. `#VALUE!` the wrong type of value (text where a number is needed).

![Demo sheet with each error type and the ways to handle it.](images/11_demo_grid.png)

### Step 3. Newer errors in Microsoft 365

`#SPILL!` the spill range is blocked. `#CALC!` a dynamic array calculation failed (for example a LAMBDA without its inputs). `#FIELD!` and `#CONNECT!` relate to data types and connections. A cell full of `#####` is not an error value: the column is too narrow to show the number.

### Step 4. Fix first, trap second

Find the cause with `F2` and Trace Precedents. Fix the data (clean the text, add the missing ID). Only then think about trapping.

### Step 5. IFERROR and IFNA

`=IFERROR(value, value_if_error)` replaces any error. `=IFNA(value, value_if_na)` replaces only #N/A, so other errors still show and warn you. Use IFNA for lookups. Use IFERROR when you expect divide-by-zero and the replacement is clearly right.

### Step 6. Prevent errors with IF and aggregate around them

Test before you divide: `=IF(B2=0,"",A2/B2)`. To sum a range that already contains errors, use `AGGREGATE(9, 6, range)` (9 means SUM, 6 means ignore errors). Use `ISERROR`, `ISNA` and `ISNUMBER` in tests to find bad rows.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Error #DIV/0!

**Scenario:** Divide 1 by 0.

```excel
=1/0
```
**Result:** `#DIV/0!`  
**What happened:** Division by zero returns #DIV/0!.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Error #N/A from a lookup

**Scenario:** Look up an ID that does not exist.

```excel
=VLOOKUP("E999",Employees!$A$2:$H$25,2,FALSE)
```
**Result:** `#N/A`  
**What happened:** When the lookup finds nothing it returns #N/A.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Error #VALUE!

**Scenario:** Add text to a number.

```excel
="abc"+1
```
**Result:** `#VALUE!`  
**What happened:** Excel cannot add text and a number. It returns #VALUE!.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Error #NUM!

**Scenario:** Square root of a negative number.

```excel
=SQRT(-1)
```
**Result:** `#VALUE!`  
**What happened:** Excel cannot return a real square root of a negative number.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Error #NAME?

**Scenario:** A typo in a function name (SUMM instead of SUM).

```excel
=SUMM(1,2)
```
**Result:** `#NAME?`  
**What happened:** Excel does not know the name SUMM.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Trap a division

**Scenario:** Show 0 instead of an error.

```excel
=IFERROR(1/0,0)
```
**Result:** `0`  
**What happened:** IFERROR returns the second argument when the first is an error.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Revenue per unit, safely

**Scenario:** Revenue divided by units for the first order.

```excel
=IFERROR(Sales!J2/Sales!G2,0)
```
**Result:** `42.75`  
**What happened:** If units were 0 the result would be 0 instead of an error.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. IFNA for lookups

**Scenario:** Show a message only when the lookup finds nothing.

```excel
=IFNA(VLOOKUP("E999",Employees!$A$2:$H$25,2,FALSE),"No such ID")
```
**Result:** `No such ID`  
**What happened:** IFNA catches only #N/A, so other errors are not hidden.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Test for an error

**Scenario:** Is a lookup of E999 a #N/A error?

```excel
=ISNA(VLOOKUP("E999",Employees!$A$2:$H$25,2,FALSE))
```
**Result:** `TRUE`  
**What happened:** ISNA returns TRUE for #N/A only.  
_Find it in sheet `Demo`, cell `D12`._

### Example 10. SUM breaks on an error

**Scenario:** Add the values in Errors!A2:A5 where A4 is an error.

```excel
=SUM(Errors!A2:A5)
```
**Result:** `#DIV/0!`  
**What happened:** One error cell turns the whole SUM into an error.  
_Find it in sheet `Demo`, cell `D13`._

### Example 11. AGGREGATE skips errors

**Scenario:** Add the same values and ignore the error cell.

```excel
=AGGREGATE(9,6,Errors!A2:A5)
```
**Result:** `70`  
**What happened:** Function 9 is SUM and option 6 means ignore error values.  
_Find it in sheet `Demo`, cell `D14`._

## ⚠️ Common Pitfalls & Performance Tips

- Wrapping every formula in IFERROR(…,0). Real problems (wrong ranges, missing data) are hidden and totals are quietly wrong.
- Replacing an error with 0 when zero is a real number. Use "" or "n/a" to show that data is missing.
- Typing `=SUM(A1:A5` without the closing bracket. Excel will not accept it.
- Ignoring the green triangle (error checking). It often points at a real inconsistency.
- Assuming `#####` is an error. Widen the column.

### 💡 Pro Tips

- Use IFNA for lookups and IFERROR for maths, and write the reason in a note.
- Press `Ctrl + `` ` `` to show all formulas and spot the odd one out.
- Use Home, Find & Select, Go To Special, Formulas, Errors to select all error cells at once.
- Use `Formulas, Evaluate Formula` to step through a formula and see where it breaks.
- Check totals: if the sum of parts does not equal the total, a silent error exists.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What does #N/A usually mean and how do you handle it?</b></summary>

A lookup could not find the value. Check for spaces and data types first. Handle it with IFNA when a missing value is acceptable.

</details>

<details>
<summary><b>Q2. What is the difference between IFERROR and IFNA?</b></summary>

IFERROR catches every error type. IFNA catches only #N/A, so you still see real mistakes like #REF!.

</details>

<details>
<summary><b>Q3. When does #REF! appear?</b></summary>

When a formula refers to a cell, row, column or sheet that was deleted.

</details>

<details>
<summary><b>Q4. How do you total a range that includes errors?</b></summary>

Use AGGREGATE(9,6,range). Function 9 is SUM and option 6 ignores errors. Better still, fix the cause.

</details>

<details>
<summary><b>Q5. Why can IFERROR be dangerous?</b></summary>

It hides all errors, including real mistakes, so wrong totals look fine. Use it only where the error is expected and the replacement is sensible.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Employees, Prices, Errors, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

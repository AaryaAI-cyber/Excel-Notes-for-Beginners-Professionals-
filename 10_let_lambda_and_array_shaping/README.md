# 10 · LET, LAMBDA and Array Shaping: TEXTSPLIT, VSTACK, TAKE and GROUPBY

> Name values inside formulas with LET, build your own functions with LAMBDA, and reshape data with TEXTSPLIT, VSTACK, TAKE and GROUPBY.

| | |
|---|---|
| **Level** | 🔴 Advanced |
| **Best for** | Analysts · Finance · Software Engineers · Power Users |
| **Excel version** | Microsoft 365 only |
| **Time to complete** | 90–120 minutes |
| **Prerequisite** | Module 09 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of advanced formulas: name pieces with LET, build functions with LAMBDA, loop with MAP and REDUCE, reshape with TAKE and VSTACK, summarise with GROUPBY.](images/10_advanced_flow.png)

## 🎯 Objective & Business Use Case

Advanced users write long formulas that repeat the same piece many times. LET gives names to the pieces, so formulas get shorter, faster and readable. LAMBDA turns a formula into your own reusable function without VBA. The array-shaping functions replace a lot of copy-paste and Power Query steps.

**By the end of this module you will be able to:**

- LET names the pieces
- LAMBDA builds your own function
- MAP, REDUCE, SCAN, BYROW
- Split and cut text
- Stack, take and drop
- Summarise with GROUPBY

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **LET**: a function that gives a name to a value or calculation inside one formula.
> - **LAMBDA**: a function that creates a custom function from a formula. You can save it as a named function.
> - **Parameter**: a name for an input of a LAMBDA, like x or price.
> - **Helper function**: a function that takes a LAMBDA, such as MAP, REDUCE, SCAN, BYROW and BYCOL.
> - **Reshape**: change the layout of data: stack, split, take, drop, rows to columns.
> - **Eta-reduced lambda**: passing a plain function name such as SUM instead of writing LAMBDA(x,SUM(x)), as GROUPBY allows.

## 🪜 Step-by-Step Practical Walkthrough

![Demo sheet with LET, LAMBDA and array reshaping examples and their results.](images/10_demo_grid.png)


### Step 1. LET names the pieces

`=LET(total, SUM(J2:J41), n, ROWS(J2:J41), total/n)`. You give a name, then a value, and finish with the calculation. Think of writing a recipe with labelled bowls instead of repeating the same chopping. The formula is easier to read and Excel calculates each named part once.

### Step 2. LAMBDA builds your own function

`=LAMBDA(net, rate, net*(1+rate))(100, 0.18)` makes a function and calls it straight away with 100 and 0.18. To reuse it, save it in Formulas, Name Manager as a name such as `GROSS`, and then type `=GROSS(100,0.18)` anywhere in the workbook.

### Step 3. MAP, REDUCE, SCAN, BYROW

These apply a LAMBDA to lists. `MAP` runs it on each item, `REDUCE` rolls the list into one value, `SCAN` returns the running steps (running totals), `BYROW` and `BYCOL` run it on each row or column. They replace helper columns.

### Step 4. Split and cut text

`TEXTSPLIT(text, col_delimiter)` splits text across cells. `TEXTBEFORE(text, delimiter)` and `TEXTAFTER(text, delimiter)` return the part before or after a character. They replace the old LEFT, FIND and MID recipes from topic 06.

### Step 5. Stack, take and drop

`VSTACK` puts ranges on top of each other and `HSTACK` puts them side by side. `TAKE(array, 5)` returns the first five rows and `TAKE(array, -3)` the last three. `DROP` removes rows or columns. `CHOOSECOLS` picks columns, `TOCOL` turns a block into one column.

### Step 6. Summarise with GROUPBY

`=GROUPBY(row_fields, values, function)` builds a summary table with one formula, like a small PivotTable that updates itself. `=GROUPBY(C2:C41,J2:J41,SUM)` gives revenue by region with a grand total. PIVOTBY adds a column field. Both are Microsoft 365 only.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. LET average

**Scenario:** Average order revenue with named parts.

```excel
=LET(total,SUM(Sales!$J$2:$J$41),n,ROWS(Sales!$J$2:$J$41),total/n)
```
**Result:** `1,186.9188`  
**What happened:** total and n are named once. The last argument is the calculation.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. LET without the biggest order

**Scenario:** Total revenue excluding the single biggest order.

```excel
=LET(rev,Sales!$J$2:$J$41,SUM(rev)-MAX(rev))
```
**Result:** `44,596.75`  
**What happened:** The name rev is used twice, so the range is written once.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. LAMBDA called inline

**Scenario:** Price with 18 percent tax for 3 items at 100.

```excel
=LAMBDA(price,qty,price*qty*1.18)(100,3)
```
**Result:** `354`  
**What happened:** The LAMBDA is followed by its inputs in brackets.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. MAP

**Scenario:** Add up units times price for every order using MAP.

```excel
=SUM(MAP(Sales!$G$2:$G$41,Sales!$H$2:$H$41,LAMBDA(u,p,u*p)))
```
**Result:** `49,565`  
**What happened:** MAP runs the LAMBDA on each pair of values and returns a list. SUM adds it.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. REDUCE

**Scenario:** Total units with REDUCE.

```excel
=REDUCE(0,Sales!$G$2:$G$41,LAMBDA(acc,u,acc+u))
```
**Result:** `339`  
**What happened:** REDUCE starts at 0 and adds each value to the running total.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. SCAN running total

**Scenario:** The last running total of revenue equals the total.

```excel
=INDEX(SCAN(0,Sales!$J$2:$J$41,LAMBDA(a,v,a+v)),ROWS(Sales!$J$2:$J$41))
```
**Result:** `47,476.75`  
**What happened:** SCAN returns every running total. INDEX picks the last one.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. BYROW

**Scenario:** Add units times price for the first four orders.

```excel
=SUM(BYROW(Sales!$G$2:$H$5,LAMBDA(r,PRODUCT(r))))
```
**Result:** `6640`  
**What happened:** BYROW multiplies the two numbers in each row. SUM adds the four results.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. TEXTSPLIT

**Scenario:** Split the email in Contacts!B2 at the @ and join the parts with a bar.

```excel
=TEXTJOIN(" | ",TRUE,TEXTSPLIT(TRIM(Contacts!B2),"@"))
```
**Result:** `Priya.Sharma | Example.COM`  
**What happened:** TEXTSPLIT returns two pieces. TEXTJOIN shows them in one cell.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. TEXTBEFORE and TEXTAFTER

**Scenario:** Get the username and domain of the email in Contacts!B3 in lower case.

```excel
=TEXTBEFORE(LOWER(TRIM(Contacts!B3)),"@")&" at "&TEXTAFTER(LOWER(TRIM(Contacts!B3)),"@")
```
**Result:** `rahul.rao at example.com`  
**What happened:** One function does the job of LEFT plus FIND and MID plus FIND.  
_Find it in sheet `Demo`, cell `D12`._

### Example 10. VSTACK

**Scenario:** Join the first two and the last two employee IDs into one list.

```excel
=TEXTJOIN(",",TRUE,VSTACK(Employees!A2:A3,Employees!A24:A25))
```
**Result:** `E101,E102,E123,E124`  
**What happened:** VSTACK stacks the two ranges into one column.  
_Find it in sheet `Demo`, cell `D13`._

### Example 11. TAKE

**Scenario:** Add the first five revenues and the last three revenues.

```excel
=SUM(TAKE(Sales!$J$2:$J$41,5))+SUM(TAKE(Sales!$J$2:$J$41,-3))
```
**Result:** `11,107`  
**What happened:** A positive number takes rows from the top. A negative number takes rows from the bottom.  
_Find it in sheet `Demo`, cell `D14`._

### Example 12. GROUPBY

**Scenario:** How many rows does a revenue-by-region summary have (no headers, no total)?

```excel
=ROWS(GROUPBY(Sales!$C$2:$C$41,Sales!$J$2:$J$41,SUM,0,0))
```
**Result:** `4`  
**What happened:** GROUPBY returns one row per region. The two zeros switch off headers and totals.  
_Find it in sheet `Demo`, cell `D15`._

## ⚠️ Common Pitfalls & Performance Tips

- Using a LET name that looks like a cell address (such as `A1` or `Q2`). Use descriptive names like `total` or `rate`.
- Forgetting to call a LAMBDA. `=LAMBDA(x,x*2)` alone returns #CALC!. Add the input in brackets after it.
- Writing a LET with an odd number of arguments. It needs name and value pairs, then one calculation.
- Sending a LAMBDA workbook to someone with Excel 2019. They see #NAME?.
- Overusing one giant formula. If a colleague cannot read it, split it up or document it.

### 💡 Pro Tips

- Build the formula in LET step by step. Return one name at a time to check it.
- Save your best LAMBDAs as named functions, and describe them in the Name Manager comment.
- In Excel 365 you can pass a plain function name to REDUCE, GROUPBY and similar functions, as in GROUPBY(C2:C41,J2:J41,SUM).
- Use TAKE and DROP to remove the header row from a spill without counting rows.
- Keep the old formula nearby when you replace it. Compare the results before deleting it.

## 🧰 Excel Version & Compatibility

**Minimum:** Microsoft 365 only

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ❌ | ❌ | ❌ | ❌ | ✅ |

LET needs Excel 2021 or later. LAMBDA, MAP, REDUCE, SCAN, BYROW, TEXTSPLIT, TEXTBEFORE, TEXTAFTER, VSTACK, HSTACK, TAKE and DROP work in Microsoft 365 and Excel 2024. GROUPBY and PIVOTBY are Microsoft 365 only and are not in Excel 2024.

_Verified as of November 7, 2026. Microsoft lists LAMBDA, the text and array functions (TEXTSPLIT, VSTACK, TAKE and others) as part of Excel 2024. Microsoft lists GROUPBY as applying to Excel for Microsoft 365. Rollout can vary by update channel, so a function may appear later on your computer._

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What are the benefits of LET?</b></summary>

It names intermediate results, so formulas are shorter and easier to read, and Excel calculates a repeated expression only once.

</details>

<details>
<summary><b>Q2. What is LAMBDA and how is it different from a VBA function?</b></summary>

LAMBDA lets you create a custom function from a formula, saved as a name. It needs no macros, so the file can stay .xlsx and nothing is blocked by macro security.

</details>

<details>
<summary><b>Q3. What does REDUCE do?</b></summary>

It starts with an initial value and applies a LAMBDA to each item of a list, carrying the result forward, for example a running total, and returns the final value.

</details>

<details>
<summary><b>Q4. How do TEXTSPLIT and TEXTBEFORE improve on LEFT, FIND and MID?</b></summary>

They split or cut text directly at a delimiter with one function, so you no longer need to find the position first.

</details>

<details>
<summary><b>Q5. Which versions support GROUPBY?</b></summary>

Microsoft 365 only. Microsoft lists it as applying to Excel for Microsoft 365, and it is not part of Excel 2021 or Excel 2024.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Employees, Contacts, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

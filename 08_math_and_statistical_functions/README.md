# 08 · Math and Statistical Functions: SUMIFS, COUNTIFS, AVERAGEIFS and SUMPRODUCT

> Total, count and average by rules with SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT and ROUND.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Analysts · Finance · Sales · Operations · Managers |
| **Excel version** | Excel 2019 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 07 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of SUMIFS: check the rules, find the rows where all rules are true, add the sum range cells and return one number.](images/08_sumifs_flow.png)

## 🎯 Objective & Business Use Case

Most business questions sound like "how much did the North region sell in Hardware?" or "how many tickets were closed late?". These functions answer them directly from raw data without sorting or filtering. They are the engine behind most reports and dashboards.

**By the end of this module you will be able to:**

- Start with the basics
- SUMIFS adds with rules
- COUNTIFS and AVERAGEIFS follow the same pattern
- Join a comparison to a cell or a date
- SUMPRODUCT multiplies lists and adds
- Round on purpose

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Criteria**: the rule a cell must meet, such as "North" or ">=10".
> - **Criteria range**: the cells that are checked against the rule.
> - **Sum range**: the cells that are added when the rule is met.
> - **Wildcard**: ? stands for one character and * stands for any number of characters, used inside criteria.
> - **Array**: a list or block of values that a formula handles at once.
> - **Aggregate**: to roll many values into one: a total, a count, an average, a maximum.

## 🪜 Step-by-Step Practical Walkthrough

![Sales sheet used by the SUMIFS, COUNTIFS and AVERAGEIFS examples.](images/08_sales_grid.png)

_The raw data behind every example in this lesson._

### Step 1. Start with the basics

`SUM`, `AVERAGE`, `COUNT`, `COUNTA`, `MAX`, `MIN`, `MEDIAN`, `LARGE` and `SMALL` are your hammer and screwdriver. `COUNT` counts numbers, `COUNTA` counts anything that is not empty. `LARGE(range, 3)` is the third biggest value.

### Step 2. SUMIFS adds with rules

Think of sorting receipts into piles by rule and then adding one pile. `=SUMIFS(sum_range, criteria_range1, criteria1, criteria_range2, criteria2...)`. The sum range comes **first**. All rules must be true (AND logic). Text criteria go in quotes, and comparisons are in quotes too: `">=10"`.

![Demo sheet with the SUMIFS and COUNTIFS examples and their live results.](images/08_demo_grid.png)

### Step 3. COUNTIFS and AVERAGEIFS follow the same pattern

`COUNTIFS(range1, rule1, range2, rule2)` counts rows that meet all rules. `AVERAGEIFS(average_range, range1, rule1)` averages the matching rows. `MAXIFS` and `MINIFS` give the biggest and smallest matching value.

### Step 4. Join a comparison to a cell or a date

To compare with a value in a cell, glue the operator to it: `">="&B1`. For dates, build the date: `">="&DATE(2025,1,1)`. Wildcards work in text criteria: `"*Plan"` matches any product that ends with Plan.

### Step 5. SUMPRODUCT multiplies lists and adds

`SUMPRODUCT(G2:G41, H2:H41)` multiplies each Units value by the matching UnitPrice and adds the results. With tests it handles OR logic and anything SUMIFS cannot do: `=SUMPRODUCT((C2:C41="East")*G2:G41)`.

### Step 6. Round on purpose

`ROUND(number, digits)` rounds to a number of decimals. A negative digit rounds to tens or hundreds (`ROUND(1186.9,-1)` gives 1190). `ROUNDUP` and `ROUNDDOWN` always go away from or toward zero. Remember that a number format only hides decimals while ROUND changes the value.

![Bar chart of total revenue by region, the result of four SUMIFS formulas.](images/08_revenue_by_region.png)

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. SUMIFS with two rules

**Scenario:** Revenue of Hardware sold in the North region.

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"North",Sales!$F$2:$F$41,"Hardware")
```
**Result:** `2607`  
**What happened:** Excel adds revenue only where the region is North and the category is Hardware.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. COUNTIFS

**Scenario:** How many West orders had 10 or more units?

```excel
=COUNTIFS(Sales!$C$2:$C$41,"West",Sales!$G$2:$G$41,">=10")
```
**Result:** `8`  
**What happened:** Both rules must be true for a row to be counted.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. AVERAGEIFS

**Scenario:** Average revenue of Software orders.

```excel
=AVERAGEIFS(Sales!$J$2:$J$41,Sales!$F$2:$F$41,"Software")
```
**Result:** `860.125`  
**What happened:** AVERAGEIFS averages only the rows where the category is Software.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. SUMPRODUCT of two columns

**Scenario:** Revenue before discount (units times unit price) for all orders.

```excel
=SUMPRODUCT(Sales!$G$2:$G$41,Sales!$H$2:$H$41)
```
**Result:** `49,565`  
**What happened:** SUMPRODUCT multiplies the lists row by row and adds the results.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. MAXIFS

**Scenario:** Largest single order in the West region.

```excel
=MAXIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"West")
```
**Result:** `2880`  
**What happened:** MAXIFS finds the biggest revenue where the region is West.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Revenue in a date range

**Scenario:** Revenue in the first quarter of 2025.

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$B$2:$B$41,">="&DATE(2025,1,1),Sales!$B$2:$B$41,"<"&DATE(2025,4,1))
```
**Result:** `11,028`  
**What happened:** Two date rules on the same column make a range. Joining with & builds the criteria text.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Wildcard count

**Scenario:** How many orders are for a product whose name ends with Plan?

```excel
=COUNTIF(Sales!$E$2:$E$41,"*Plan")
```
**Result:** `7`  
**What happened:** The star stands for any text before the word Plan.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Share of total

**Scenario:** What share of all revenue does the North region bring?

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"North")/SUM(Sales!$J$2:$J$41)
```
**Result:** `16.8%`  
**What happened:** Divide the part by the whole and format the result as a percentage.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. ROUND to tens

**Scenario:** Round the average order value to the nearest ten.

```excel
=ROUND(AVERAGE(Sales!$J$2:$J$41),-1)
```
**Result:** `1190`  
**What happened:** A negative number of digits rounds to the left of the decimal point.  
_Find it in sheet `Demo`, cell `D12`._

### Example 10. Rank an order

**Scenario:** Where does the first order rank in revenue (1 is the biggest)?

```excel
=RANK.EQ(Sales!J2,Sales!$J$2:$J$41)
```
**Result:** `37`  
**What happened:** RANK.EQ counts how many values are bigger and adds one.  
_Find it in sheet `Demo`, cell `D13`._

## ⚠️ Common Pitfalls & Performance Tips

- Putting the sum range last in SUMIFS (it goes first, unlike SUMIF).
- Ranges of different sizes (J2:J41 with C2:C40). SUMIFS returns #VALUE!.
- Writing a number comparison without quotes (`>=10` instead of `">=10"`).
- Using `*` in a number test. Wildcards work only on text.
- Expecting SUMIFS to do OR. Add two SUMIFS together or use SUMPRODUCT.

### 💡 Pro Tips

- Use whole-column ranges or Excel Tables so new rows are picked up automatically.
- Put criteria in cells (`SUMIFS(J:J,C:C,$G2)`) so one formula can be copied into a whole summary table.
- For text that contains a star or question mark, put a tilde before it (`~*`).
- `SUBTOTAL(109, range)` sums only visible rows after you filter. `AGGREGATE` can also skip errors.
- Check a SUMIFS result once with a filter and the status bar total.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2019 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ❌ | ✅ | ✅ | ✅ | ✅ |

SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT and ROUND work in every version. MAXIFS and MINIFS need Excel 2019 or Microsoft 365.

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What is the syntax of SUMIFS and what is different from SUMIF?</b></summary>

SUMIFS(sum_range, criteria_range1, criteria1, ...). The sum range comes first and you can use many rules. In SUMIF the sum range is the last argument.

</details>

<details>
<summary><b>Q2. How do you do an OR condition with SUMIFS?</b></summary>

Add two SUMIFS (one per option) or use SUMPRODUCT with a plus between the conditions.

</details>

<details>
<summary><b>Q3. What does SUMPRODUCT do?</b></summary>

It multiplies matching items of two or more lists and adds the results. With tests it can count and sum by many conditions without helper columns.

</details>

<details>
<summary><b>Q4. What is the difference between COUNT, COUNTA and COUNTBLANK?</b></summary>

COUNT counts numbers. COUNTA counts any non-empty cell. COUNTBLANK counts empty cells.

</details>

<details>
<summary><b>Q5. How do you sum values between two dates?</b></summary>

=SUMIFS(sum_range, date_range, ">="&start, date_range, "<="&end).

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Employees, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

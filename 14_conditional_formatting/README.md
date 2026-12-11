# 14 · Conditional Formatting

> Colour cells automatically with colour scales, data bars, icon sets and your own formula rules.

| | |
|---|---|
| **Level** | 🟢 Beginner |
| **Best for** | Students · Analysts · Managers · CEOs · Operations |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 45–60 minutes |
| **Prerequisite** | Module 13 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of creating a conditional formatting rule: select the range, choose the rule type, write the test for the first cell, pick the format, and manage rules.](images/14_cf_flow.png)

## 🎯 Objective & Business Use Case

People read colours faster than numbers. A red cell that shows a late order or a green bar that shows a strong week lets a manager scan a thousand rows in seconds. Conditional formatting turns a table into a quick status report, and rules update when the data changes.

**By the end of this module you will be able to:**

- Start with the built-in rules
- Use colour scales, data bars and icons
- Write a formula rule
- Highlight whole rows
- Manage and order rules
- Make it readable and honest

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Conditional formatting**: formatting that appears only when a cell meets a rule.
> - **Rule**: the condition and the format to apply, for example "greater than 1000, fill green".
> - **Colour scale**: a gradient from one colour to another across the values in a range.
> - **Data bar**: a bar inside the cell whose length matches the value.
> - **Icon set**: small arrows, flags or traffic lights shown by value.
> - **Formula rule**: a rule that uses a TRUE/FALSE formula, giving you full control.

## 🪜 Step-by-Step Practical Walkthrough

![Sales sheet that carries conditional formatting rules for colour scale, data bars and West rows in Excel.](images/14_sales_grid.png)

_The Sales sheet in this workbook has real conditional formatting rules. Open it in Excel to see colours._

### Step 1. Start with the built-in rules

Select the cells, then Home, Conditional Formatting. Highlight Cells Rules colours cells greater than, less than, between, equal to, containing text, duplicate values or dates. Top/Bottom Rules highlights the top 10 items or percent and above or below average.

### Step 2. Use colour scales, data bars and icons

A colour scale (red to green) shows high and low at a glance. Data bars make a bar chart inside the cells. Icon sets add arrows or traffic lights. Use them sparingly: one visual idea per table.

### Step 3. Write a formula rule

Choose New Rule, Use a formula to determine which cells to format. Type a TRUE/FALSE formula **written for the first selected cell**, such as `=$C2="West"`. Excel applies it to every cell as if you copied it down. Use `$` to lock the column when the whole row should change colour.

### Step 4. Highlight whole rows

Select the full table (A2:J41) and write `=$G2>=10`. The `$` before G keeps the test on column G while the row number moves, so every cell in a row gets the same colour. It is the same mixed reference idea from topic 03.

### Step 5. Manage and order rules

Home, Conditional Formatting, Manage Rules shows every rule and which range it covers. Rules run from top to bottom. Use Stop If True to prevent a lower rule from overriding a higher one. Delete rules with Clear Rules or edit them here.

### Step 6. Make it readable and honest

Pick colour-blind-safe colours (blue and orange are safer than red and green). Add a legend or a note. Never colour so much that nothing stands out. The colour must follow the rule, not decoration.

![Picture of conditional formatting: a colour scale on revenue, data bars on units and bold blue West rows.](images/14_cf_example.png)

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Is the first order from the West?

**Scenario:** The rule `=$C2="West"` for the first data row.

```excel
=Sales!C2="West"
```
**Result:** `TRUE`  
**What happened:** The result TRUE means the cell would be coloured.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Two conditions

**Scenario:** West order with 10 or more units.

```excel
=AND(Sales!C2="West",Sales!G2>=10)
```
**Result:** `FALSE`  
**What happened:** AND needs both tests to be TRUE.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Above average

**Scenario:** Is the first order's revenue above the average?

```excel
=Sales!J2>AVERAGE(Sales!$J$2:$J$41)
```
**Result:** `FALSE`  
**What happened:** The average of the range is the cut-off.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Top 10 percent

**Scenario:** Is the first order in the top 10 percent of revenue?

```excel
=Sales!J2>=PERCENTILE.INC(Sales!$J$2:$J$41,0.9)
```
**Result:** `FALSE`  
**What happened:** PERCENTILE.INC gives the value that 90 percent of orders are below.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Duplicate check

**Scenario:** Does the first order ID appear more than once?

```excel
=COUNTIF(Sales!$A$2:$A$41,Sales!A2)>1
```
**Result:** `FALSE`  
**What happened:** A count above 1 means a duplicate.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Banded rows

**Scenario:** Colour every second row.

```excel
=MOD(ROW(Sales!A2),2)=0
```
**Result:** `TRUE`  
**What happened:** MOD of the row number by 2 is 0 on even rows.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Weekend orders

**Scenario:** Was the first order placed on a weekend?

```excel
=WEEKDAY(Sales!B2,2)>5
```
**Result:** `TRUE`  
**What happened:** With Monday as 1, Saturday is 6 and Sunday is 7.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Old orders

**Scenario:** Is the first order older than 300 days at 7 November 2026?

```excel
=DATE(2026,11,7)-Sales!B2>300
```
**Result:** `TRUE`  
**What happened:** Subtract the dates and compare.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Count the rows that would turn blue

**Scenario:** How many orders are from the West?

```excel
=COUNTIF(Sales!$C$2:$C$41,"West")
```
**Result:** `14`  
**What happened:** Counting with the same rule shows how many cells the format will touch.  
_Find it in sheet `Demo`, cell `D12`._

### Example 10. Traffic light text

**Scenario:** Green for 2,000 or more, Amber for 1,000 or more, otherwise Red.

```excel
=IF(Sales!J2>=2000,"Green",IF(Sales!J2>=1000,"Amber","Red"))
```
**Result:** `Red`  
**What happened:** The same thresholds can drive an icon set.  
_Find it in sheet `Demo`, cell `D13`._

## ⚠️ Common Pitfalls & Performance Tips

- Writing the rule formula for the wrong cell. The formula is relative to the top-left cell of the selected range.
- Forgetting the dollar sign when colouring a whole row (`G2>=10` instead of `$G2>=10`).
- Copy-pasting cells many times. Rules multiply and cover odd ranges. Clean them in Manage Rules.
- Using red and green only. About 1 in 12 men have a colour vision difference.
- Relying on colour alone. Add a symbol or text for printing in black and white.

### 💡 Pro Tips

- Test a rule formula in a spare cell first. If it returns TRUE or FALSE as expected, paste it into the rule.
- Use Format Painter (Home) to copy rules to another table.
- Use "Show Formatting Rules for this Worksheet" in Manage Rules to find hidden rules.
- In a rule, `=TODAY()-$B2>30` flags items older than 30 days and refreshes each day.
- Combine with Tables so new rows get the rules automatically.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What is the difference between a built-in rule and a formula rule?</b></summary>

Built-in rules cover common cases (greater than, top 10, duplicates). A formula rule can test anything that gives TRUE or FALSE, including other columns.

</details>

<details>
<summary><b>Q2. How do you highlight a whole row based on one cell?</b></summary>

Select the whole range, create a formula rule that locks the column of the test cell, for example =$G2>=10.

</details>

<details>
<summary><b>Q3. Why does a formula rule use the first cell of the selection?</b></summary>

Excel applies the formula to the other cells by shifting relative references, as if you copied it. So the formula must be written for the top-left cell.

</details>

<details>
<summary><b>Q4. How do you remove or edit rules?</b></summary>

Home, Conditional Formatting, Manage Rules, then choose the scope (This Worksheet), and edit or delete a rule. Clear Rules removes them from selected cells or the sheet.

</details>

<details>
<summary><b>Q5. What are good practices for colour?</b></summary>

Use few colours, colour-blind-safe palettes, consistent meaning, a legend, and never rely on colour alone.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

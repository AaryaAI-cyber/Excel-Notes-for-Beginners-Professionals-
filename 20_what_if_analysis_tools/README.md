# 20 · What-If Analysis: Goal Seek, Scenarios, Data Tables and Solver

> Ask "what if?" and let Excel find the answer with Goal Seek, Scenario Manager, Data Tables and Solver.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Finance · Managers · CEOs · Analysts · Operations |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 19 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of choosing a what-if tool: Goal Seek for one input and one target, Scenario Manager for saved sets, Data Table for a grid and Solver for the best answer with rules.](images/20_whatif_flow.png)

## 🎯 Objective & Business Use Case

Decisions are about the future. "How many units must we sell to break even?", "What happens to the loan payment if the rate goes up 1 percent?", "What mix of products earns the most with limited hours?" What-if tools answer these without rebuilding the model, and they work on any workbook that has input cells and a result formula.

**By the end of this module you will be able to:**

- Build a model with clear inputs
- Goal Seek: one input, one target
- Scenario Manager: save sets of inputs
- Data Table: a grid of answers
- Solver: the best answer with rules
- Forecast Sheet and good habits

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Input cell**: a cell you can change (price, rate, units).
> - **Result cell**: a cell that depends on the inputs through a formula (profit, payment).
> - **Goal Seek**: finds the one input value that makes a result equal a target.
> - **Scenario**: a saved set of input values, such as Worst, Base and Best.
> - **Data Table**: a grid that recalculates a formula for many input values at once.
> - **Solver**: an add-in that finds the best answer (maximum, minimum or target) with several inputs and rules.
> - **Constraint**: a rule that limits the answer, such as hours available are at most 100.

## 🪜 Step-by-Step Practical Walkthrough

![WhatIf sheet showing the break-even model with blue input cells and result formulas.](images/20_whatif_grid.png)

_Inputs are blue. B6 is the break-even formula._

### Step 1. Build a model with clear inputs

Put inputs in labelled cells (blue), and make the result a formula that uses them. The WhatIf sheet has four small models: break-even, loan, scenario growth and product mix. Without a model that responds to inputs, a what-if tool has nothing to work on.

### Step 2. Goal Seek: one input, one target

Data, What-If Analysis, Goal Seek. Set cell: the result (B8, profit). To value: 5000. By changing cell: the input (B7, units sold). Excel tries values until profit reaches 5,000. It answers 1,250 units here. It changes only one input at a time and works best when the result moves smoothly.

![Sensitivity grid built with PMT, showing monthly payment for several rates and loan lengths.](images/20_sensitivity_grid.png)

### Step 3. Scenario Manager: save sets of inputs

Data, What-If Analysis, Scenario Manager, Add. Name a scenario (Worst), choose the changing cells and type their values. Add Base and Best, then Show or build a Summary report to compare them side by side. A simple alternative is a scenario number in one cell and `CHOOSE` or `INDEX` to pick the values (see B24 and B25 on the sheet).

### Step 4. Data Table: a grid of answers

Build a table with one input down the side and another across the top, with the formula in the corner. Select the table and choose Data, What-If Analysis, Data Table, then give the Row input cell and the Column input cell. Excel fills the grid with `{=TABLE(...)}`. The sheet shows the same grid built with ordinary formulas (rows 18 to 22) so you can see the idea.

### Step 5. Solver: the best answer with rules

Data, Solver. Set Objective: total profit (B37), To: Max. By changing: the units (B31 to C31). Add constraints: hours used (B36) at most hours available (B35), units at most demand (row 34), units integers and at least 0. Choose Simplex LP and Solve. The answer here is 20 of Product A and 60 of Product B, giving a profit of 2,600.

### Step 6. Forecast Sheet and good habits

Data, Forecast Sheet projects a time series using exponential smoothing (it uses the FORECAST.ETS functions). Always keep the original inputs, note the assumptions, and test that the answer makes sense by hand.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Break-even units

**Scenario:** How many units cover the fixed costs?

```excel
=WhatIf!B6
```
**Result:** `1000`  
**What happened:** Fixed costs divided by the profit per unit (price minus variable cost).  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Profit at a test volume

**Scenario:** Profit when 1,500 units are sold.

```excel
=WhatIf!B10
```
**Result:** `10,000`  
**What happened:** Change B9 or the price and the profit updates.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Loan payment

**Scenario:** Monthly payment on 25,000 at 8 percent for 5 years.

```excel
=WhatIf!B15
```
**Result:** `506.9099`  
**What happened:** PMT turns the loan terms into a monthly payment.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. One cell of the sensitivity grid

**Scenario:** Payment at 8 percent over 4 years (the same loan).

```excel
=WhatIf!C21
```
**Result:** `610.3231`  
**What happened:** Each cell of the grid uses PMT with its own rate and years.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Scenario result

**Scenario:** Next year revenue under the Base scenario (growth 5 percent).

```excel
=WhatIf!B27
```
**Result:** `105,000`  
**What happened:** The scenario number in B24 chooses the growth rate with CHOOSE.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Goal Seek by algebra

**Scenario:** How many units give a profit of 5,000?

```excel
=(5000+WhatIf!B3)/(WhatIf!B4-WhatIf!B5)
```
**Result:** `1250`  
**What happened:** Goal Seek finds this number by trial. For simple formulas you can also solve it directly.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Check the Solver answer: profit

**Scenario:** Profit for 20 of Product A and 60 of Product B.

```excel
=20*WhatIf!B32+60*WhatIf!C32
```
**Result:** `2600`  
**What happened:** This is the optimum that Solver should find.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Check the Solver answer: hours

**Scenario:** Hours used by that mix.

```excel
=20*WhatIf!B33+60*WhatIf!C33
```
**Result:** `100`  
**What happened:** The mix uses exactly the 100 hours available.  
_Find it in sheet `Demo`, cell `D11`._

## ⚠️ Common Pitfalls & Performance Tips

- Using Goal Seek on a result that is not linked to the changing cell by a formula. It will not move.
- Typing a number over a formula and then running what-if tools. The model no longer reacts.
- Forgetting to switch on the Solver add-in and not seeing it on the Data tab.
- Reading a Data Table and expecting normal formulas. It is a special array, and recalculation can be slow in big files.
- Not setting integer constraints in Solver when units must be whole numbers.

### 💡 Pro Tips

- Goal Seek writes the answer into the input cell. Copy the original value first if you want to go back.
- Use Scenario Manager's Summary report to produce a clean comparison sheet.
- Set Automatic Except Data Tables in Formulas, Calculation Options when Data Tables slow you down.
- Keep a Results area that does not depend on Solver's changing cells being unchanged, and write the settings down.
- Name inputs (FixedCosts, Price) so the model reads like a sentence.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

Goal Seek, Scenario Manager and Data Tables are on the Data tab in every version. Solver is an add-in that you switch on once (File, Options, Add-ins, Manage Excel Add-ins, Go, tick Solver Add-in). Forecast Sheet is in Excel 2016 and later.

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What is the difference between Goal Seek and Solver?</b></summary>

Goal Seek changes one input to reach one target value. Solver can change many inputs, maximise or minimise a result and respect constraints.

</details>

<details>
<summary><b>Q2. When would you use a Data Table?</b></summary>

To see a result for many combinations of one or two inputs at once, such as a loan payment for different rates and years.

</details>

<details>
<summary><b>Q3. How is Scenario Manager different from a Data Table?</b></summary>

Scenario Manager saves named sets of several inputs (Worst, Base, Best) and compares them. A Data Table varies one or two inputs across a grid.

</details>

<details>
<summary><b>Q4. What do you need before you can run Solver?</b></summary>

A model with a result cell, changing cells and a formula connecting them, and the Solver add-in switched on.

</details>

<details>
<summary><b>Q5. What is break-even?</b></summary>

The volume where revenue equals total costs, so profit is zero. It equals fixed costs divided by the profit per unit.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, WhatIf, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

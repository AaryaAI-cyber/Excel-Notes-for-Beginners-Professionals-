# 🏋️ Exercises and Solutions · 20 What-If Analysis: Goal Seek, Scenarios, Data Tables and Solver

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | What are the three things Goal Seek needs? |
| 2 | 🟢 Easy | What is the break-even number of units? |
| 3 | 🟢 Easy | How do you switch on the Solver add-in? |
| 4 | 🟡 Medium | How many units give a profit of 5,000? Solve it with a formula. |
| 5 | 🟡 Medium | What is the monthly payment at 7 percent over 3 years on 25,000? Read the sensitivity grid. |
| 6 | 🟡 Medium | What revenue do you expect next year in the Best scenario (growth 9 percent) on a base of 100,000? |
| 7 | 🔴 Hard | Write the Solver set-up for the product mix model: objective, changing cells, constraints. |
| 8 | 🔴 Hard | A colleague says "the Data Table did not update". What are two possible reasons? |

## Exercise 1 · 🟢 Easy

**Task:** What are the three things Goal Seek needs?

<details>
<summary>Show solution</summary>

**Explanation:** A Set cell (the result formula), a To value (the target) and a By changing cell (the input).

</details>

## Exercise 2 · 🟢 Easy

**Task:** What is the break-even number of units?

<details>
<summary>Show solution</summary>

```excel
=WhatIf!B6
```
**Result:** `1000`

**Explanation:** Read the model result.

</details>

## Exercise 3 · 🟢 Easy

**Task:** How do you switch on the Solver add-in?

<details>
<summary>Show solution</summary>

**Explanation:** File, Options, Add-ins, Manage Excel Add-ins, Go, tick Solver Add-in, OK. The Solver button then appears on the Data tab.

</details>

## Exercise 4 · 🟡 Medium

**Task:** How many units give a profit of 5,000? Solve it with a formula.

<details>
<summary>Show solution</summary>

```excel
=(5000+WhatIf!B3)/(WhatIf!B4-WhatIf!B5)
```
**Result:** `1250`

**Explanation:** Add the target to the fixed costs and divide by the profit per unit.

</details>

## Exercise 5 · 🟡 Medium

**Task:** What is the monthly payment at 7 percent over 3 years on 25,000? Read the sensitivity grid.

<details>
<summary>Show solution</summary>

```excel
=WhatIf!B20
```
**Result:** `771.9274`

**Explanation:** Row 20 is 7 percent and column B is 3 years.

</details>

## Exercise 6 · 🟡 Medium

**Task:** What revenue do you expect next year in the Best scenario (growth 9 percent) on a base of 100,000?

<details>
<summary>Show solution</summary>

```excel
=WhatIf!B26*(1+0.09)
```
**Result:** `109,000`

**Explanation:** Multiply by one plus the growth.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Write the Solver set-up for the product mix model: objective, changing cells, constraints.

<details>
<summary>Show solution</summary>

**Explanation:** Set Objective B37 to Max. By changing B31:C31. Constraints: B36 <= B35; B31:C31 <= B34:C34; B31:C31 >= 0; B31:C31 = integer. Method: Simplex LP. Result: 20 of A and 60 of B, profit 2,600.

</details>

## Exercise 8 · 🔴 Hard

**Task:** A colleague says "the Data Table did not update". What are two possible reasons?

<details>
<summary>Show solution</summary>

**Explanation:** Calculation is set to Automatic Except Data Tables (press F9 to update), or the row and column input cells point to the wrong cells so the formula does not use them.

</details>

---
[⬅️ Back to the notes](README.md)

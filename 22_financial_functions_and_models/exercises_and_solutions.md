# 🏋️ Exercises and Solutions · 22 Financial Functions and Models: PMT, NPV, IRR, Loan Schedule, DCF and Budgeting

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | What is the monthly payment on a loan of 25,000 at 8 percent for 5 years? |
| 2 | 🟢 Easy | Why does a monthly loan use rate divided by 12? |
| 3 | 🟢 Easy | What is the straight-line depreciation for a 20,000 asset with 2,000 salvage value over 6 years? |
| 4 | 🟡 Medium | What is the monthly payment on 10,000 at 6 percent over 10 years? |
| 5 | 🟡 Medium | What is the NPV of the project cash flows at a discount rate of 12 percent? |
| 6 | 🟡 Medium | What did the Marketing budget overspend as a percent of its budget? |
| 7 | 🔴 Hard | How much do you need to save each month to reach 50,000 in 5 years at 6 percent a year? |
| 8 | 🔴 Hard | Project A has IRR 14 percent and NPV 8,000 at 10 percent. Project B has IRR 12 percent and NPV 15,000 at 10 percent. Which would you pick and why? |

## Exercise 1 · 🟢 Easy

**Task:** What is the monthly payment on a loan of 25,000 at 8 percent for 5 years?

<details>
<summary>Show solution</summary>

```excel
=Loan!B6
```
**Result:** `506.9099`

**Explanation:** Read the result of PMT from the Loan sheet.

</details>

## Exercise 2 · 🟢 Easy

**Task:** Why does a monthly loan use rate divided by 12?

<details>
<summary>Show solution</summary>

**Explanation:** PMT needs the rate per period. A yearly rate of 8 percent is 0.08/12 for each month, and the number of periods is the years times 12.

</details>

## Exercise 3 · 🟢 Easy

**Task:** What is the straight-line depreciation for a 20,000 asset with 2,000 salvage value over 6 years?

<details>
<summary>Show solution</summary>

```excel
=SLN(20000,2000,6)
```
**Result:** `3000`

**Explanation:** SLN divides cost minus salvage by the life.

</details>

## Exercise 4 · 🟡 Medium

**Task:** What is the monthly payment on 10,000 at 6 percent over 10 years?

<details>
<summary>Show solution</summary>

```excel
=PMT(0.06/12,120,-10000)
```
**Result:** `111.0205`

**Explanation:** PMT with 120 periods.

</details>

## Exercise 5 · 🟡 Medium

**Task:** What is the NPV of the project cash flows at a discount rate of 12 percent?

<details>
<summary>Show solution</summary>

```excel
=NPV(0.12,DCF!B5:B9)+DCF!B4
```
**Result:** `22,104.4852`

**Explanation:** NPV of years 1 to 5 plus year 0.

</details>

## Exercise 6 · 🟡 Medium

**Task:** What did the Marketing budget overspend as a percent of its budget?

<details>
<summary>Show solution</summary>

```excel
=Budget!E6
```
**Result:** `20.0%`

**Explanation:** Read the variance percent for Marketing (row 6).

</details>

## Exercise 7 · 🔴 Hard

**Task:** How much do you need to save each month to reach 50,000 in 5 years at 6 percent a year?

<details>
<summary>Show solution</summary>

```excel
=PMT(0.06/12,60,0,50000)
```
**Result:** `-716.6401`

**Explanation:** PMT on a future value. The sign makes the payment negative.

</details>

## Exercise 8 · 🔴 Hard

**Task:** Project A has IRR 14 percent and NPV 8,000 at 10 percent. Project B has IRR 12 percent and NPV 15,000 at 10 percent. Which would you pick and why?

<details>
<summary>Show solution</summary>

**Explanation:** Usually the one with the higher NPV (B), because NPV measures the value added in money at the required rate. IRR ignores the size of the project. Check that the projects are comparable in size, life and risk.

</details>

---
[⬅️ Back to the notes](README.md)

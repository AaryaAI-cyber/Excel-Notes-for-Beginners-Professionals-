# 22 · Financial Functions and Models: PMT, NPV, IRR, Loan Schedule, DCF and Budgeting

> Calculate loan payments, savings growth, NPV and IRR, and build a loan schedule, a DCF and a budget tracker.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Finance · Managers · CEOs · Analysts · Students |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 21 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of financial functions: PMT for payments, FV and PV for growth, NPV and IRR for return, NPER and RATE for term and rate, SLN for depreciation.](images/22_finance_flow.png)

## 🎯 Objective & Business Use Case

Money questions come up in every job. Can we afford this loan? Is the project worth the investment? Are we over budget? Excel's financial functions answer these with a few arguments, and financial models (loan schedule, DCF, budget) show the logic behind the answer.

**By the end of this module you will be able to:**

- Know the sign convention and the rate trap
- Loan payments
- Savings and investment growth
- Build a loan schedule
- Judge an investment with NPV and IRR
- Budget against actual

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Time value of money**: money today is worth more than the same money later, because it can earn interest.
> - **Present value (PV)**: what a future amount is worth today.
> - **Future value (FV)**: what money will be worth later after interest.
> - **NPV**: net present value: the sum of future cash flows discounted to today, minus the investment. A positive NPV adds value.
> - **IRR**: internal rate of return: the discount rate that makes the NPV zero.
> - **Amortisation**: paying a loan back in equal instalments that include interest and principal.
> - **Sign convention**: money you pay out is negative and money you receive is positive.

## 🪜 Step-by-Step Practical Walkthrough

![Loan sheet with the amortisation schedule: opening balance, payment, interest, principal and closing balance.](images/22_loan_grid.png)

_Each row is one monthly payment. Interest is the opening balance times the monthly rate._

### Step 1. Know the sign convention and the rate trap

In `PMT`, `FV`, `PV` and friends, cash you pay out is negative and cash you receive is positive, so a loan you receive is positive and the payment comes out negative (or you place a minus in front of the amount). Also match the rate to the period: a monthly loan needs `rate/12` and `years*12` periods.

### Step 2. Loan payments

`=PMT(rate, nper, pv)` gives the payment per period. `=PMT(0.08/12, 60, -25000)` is the monthly payment on a 25,000 loan at 8 percent for 5 years. `IPMT` gives the interest part and `PPMT` the principal part of a payment. `RATE` finds the interest rate and `NPER` the number of periods.

![DCF sheet with project cash flows, cumulative cash and the NPV, IRR and payback results.](images/22_dcf_grid.png)

### Step 3. Savings and investment growth

`=FV(rate, nper, pmt, [pv])` shows what regular saving grows to. `PV` goes the other way. The same functions handle lump sums: `=FV(0.06,10,0,-1000)` is what 1,000 becomes after 10 years at 6 percent.

### Step 4. Build a loan schedule

Lay out Period, Opening balance, Payment, Interest, Principal and Closing balance. Interest = opening balance x rate per period. Principal = payment minus interest. Closing = opening minus principal. The next opening is the previous closing. At the end the balance is close to zero. See the Loan sheet.

### Step 5. Judge an investment with NPV and IRR

`=NPV(rate, future_cash_flows) + initial_investment`. The NPV function assumes the first value comes at the end of period 1, so the investment today (year 0) is added outside it. `=IRR(range)` includes year 0 inside the range. If NPV is above 0 or IRR is above the required return, the project clears the bar. Use `XNPV` and `XIRR` when cash flows have exact dates.

### Step 6. Budget against actual

List items with Budget, Actual, Variance (actual minus budget) and Variance percent (variance divided by budget). Use `IF` to flag overspend and conditional formatting to colour it. Review the biggest variances first.

![Two charts: loan balance falling over 60 months, and the split of each payment into principal and interest.](images/22_loan_chart.png)

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Monthly loan payment

**Scenario:** Payment per month on 25,000 at 8 percent for 5 years.

```excel
=Loan!B6
```
**Result:** `506.9099`  
**What happened:** PMT turns the loan terms into a payment.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Total interest

**Scenario:** Total interest over the life of the loan.

```excel
=Loan!D71
```
**Result:** `5,414.5914`  
**What happened:** The schedule adds the interest of all 60 months.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Interest in month 1

**Scenario:** The interest part of the first payment.

```excel
=IPMT(0.08/12,1,60,-25000)
```
**Result:** `166.6667`  
**What happened:** In month 1 the interest is the balance times the monthly rate (25,000 x 0.08/12).  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Principal in month 1

**Scenario:** The principal part of the first payment.

```excel
=PPMT(0.08/12,1,60,-25000)
```
**Result:** `340.2432`  
**What happened:** The payment minus the interest.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Balance after one year

**Scenario:** How much is still owed after 12 payments?

```excel
=Loan!F21
```
**Result:** `20,763.9974`  
**What happened:** The closing balance of period 12 in the schedule.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Future value of saving

**Scenario:** Saving 200 a month for 10 years at 6 percent a year.

```excel
=FV(0.06/12,120,-200)
```
**Result:** `32,775.8694`  
**What happened:** Monthly rate, 120 months and the payment as a negative number.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. NPV of a project

**Scenario:** Net present value of the project at 10 percent.

```excel
=DCF!B11
```
**Result:** `29,078.6769`  
**What happened:** The future cash flows are discounted by NPV and the 100,000 investment is added.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. IRR of a project

**Scenario:** The return that makes the NPV zero.

```excel
=DCF!B12
```
**Result:** `19.7%`  
**What happened:** If IRR is above your required return the project is attractive.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Payback year

**Scenario:** In which year does the cumulative cash flow turn positive?

```excel
=DCF!B13
```
**Result:** `4`  
**What happened:** COUNTIF counts the years with negative cumulative cash (years 0 to 3), so the payback falls in year 4.  
_Find it in sheet `Demo`, cell `D12`._

### Example 10. Number of payments

**Scenario:** How many months to repay 25,000 at 8 percent with 500 a month?

```excel
=NPER(0.08/12,-500,25000)
```
**Result:** `61.0`  
**What happened:** NPER returns the number of periods.  
_Find it in sheet `Demo`, cell `D13`._

### Example 11. Budget variance

**Scenario:** Total actual minus total budget.

```excel
=Budget!D9
```
**Result:** `4000`  
**What happened:** A positive variance on a cost line means overspend.  
_Find it in sheet `Demo`, cell `D14`._

### Example 12. Straight-line depreciation

**Scenario:** Yearly depreciation of a machine costing 10,000, worth 1,000 after 5 years.

```excel
=SLN(10000,1000,5)
```
**Result:** `1800`  
**What happened:** SLN spreads the cost minus salvage evenly over the life.  
_Find it in sheet `Demo`, cell `D15`._

## ⚠️ Common Pitfalls & Performance Tips

- Forgetting to divide the annual rate by 12 and multiply the years by 12 for monthly loans.
- Wrong signs. A positive PV with a positive PMT returns an error or a negative number.
- Including the year 0 investment inside NPV. NPV treats the first value as period 1. Add year 0 outside.
- Using IRR when cash flows change sign many times. It may have several answers.
- Hard-coding rates inside formulas. Put them in labelled input cells.

### 💡 Pro Tips

- Check a model: the closing balance of a loan schedule must end at about zero.
- Use `XNPV` and `XIRR` when payments fall on irregular dates.
- Format inputs blue and formulas black so reviewers can see assumptions.
- Use Goal Seek on the rate to find the interest rate that gives a target payment.
- For effective annual rates use EFFECT and NOMINAL.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What does PMT return and what are its main arguments?</b></summary>

The payment per period for a loan. Arguments: rate per period, number of periods, present value (loan amount). Optional future value and payment type.

</details>

<details>
<summary><b>Q2. Why does NPV in Excel need the investment added separately?</b></summary>

NPV discounts all values as if they come at the end of each period starting with period 1. A cash flow today (year 0) is not discounted, so you add it outside NPV.

</details>

<details>
<summary><b>Q3. What is IRR?</b></summary>

The discount rate at which the NPV of the cash flows is zero. It is the project's rate of return.

</details>

<details>
<summary><b>Q4. How do you build a loan amortisation schedule?</b></summary>

Opening balance, then interest (balance x rate per period), principal (payment minus interest), and closing balance (opening minus principal). Repeat for each period.

</details>

<details>
<summary><b>Q5. What is the difference between IPMT and PPMT?</b></summary>

IPMT is the interest part of a payment in a given period. PPMT is the principal part. Together they equal the payment.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Loan, DCF, Budget, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

# 23 · Business Analytics Cases: Sales, Marketing, Inventory, HR and Finance

> Solve five realistic business problems end to end with the formulas you have learned.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Analysts · Managers · Finance · Marketing · Operations · HR |
| **Excel version** | Excel 2019 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 22 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of the business case method: question, data, calculation, check, decision.](images/23_case_flow.png)

## 🎯 Objective & Business Use Case

Employers hire analysts to answer business questions, not to recite functions. Each case below starts with a question a manager would ask, shows the numbers that answer it and ends with a decision. The data is fictional, but the questions are the ones teams ask every week.

**By the end of this module you will be able to:**

- Method: question, data, calculation, decision
- Case 1, sales: who and what drives revenue?
- Case 2, marketing: which channel is worth the money?
- Case 3, inventory: what must we order?
- Case 4, HR: pay and performance
- Case 5, finance: profit and margin

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **CPL**: cost per lead, spend divided by leads.
> - **Conversion rate**: the share of leads who become customers.
> - **ROI**: return on investment, (gain minus cost) divided by cost.
> - **Reorder level**: the stock level at which you order more.
> - **Net margin**: net profit divided by revenue.
> - **Variance**: the difference between actual and plan.

## 🪜 Step-by-Step Practical Walkthrough

![Marketing sheet with spend, clicks, leads, customers, cost per lead and conversion rate by campaign.](images/23_marketing_grid.png)

_Cost per lead (H) and conversion rate (I) are formulas._

### Step 1. Method: question, data, calculation, decision

For every case write the **question** in one line, list the **data** you need, build the **calculation** in a clear table, and finish with a **decision** in one sentence. A number without a decision is only a number.

### Step 2. Case 1, sales: who and what drives revenue?

Question: which products and salespeople bring the most revenue and where is the risk? Use SUMIFS by salesperson and category, share of total, and a pivot table. Decision: coach the weakest region, protect the best-selling product line.

![Inventory sheet with stock, reorder level, unit cost and stock value.](images/23_inventory_grid.png)

### Step 3. Case 2, marketing: which channel is worth the money?

Question: Email or Search? Calculate cost per lead (spend divided by leads), conversion rate (customers divided by leads) and ROI using a stated revenue per customer (see the Assumptions sheet). Decision: move budget to the channel with the better ROI, if it can scale.

### Step 4. Case 3, inventory: what must we order?

Question: which items are below their reorder level and what will it cost to restock? Use `SUMPRODUCT` with the test Stock < ReorderLevel, then cost = missing units times unit cost. Decision: place the orders and review levels for items that run out often.

### Step 5. Case 4, HR: pay and performance

Question: are pay and performance consistent across departments? Use AVERAGEIFS for salary by department and COUNTIFS for the share of rating 4 and above. Decision: review departments where pay is high but ratings are low, or the other way round.

### Step 6. Case 5, finance: profit and margin

Question: how profitable was the year and which month was best? Net profit = revenue minus cost of goods minus operating expenses. Net margin = net profit divided by revenue. Decision: look at what made the best month special and repeat it.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Salesperson revenue

**Scenario:** Revenue of the salesperson Asha.

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$D$2:$D$41,"Asha")
```
**Result:** `14,172`  
**What happened:** A SUMIFS by name gives each person's total.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Category share

**Scenario:** What share of revenue does Hardware bring?

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$F$2:$F$41,"Hardware")/SUM(Sales!$J$2:$J$41)
```
**Result:** `46.2%`  
**What happened:** A share of the total shows dependence on one line.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Email cost per lead

**Scenario:** Total Email spend divided by total Email leads.

```excel
=SUMIFS(Marketing!$D$2:$D$25,Marketing!$B$2:$B$25,"Email")/SUMIFS(Marketing!$F$2:$F$25,Marketing!$B$2:$B$25,"Email")
```
**Result:** `3.5867`  
**What happened:** Divide totals, not averages of ratios.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Search conversion rate

**Scenario:** Customers divided by leads for Search.

```excel
=SUMIFS(Marketing!$G$2:$G$25,Marketing!$B$2:$B$25,"Search")/SUMIFS(Marketing!$F$2:$F$25,Marketing!$B$2:$B$25,"Search")
```
**Result:** `5.5%`  
**What happened:** A conversion rate shows lead quality.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Search ROI

**Scenario:** Return on Search spend if each customer is worth the Assumptions value.

```excel
=(SUMIFS(Marketing!$G$2:$G$25,Marketing!$B$2:$B$25,"Search")*Assumptions!B3-SUMIFS(Marketing!$D$2:$D$25,Marketing!$B$2:$B$25,"Search"))/SUMIFS(Marketing!$D$2:$D$25,Marketing!$B$2:$B$25,"Search")
```
**Result:** `-47.9%`  
**What happened:** ROI = (customers times value minus spend) divided by spend. Change the assumption and the ROI updates.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Items below reorder level

**Scenario:** How many items need restocking?

```excel
=SUMPRODUCT(--(Inventory!$D$2:$D$21<Inventory!$E$2:$E$21))
```
**Result:** `5`  
**What happened:** The test is TRUE where stock is under the reorder level.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Total stock value

**Scenario:** Value of all stock on hand.

```excel
=SUM(Inventory!$I$2:$I$21)
```
**Result:** `37,236.7`  
**What happened:** Column I holds stock times unit cost.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Cost to restock

**Scenario:** Cost to bring low-stock items up to 1.2 times their reorder level.

```excel
=SUMPRODUCT((Inventory!$D$2:$D$21<Inventory!$E$2:$E$21)*(Inventory!$E$2:$E$21*Assumptions!B4-Inventory!$D$2:$D$21)*Inventory!$F$2:$F$21)
```
**Result:** `878.5`  
**What happened:** Only rows below the level count. Missing units times unit cost gives the order value.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Average salary by department

**Scenario:** Average salary in Engineering.

```excel
=AVERAGEIFS(Employees!$F$2:$F$25,Employees!$C$2:$C$25,"Engineering")
```
**Result:** `91,000`  
**What happened:** AVERAGEIFS compares pay between departments.  
_Find it in sheet `Demo`, cell `D12`._

### Example 10. High performer share

**Scenario:** Share of employees rated 4 or 5.

```excel
=COUNTIF(Employees!$G$2:$G$25,">=4")/COUNT(Employees!$G$2:$G$25)
```
**Result:** `62.5%`  
**What happened:** Count of high ratings divided by all ratings.  
_Find it in sheet `Demo`, cell `D13`._

### Example 11. Net margin for the year

**Scenario:** Total net profit divided by total revenue.

```excel
=SUM(Finance!$F$2:$F$13)/SUM(Finance!$B$2:$B$13)
```
**Result:** `24.9%`  
**What happened:** A single measure of profitability.  
_Find it in sheet `Demo`, cell `D14`._

### Example 12. Best month by profit

**Scenario:** Which month had the highest net profit?

```excel
=TEXT(INDEX(Finance!$A$2:$A$13,MATCH(MAX(Finance!$F$2:$F$13),Finance!$F$2:$F$13,0)),"mmmm")
```
**Result:** `December`  
**What happened:** MAX, MATCH and INDEX find the month. TEXT shows its name.  
_Find it in sheet `Demo`, cell `D15`._

## ⚠️ Common Pitfalls & Performance Tips

- Averaging percentages (an average of rates) instead of dividing totals. It gives the wrong overall rate.
- Hiding assumptions inside formulas. Put the revenue per customer in a cell, and say where it came from.
- Stopping at the number and giving no recommendation.
- Mixing up the timing of data. Compare like periods with like.
- Using small samples for conclusions, for example two months of one channel.

### 💡 Pro Tips

- Check each result with a second method (a pivot table or a filter and status bar total).
- Write the business question on the sheet above the calculation.
- Show the formula for one row, then fill down, so reviewers can audit it.
- Round for display, but never round inside a calculation unless the business rule says so.
- Add a "So what?" line under every result.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2019 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ❌ | ✅ | ✅ | ✅ | ✅ |

The cases use SUMIFS, COUNTIFS, SUMPRODUCT and INDEX-MATCH, which work in Excel 2016. MAXIFS (used in the exercises) needs Excel 2019 or Microsoft 365.

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. How would you find the best marketing channel?</b></summary>

Compare cost per lead, conversion rate and ROI per channel, using totals. Check the volume, because a cheap channel may not scale.

</details>

<details>
<summary><b>Q2. How do you find the items to reorder?</b></summary>

Compare stock with the reorder level (SUMPRODUCT or a helper column), calculate the quantity needed and multiply by unit cost.

</details>

<details>
<summary><b>Q3. How do you calculate net margin?</b></summary>

Net profit divided by revenue, where net profit is revenue minus cost of goods sold minus operating expenses.

</details>

<details>
<summary><b>Q4. Why use totals when calculating a conversion rate across months?</b></summary>

Because averaging monthly rates gives equal weight to small and large months. Total customers divided by total leads weights each lead equally.

</details>

<details>
<summary><b>Q5. How do you present a result to a manager?</b></summary>

Start with the answer and the decision, then show the key numbers and a simple chart, and mention assumptions and risks in one or two lines.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Marketing, Inventory, Employees, Finance, Assumptions, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

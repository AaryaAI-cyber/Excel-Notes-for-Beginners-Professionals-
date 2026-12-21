# 🏋️ Exercises and Solutions · 23 Business Analytics Cases: Sales, Marketing, Inventory, HR and Finance

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | What is Zoya's total revenue? |
| 2 | 🟢 Easy | How many items are below their reorder level? |
| 3 | 🟢 Easy | What is the total net profit for the year? |
| 4 | 🟡 Medium | What is the cost per lead for the Search channel? |
| 5 | 🟡 Medium | What is the average rating in the Sales department? |
| 6 | 🟡 Medium | What share of stock value is in the Furniture category? |
| 7 | 🔴 Hard | What was the largest order in the West region? Use a function that applies a rule to a maximum. |
| 8 | 🔴 Hard | Write a three-sentence recommendation for the marketing case: which channel gets more budget? |

## Exercise 1 · 🟢 Easy

**Task:** What is Zoya's total revenue?

<details>
<summary>Show solution</summary>

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$D$2:$D$41,"Zoya")
```
**Result:** `12,098`

**Explanation:** SUMIFS by salesperson.

</details>

## Exercise 2 · 🟢 Easy

**Task:** How many items are below their reorder level?

<details>
<summary>Show solution</summary>

```excel
=SUMPRODUCT(--(Inventory!$D$2:$D$21<Inventory!$E$2:$E$21))
```
**Result:** `5`

**Explanation:** SUMPRODUCT with the comparison.

</details>

## Exercise 3 · 🟢 Easy

**Task:** What is the total net profit for the year?

<details>
<summary>Show solution</summary>

```excel
=SUM(Finance!$F$2:$F$13)
```
**Result:** `315,778`

**Explanation:** Add the NetProfit column.

</details>

## Exercise 4 · 🟡 Medium

**Task:** What is the cost per lead for the Search channel?

<details>
<summary>Show solution</summary>

```excel
=SUMIFS(Marketing!$D$2:$D$25,Marketing!$B$2:$B$25,"Search")/SUMIFS(Marketing!$F$2:$F$25,Marketing!$B$2:$B$25,"Search")
```
**Result:** `12.6781`

**Explanation:** Total spend divided by total leads for Search.

</details>

## Exercise 5 · 🟡 Medium

**Task:** What is the average rating in the Sales department?

<details>
<summary>Show solution</summary>

```excel
=AVERAGEIFS(Employees!$G$2:$G$25,Employees!$C$2:$C$25,"Sales")
```
**Result:** `3.75`

**Explanation:** AVERAGEIFS on the rating column.

</details>

## Exercise 6 · 🟡 Medium

**Task:** What share of stock value is in the Furniture category?

<details>
<summary>Show solution</summary>

```excel
=SUMIFS(Inventory!$I$2:$I$21,Inventory!$C$2:$C$21,"Furniture")/SUM(Inventory!$I$2:$I$21)
```
**Result:** `76.2%`

**Explanation:** SUMIFS on the stock value column divided by the total.

</details>

## Exercise 7 · 🔴 Hard

**Task:** What was the largest order in the West region? Use a function that applies a rule to a maximum.

<details>
<summary>Show solution</summary>

```excel
=MAXIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"West")
```
**Result:** `2880`

**Explanation:** MAXIFS (Excel 2019 or later).

</details>

## Exercise 8 · 🔴 Hard

**Task:** Write a three-sentence recommendation for the marketing case: which channel gets more budget?

<details>
<summary>Show solution</summary>

**Explanation:** Compare ROI and conversion for Email and Search from the Demo sheet, state the assumption (revenue per customer), and add a warning: check whether the better channel can take more spend without the cost per lead rising. Name the data you would check next, such as monthly trends.

</details>

---
[⬅️ Back to the notes](README.md)

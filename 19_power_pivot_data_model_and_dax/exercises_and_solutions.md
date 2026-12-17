# 🏋️ Exercises and Solutions · 19 Power Pivot, the Data Model and DAX Basics

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | What is a measure? |
| 2 | 🟢 Easy | Which Excel formula gives the same value as Total Revenue := SUM(Sales[Revenue])? |
| 3 | 🟢 Easy | How many orders does COUNTROWS(Sales) return? |
| 4 | 🟡 Medium | Write the DAX for South revenue, and check it with an Excel formula. |
| 5 | 🟡 Medium | What share of total revenue comes from the South region? |
| 6 | 🟡 Medium | Between Prices and Sales, which table is on the "one" side of the relationship and why? |
| 7 | 🔴 Hard | Write the DAX for average revenue per order and check the number in Excel. |
| 8 | 🔴 Hard | Which manager is responsible for the region of the first order, using the Regions table? |

## Exercise 1 · 🟢 Easy

**Task:** What is a measure?

<details>
<summary>Show solution</summary>

**Explanation:** A DAX calculation that is evaluated when needed in a pivot, using the current filters.

</details>

## Exercise 2 · 🟢 Easy

**Task:** Which Excel formula gives the same value as Total Revenue := SUM(Sales[Revenue])?

<details>
<summary>Show solution</summary>

```excel
=SUM(Sales!$J$2:$J$41)
```
**Result:** `47,476.75`

**Explanation:** SUM of the Revenue column.

</details>

## Exercise 3 · 🟢 Easy

**Task:** How many orders does COUNTROWS(Sales) return?

<details>
<summary>Show solution</summary>

```excel
=COUNTA(Sales!$A$2:$A$41)
```
**Result:** `40`

**Explanation:** Count the order IDs.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Write the DAX for South revenue, and check it with an Excel formula.

<details>
<summary>Show solution</summary>

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"South")
```
**Result:** `9998`

**Explanation:** DAX: South Revenue := CALCULATE([Total Revenue], Sales[Region] = "South"). Excel check: SUMIFS.

</details>

## Exercise 5 · 🟡 Medium

**Task:** What share of total revenue comes from the South region?

<details>
<summary>Show solution</summary>

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"South")/SUM(Sales!$J$2:$J$41)
```
**Result:** `21.1%`

**Explanation:** Part divided by whole. In DAX: DIVIDE([South Revenue], [Total Revenue]).

</details>

## Exercise 6 · 🟡 Medium

**Task:** Between Prices and Sales, which table is on the "one" side of the relationship and why?

<details>
<summary>Show solution</summary>

**Explanation:** Prices (the dimension) is on the one side because each product appears once there. Sales is on the many side because each product appears in many orders.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Write the DAX for average revenue per order and check the number in Excel.

<details>
<summary>Show solution</summary>

```excel
=SUM(Sales!$J$2:$J$41)/COUNTA(Sales!$A$2:$A$41)
```
**Result:** `1,186.9188`

**Explanation:** DAX: Avg Order Value := DIVIDE([Total Revenue], [Orders]). Excel: total divided by order count.

</details>

## Exercise 8 · 🔴 Hard

**Task:** Which manager is responsible for the region of the first order, using the Regions table?

<details>
<summary>Show solution</summary>

```excel
=INDEX(Regions!$B$2:$B$5,MATCH(Sales!C2,Regions!$A$2:$A$5,0))
```
**Result:** `Dev`

**Explanation:** INDEX and MATCH on Regions, the same as RELATED(Regions[Manager]).

</details>

---
[⬅️ Back to the notes](README.md)

# 🏋️ Exercises and Solutions · 13 Sorting, Filtering and Excel Tables

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | Which shortcut turns the filter buttons on and off? |
| 2 | 🟢 Easy | How many orders are in tblSales? |
| 3 | 🟢 Easy | Total revenue of the whole table using structured references. |
| 4 | 🟡 Medium | Revenue of Software orders only, with structured references. |
| 5 | 🟡 Medium | Count only visible rows after a filter. Which function do you use and what is the first argument? |
| 6 | 🟡 Medium | Average units of the table's Laptop orders. |
| 7 | 🔴 Hard | Sort the Sales table by Region A to Z and then Revenue largest to smallest. Give the steps. |
| 8 | 🔴 Hard | Your pivot table does not show new rows added below the data. How would a Table fix this? |

## Exercise 1 · 🟢 Easy

**Task:** Which shortcut turns the filter buttons on and off?

<details>
<summary>Show solution</summary>

**Explanation:** Ctrl + Shift + L on Windows (Cmd + Shift + F also works on a Mac).

</details>

## Exercise 2 · 🟢 Easy

**Task:** How many orders are in tblSales?

<details>
<summary>Show solution</summary>

```excel
=ROWS(tblSales[OrderID])
```
**Result:** `40`

**Explanation:** Count the rows of one column.

</details>

## Exercise 3 · 🟢 Easy

**Task:** Total revenue of the whole table using structured references.

<details>
<summary>Show solution</summary>

```excel
=SUM(tblSales[Revenue])
```
**Result:** `47,476.75`

**Explanation:** SUM over the column.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Revenue of Software orders only, with structured references.

<details>
<summary>Show solution</summary>

```excel
=SUMIFS(tblSales[Revenue],tblSales[Category],"Software")
```
**Result:** `15,482.25`

**Explanation:** SUMIFS on table columns.

</details>

## Exercise 5 · 🟡 Medium

**Task:** Count only visible rows after a filter. Which function do you use and what is the first argument?

<details>
<summary>Show solution</summary>

```excel
=SUBTOTAL(103,tblSales[OrderID])
```
**Result:** `40`

**Explanation:** SUBTOTAL with 103 (count visible) or 109 (sum visible).

</details>

## Exercise 6 · 🟡 Medium

**Task:** Average units of the table's Laptop orders.

<details>
<summary>Show solution</summary>

```excel
=AVERAGEIFS(tblSales[Units],tblSales[Product],"Laptop")
```
**Result:** `3`

**Explanation:** AVERAGEIFS with a text rule.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Sort the Sales table by Region A to Z and then Revenue largest to smallest. Give the steps.

<details>
<summary>Show solution</summary>

**Explanation:** Click inside the table, Data, Sort, Add Level. Level 1: Region, A to Z. Level 2: Revenue, Largest to Smallest. Press OK. Both levels apply together.

</details>

## Exercise 8 · 🔴 Hard

**Task:** Your pivot table does not show new rows added below the data. How would a Table fix this?

<details>
<summary>Show solution</summary>

**Explanation:** Convert the source range to a Table (Ctrl + T) and use the table as the pivot source. New rows join the table, and Refresh brings them into the pivot table.

</details>

---
[⬅️ Back to the notes](README.md)

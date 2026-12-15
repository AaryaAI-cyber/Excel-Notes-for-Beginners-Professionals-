# 🏋️ Exercises and Solutions · 18 Power Query: Get, Clean and Combine Data

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | Where do you find Power Query in Excel? |
| 2 | 🟢 Easy | How many rows does the Sales source have before any steps? |
| 3 | 🟢 Easy | What keyboard shortcut refreshes all queries and pivots? |
| 4 | 🟡 Medium | How many Sales rows would remain after filtering Units greater than 5? |
| 5 | 🟡 Medium | What total revenue does Group By give for the East region? |
| 6 | 🟡 Medium | Clean the name in Contacts!A7 the way Trim plus Capitalize Each Word would. |
| 7 | 🔴 Hard | A table has columns Region, Q1, Q2, Q3, Q4. Which Power Query step makes it one row per region and quarter? |
| 8 | 🔴 Hard | You receive 12 monthly CSV files in one folder every year. How would you combine them so that next year only needs a refresh? |

## Exercise 1 · 🟢 Easy

**Task:** Where do you find Power Query in Excel?

<details>
<summary>Show solution</summary>

**Explanation:** On the Data tab, in the Get & Transform Data group (Get Data, From Table/Range, From Text/CSV).

</details>

## Exercise 2 · 🟢 Easy

**Task:** How many rows does the Sales source have before any steps?

<details>
<summary>Show solution</summary>

```excel
=ROWS(Sales!$A$2:$A$41)
```
**Result:** `40`

**Explanation:** Count the order IDs.

</details>

## Exercise 3 · 🟢 Easy

**Task:** What keyboard shortcut refreshes all queries and pivots?

<details>
<summary>Show solution</summary>

**Explanation:** Ctrl + Alt + F5 on Windows.

</details>

## Exercise 4 · 🟡 Medium

**Task:** How many Sales rows would remain after filtering Units greater than 5?

<details>
<summary>Show solution</summary>

```excel
=COUNTIF(Sales!$G$2:$G$41,">5")
```
**Result:** `28`

**Explanation:** Use COUNTIF with a greater-than rule.

</details>

## Exercise 5 · 🟡 Medium

**Task:** What total revenue does Group By give for the East region?

<details>
<summary>Show solution</summary>

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"East")
```
**Result:** `13,952.25`

**Explanation:** SUMIFS with the region.

</details>

## Exercise 6 · 🟡 Medium

**Task:** Clean the name in Contacts!A7 the way Trim plus Capitalize Each Word would.

<details>
<summary>Show solution</summary>

```excel
=PROPER(TRIM(Contacts!A7))
```
**Result:** `Omar Ali`

**Explanation:** PROPER and TRIM together.

</details>

## Exercise 7 · 🔴 Hard

**Task:** A table has columns Region, Q1, Q2, Q3, Q4. Which Power Query step makes it one row per region and quarter?

<details>
<summary>Show solution</summary>

**Explanation:** Select the Region column, then Transform, Unpivot Other Columns. The headings Q1 to Q4 become values in a column (Attribute) and the numbers go into a Value column.

</details>

## Exercise 8 · 🔴 Hard

**Task:** You receive 12 monthly CSV files in one folder every year. How would you combine them so that next year only needs a refresh?

<details>
<summary>Show solution</summary>

**Explanation:** Data, Get Data, From File, From Folder. Choose Combine and Transform. Power Query appends all files. Load the result and use Refresh when new files are added.

</details>

---
[⬅️ Back to the notes](README.md)

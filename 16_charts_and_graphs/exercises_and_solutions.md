# 🏋️ Exercises and Solutions · 16 Charts and Graphs: Every Type and When to Use It

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | Which chart type is best for a trend over 12 months? |
| 2 | 🟢 Easy | What is the North region's revenue in the chart data? |
| 3 | 🟢 Easy | Which shortcut inserts a chart on the sheet from selected data? |
| 4 | 🟡 Medium | Calculate the 3-month average for the first three months of revenue. |
| 5 | 🟡 Medium | What is the revenue growth from May to June? |
| 6 | 🟡 Medium | What share of total revenue comes from Hardware? |
| 7 | 🔴 Hard | Show the month name of the month with the lowest revenue. |
| 8 | 🔴 Hard | A manager asks for a chart showing why profit is lower than revenue. Which chart do you pick and how do you build it? |

## Exercise 1 · 🟢 Easy

**Task:** Which chart type is best for a trend over 12 months?

<details>
<summary>Show solution</summary>

**Explanation:** A line chart. Columns also work when you want to compare individual months.

</details>

## Exercise 2 · 🟢 Easy

**Task:** What is the North region's revenue in the chart data?

<details>
<summary>Show solution</summary>

```excel
=Charts!B4
```
**Result:** `7974`

**Explanation:** Read the cell the chart uses.

</details>

## Exercise 3 · 🟢 Easy

**Task:** Which shortcut inserts a chart on the sheet from selected data?

<details>
<summary>Show solution</summary>

**Explanation:** Alt + F1 (embedded chart). F11 creates a chart on a new sheet.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Calculate the 3-month average for the first three months of revenue.

<details>
<summary>Show solution</summary>

```excel
=AVERAGE(Finance!B2:B4)
```
**Result:** `95,169`

**Explanation:** AVERAGE of three cells.

</details>

## Exercise 5 · 🟡 Medium

**Task:** What is the revenue growth from May to June?

<details>
<summary>Show solution</summary>

```excel
=Finance!B7/Finance!B6-1
```
**Result:** `0.3%`

**Explanation:** June divided by May minus 1.

</details>

## Exercise 6 · 🟡 Medium

**Task:** What share of total revenue comes from Hardware?

<details>
<summary>Show solution</summary>

```excel
=Charts!E4/SUM(Charts!E4:E6)
```
**Result:** `46.2%`

**Explanation:** Part over whole.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Show the month name of the month with the lowest revenue.

<details>
<summary>Show solution</summary>

```excel
=TEXT(INDEX(Finance!A2:A13,MATCH(MIN(Finance!B2:B13),Finance!B2:B13,0)),"mmmm")
```
**Result:** `January`

**Explanation:** MIN, MATCH, INDEX, TEXT.

</details>

## Exercise 8 · 🔴 Hard

**Task:** A manager asks for a chart showing why profit is lower than revenue. Which chart do you pick and how do you build it?

<details>
<summary>Show solution</summary>

**Explanation:** A waterfall chart. List Revenue, then each cost as a negative number, then Profit as a total. Insert, Waterfall, and set the last bar as Total.

</details>

---
[⬅️ Back to the notes](README.md)

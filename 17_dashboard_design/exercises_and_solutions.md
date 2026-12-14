# 🏋️ Exercises and Solutions · 17 Dashboard Design

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | What is a KPI? Give one for a sales team. |
| 2 | 🟢 Easy | Show total revenue from the dashboard calculations. |
| 3 | 🟢 Easy | How many orders are behind the dashboard? |
| 4 | 🟡 Medium | If the target changes to 60,000 what is the attainment? (do not edit the input cell) |
| 5 | 🟡 Medium | What is the revenue of the West region as a share of total revenue? |
| 6 | 🟡 Medium | Which month number had the lowest revenue? |
| 7 | 🔴 Hard | Explain how you would add a slicer for Region to a dashboard built on pivot tables. |
| 8 | 🔴 Hard | List five design rules for a dashboard a CEO will read in 30 seconds. |

## Exercise 1 · 🟢 Easy

**Task:** What is a KPI? Give one for a sales team.

<details>
<summary>Show solution</summary>

**Explanation:** A key performance indicator measures progress to a goal. Example: monthly revenue against target.

</details>

## Exercise 2 · 🟢 Easy

**Task:** Show total revenue from the dashboard calculations.

<details>
<summary>Show solution</summary>

```excel
=Dashboard!B5
```
**Result:** `47,476.75`

**Explanation:** Point at the KPI cell.

</details>

## Exercise 3 · 🟢 Easy

**Task:** How many orders are behind the dashboard?

<details>
<summary>Show solution</summary>

```excel
=Dashboard!B6
```
**Result:** `40`

**Explanation:** Read the orders KPI.

</details>

## Exercise 4 · 🟡 Medium

**Task:** If the target changes to 60,000 what is the attainment? (do not edit the input cell)

<details>
<summary>Show solution</summary>

```excel
=Dashboard!B5/60000
```
**Result:** `79.1%`

**Explanation:** Divide the total revenue by the new target.

</details>

## Exercise 5 · 🟡 Medium

**Task:** What is the revenue of the West region as a share of total revenue?

<details>
<summary>Show solution</summary>

```excel
=Dashboard!B15/Dashboard!B5
```
**Result:** `32.8%`

**Explanation:** Region total divided by the grand total.

</details>

## Exercise 6 · 🟡 Medium

**Task:** Which month number had the lowest revenue?

<details>
<summary>Show solution</summary>

```excel
=MATCH(MIN(Dashboard!B19:B30),Dashboard!B19:B30,0)
```
**Result:** `3`

**Explanation:** MIN with MATCH on the monthly table.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Explain how you would add a slicer for Region to a dashboard built on pivot tables.

<details>
<summary>Show solution</summary>

**Explanation:** Click inside a pivot, PivotTable Analyze, Insert Slicer, tick Region. Right-click the slicer, Report Connections, and tick every pivot that should follow it.

</details>

## Exercise 8 · 🔴 Hard

**Task:** List five design rules for a dashboard a CEO will read in 30 seconds.

<details>
<summary>Show solution</summary>

**Explanation:** 1) Put the most important KPI top-left. 2) Show 3 to 6 KPIs only. 3) Compare each KPI to a target or last period. 4) Use one accent colour for exceptions. 5) Use simple charts with message titles and no decoration.

</details>

---
[⬅️ Back to the notes](README.md)

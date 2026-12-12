# 🏋️ Exercises and Solutions · 15 Pivot Tables, Slicers and Timelines

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | Which ribbon path creates a PivotTable on Windows and what is the keyboard shortcut? |
| 2 | 🟢 Easy | What is the East region's revenue for the Software category (Summary sheet)? |
| 3 | 🟢 Easy | What is the grand total in the Summary sheet? |
| 4 | 🟡 Medium | What percent of the grand total does the West region bring? |
| 5 | 🟡 Medium | How many orders are there for North Hardware? |
| 6 | 🟡 Medium | In the field list, where do you drag Region to see regions down the side of the pivot? |
| 7 | 🔴 Hard | What is the average revenue per order in the Services category? |
| 8 | 🔴 Hard | You edit one order's units in the Sales sheet but the pivot does not change. What do you do and why? |

## Exercise 1 · 🟢 Easy

**Task:** Which ribbon path creates a PivotTable on Windows and what is the keyboard shortcut?

<details>
<summary>Show solution</summary>

**Explanation:** Insert, PivotTable. The shortcut is Alt, N, V (press the keys one after another).

</details>

## Exercise 2 · 🟢 Easy

**Task:** What is the East region's revenue for the Software category (Summary sheet)?

<details>
<summary>Show solution</summary>

```excel
=Summary!C6
```
**Result:** `2,433.75`

**Explanation:** Read the intersecting cell.

</details>

## Exercise 3 · 🟢 Easy

**Task:** What is the grand total in the Summary sheet?

<details>
<summary>Show solution</summary>

```excel
=Summary!E8
```
**Result:** `47,476.75`

**Explanation:** The bottom-right cell.

</details>

## Exercise 4 · 🟡 Medium

**Task:** What percent of the grand total does the West region bring?

<details>
<summary>Show solution</summary>

```excel
=Summary!E7/Summary!E8
```
**Result:** `32.8%`

**Explanation:** Divide the West total by the grand total.

</details>

## Exercise 5 · 🟡 Medium

**Task:** How many orders are there for North Hardware?

<details>
<summary>Show solution</summary>

```excel
=COUNTIFS(Sales!$C$2:$C$41,"North",Sales!$F$2:$F$41,"Hardware")
```
**Result:** `2`

**Explanation:** COUNTIFS with the two rules.

</details>

## Exercise 6 · 🟡 Medium

**Task:** In the field list, where do you drag Region to see regions down the side of the pivot?

<details>
<summary>Show solution</summary>

**Explanation:** Into the Rows area. Columns put them across the top.

</details>

## Exercise 7 · 🔴 Hard

**Task:** What is the average revenue per order in the Services category?

<details>
<summary>Show solution</summary>

```excel
=AVERAGEIFS(Sales!$J$2:$J$41,Sales!$F$2:$F$41,"Services")
```
**Result:** `1,435.7143`

**Explanation:** AVERAGEIFS on category.

</details>

## Exercise 8 · 🔴 Hard

**Task:** You edit one order's units in the Sales sheet but the pivot does not change. What do you do and why?

<details>
<summary>Show solution</summary>

**Explanation:** Right-click the pivot and choose Refresh (Alt + F5). A pivot works from a saved copy of the data, called the pivot cache, so it updates only when refreshed.

</details>

---
[⬅️ Back to the notes](README.md)

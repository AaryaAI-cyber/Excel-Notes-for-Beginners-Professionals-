# 🏋️ Exercises and Solutions · 26 Macros and VBA

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | Which keyboard shortcut opens the VBA editor? |
| 2 | 🟢 Easy | Which file extension must you use to keep a macro? |
| 3 | 🟢 Easy | How many rows will the HighlightBigOrders macro colour? |
| 4 | 🟡 Medium | What is the last used row of the Sales sheet? |
| 5 | 🟡 Medium | Write one VBA line that finds the last used row in column A of the worksheet ws. |
| 6 | 🟡 Medium | What total should RegionSummary show for the South region? |
| 7 | 🔴 Hard | Change HighlightBigOrders so that it colours rows where Units are 10 or more and the region is West. Write the If line. |
| 8 | 🔴 Hard | How many rows would the West-and-10-units version colour? |

## Exercise 1 · 🟢 Easy

**Task:** Which keyboard shortcut opens the VBA editor?

<details>
<summary>Show solution</summary>

**Explanation:** Alt + F11 on Windows. Alt + F8 shows the list of macros.

</details>

## Exercise 2 · 🟢 Easy

**Task:** Which file extension must you use to keep a macro?

<details>
<summary>Show solution</summary>

**Explanation:** .xlsm (Excel Macro-Enabled Workbook).

</details>

## Exercise 3 · 🟢 Easy

**Task:** How many rows will the HighlightBigOrders macro colour?

<details>
<summary>Show solution</summary>

```excel
=COUNTIF(Sales!$G$2:$G$41,">=10")
```
**Result:** `18`

**Explanation:** Count the rows with Units 10 or more.

</details>

## Exercise 4 · 🟡 Medium

**Task:** What is the last used row of the Sales sheet?

<details>
<summary>Show solution</summary>

```excel
=COUNTA(Sales!A:A)
```
**Result:** `41`

**Explanation:** COUNTA of the first column.

</details>

## Exercise 5 · 🟡 Medium

**Task:** Write one VBA line that finds the last used row in column A of the worksheet ws.

<details>
<summary>Show solution</summary>

**Explanation:** lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

</details>

## Exercise 6 · 🟡 Medium

**Task:** What total should RegionSummary show for the South region?

<details>
<summary>Show solution</summary>

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"South")
```
**Result:** `9998`

**Explanation:** Use SUMIFS to check your macro.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Change HighlightBigOrders so that it colours rows where Units are 10 or more and the region is West. Write the If line.

<details>
<summary>Show solution</summary>

**Explanation:** If ws.Cells(r, "G").Value >= 10 And ws.Cells(r, "C").Value = "West" Then

</details>

## Exercise 8 · 🔴 Hard

**Task:** How many rows would the West-and-10-units version colour?

<details>
<summary>Show solution</summary>

```excel
=COUNTIFS(Sales!$C$2:$C$41,"West",Sales!$G$2:$G$41,">=10")
```
**Result:** `8`

**Explanation:** COUNTIFS with the two rules.

</details>

---
[⬅️ Back to the notes](README.md)

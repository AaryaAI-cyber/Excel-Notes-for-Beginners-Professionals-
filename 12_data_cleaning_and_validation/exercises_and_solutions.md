# 🏋️ Exercises and Solutions · 12 Data Cleaning and Data Validation

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | How many tests have no defect ID? |
| 2 | 🟢 Easy | Which Data tab tool removes repeated rows? |
| 3 | 🟢 Easy | Remove extra spaces and make the city in Contacts!F2 proper case. |
| 4 | 🟡 Medium | Convert the text amount in Contacts!E4 into a number. |
| 5 | 🟡 Medium | Convert the text date in Contacts!D4 into a real date. |
| 6 | 🟡 Medium | How many contacts live in London after cleaning the spaces? |
| 7 | 🔴 Hard | Set up a dropdown for the Region column that cannot be bypassed by typing. What settings do you use? |
| 8 | 🔴 Hard | Check the data quality rule "every failed test must have a defect ID". How many failed tests have no defect ID? |

## Exercise 1 · 🟢 Easy

**Task:** How many tests have no defect ID?

<details>
<summary>Show solution</summary>

```excel
=COUNTBLANK(Tests!H2:H31)
```
**Result:** `21`

**Explanation:** COUNTBLANK counts empty cells.

</details>

## Exercise 2 · 🟢 Easy

**Task:** Which Data tab tool removes repeated rows?

<details>
<summary>Show solution</summary>

**Explanation:** Data, Remove Duplicates. Select the whole table first and tick the columns that identify a row.

</details>

## Exercise 3 · 🟢 Easy

**Task:** Remove extra spaces and make the city in Contacts!F2 proper case.

<details>
<summary>Show solution</summary>

```excel
=PROPER(TRIM(Contacts!F2))
```
**Result:** `Austin`

**Explanation:** PROPER around TRIM.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Convert the text amount in Contacts!E4 into a number.

<details>
<summary>Show solution</summary>

```excel
=VALUE(SUBSTITUTE(SUBSTITUTE(Contacts!E4,"$",""),",",""))
```
**Result:** `2100`

**Explanation:** Remove $ and commas, then VALUE.

</details>

## Exercise 5 · 🟡 Medium

**Task:** Convert the text date in Contacts!D4 into a real date.

<details>
<summary>Show solution</summary>

```excel
=DATE(LEFT(Contacts!D4,4),MID(Contacts!D4,6,2),RIGHT(Contacts!D4,2))
```
**Result:** `2024-05-02`

**Explanation:** Build it with DATE from the text pieces.

</details>

## Exercise 6 · 🟡 Medium

**Task:** How many contacts live in London after cleaning the spaces?

<details>
<summary>Show solution</summary>

```excel
=SUMPRODUCT(--(TRIM(Contacts!F2:F13)="London"))
```
**Result:** `3`

**Explanation:** Trim inside SUMPRODUCT and compare.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Set up a dropdown for the Region column that cannot be bypassed by typing. What settings do you use?

<details>
<summary>Show solution</summary>

**Explanation:** Select the cells, Data, Data Validation, Allow: List, Source: North,South,East,West (or a range). Keep In-cell dropdown ticked and Error Alert on with the Stop style. Remember that pasting can still bypass it.

</details>

## Exercise 8 · 🔴 Hard

**Task:** Check the data quality rule "every failed test must have a defect ID". How many failed tests have no defect ID?

<details>
<summary>Show solution</summary>

```excel
=COUNTIFS(Tests!$E$2:$E$31,"Fail",Tests!$H$2:$H$31,"")
```
**Result:** `0`

**Explanation:** COUNTIFS with the empty-string criterion finds blank defect cells among failed tests.

</details>

---
[⬅️ Back to the notes](README.md)

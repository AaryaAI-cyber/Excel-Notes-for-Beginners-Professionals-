# 🏋️ Exercises and Solutions · 25 Excel for Software Engineers and Testers

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | How many tests have the status Blocked? |
| 2 | 🟢 Easy | How many tests are on the sheet? |
| 3 | 🟢 Easy | Name two file formats that Power Query can read from the Get Data menu. |
| 4 | 🟡 Medium | How many Search tests failed? |
| 5 | 🟡 Medium | What is the average duration of Cart tests? |
| 6 | 🟡 Medium | What share of tests are Blocked? |
| 7 | 🔴 Hard | How many Low priority tests passed? |
| 8 | 🔴 Hard | Your team exports bug lists every night as CSV. How do you build a dashboard that updates without re-doing the clean-up? |

## Exercise 1 · 🟢 Easy

**Task:** How many tests have the status Blocked?

<details>
<summary>Show solution</summary>

```excel
=COUNTIF(Tests!$E$2:$E$31,"Blocked")
```
**Result:** `5`

**Explanation:** COUNTIF on the status.

</details>

## Exercise 2 · 🟢 Easy

**Task:** How many tests are on the sheet?

<details>
<summary>Show solution</summary>

```excel
=COUNTA(Tests!$A$2:$A$31)
```
**Result:** `30`

**Explanation:** Count the test IDs.

</details>

## Exercise 3 · 🟢 Easy

**Task:** Name two file formats that Power Query can read from the Get Data menu.

<details>
<summary>Show solution</summary>

**Explanation:** For example Text/CSV and JSON. Also Excel workbook, XML, PDF, folder and web.

</details>

## Exercise 4 · 🟡 Medium

**Task:** How many Search tests failed?

<details>
<summary>Show solution</summary>

```excel
=COUNTIFS(Tests!$B$2:$B$31,"Search",Tests!$E$2:$E$31,"Fail")
```
**Result:** `3`

**Explanation:** COUNTIFS with module and status.

</details>

## Exercise 5 · 🟡 Medium

**Task:** What is the average duration of Cart tests?

<details>
<summary>Show solution</summary>

```excel
=AVERAGEIFS(Tests!$F$2:$F$31,Tests!$B$2:$B$31,"Cart")
```
**Result:** `17.0`

**Explanation:** AVERAGEIFS by module.

</details>

## Exercise 6 · 🟡 Medium

**Task:** What share of tests are Blocked?

<details>
<summary>Show solution</summary>

```excel
=COUNTIF(Tests!$E$2:$E$31,"Blocked")/COUNTA(Tests!$A$2:$A$31)
```
**Result:** `16.7%`

**Explanation:** Divide by all tests.

</details>

## Exercise 7 · 🔴 Hard

**Task:** How many Low priority tests passed?

<details>
<summary>Show solution</summary>

```excel
=COUNTIFS(Tests!$C$2:$C$31,"Low",Tests!$E$2:$E$31,"Pass")
```
**Result:** `3`

**Explanation:** Two rules in COUNTIFS.

</details>

## Exercise 8 · 🔴 Hard

**Task:** Your team exports bug lists every night as CSV. How do you build a dashboard that updates without re-doing the clean-up?

<details>
<summary>Show solution</summary>

**Explanation:** Put the CSV files in one folder, use Get Data, From Folder (or From Text/CSV) in Power Query to clean and append them, load to a Table, build pivots and charts on the Table and use Refresh All each morning.

</details>

---
[⬅️ Back to the notes](README.md)

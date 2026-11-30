# 🏋️ Exercises and Solutions · 07 Date and Time Functions

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | What year is the first order in? |
| 2 | 🟢 Easy | Show the weekday name of the first order. |
| 3 | 🟢 Easy | How many days passed between the first and the last order on the Sales sheet? |
| 4 | 🟡 Medium | Find the last day of the month of the tenth order (row 11). |
| 5 | 🟡 Medium | How many complete years of service does the second employee (row 3) have on 7 November 2026? |
| 6 | 🟡 Medium | How many working days are in December 2026 (1 to 31 December), ignoring holidays? |
| 7 | 🔴 Hard | An invoice is due 45 days after the first order. If that day is a weekend, move it to the next Monday. |
| 8 | 🔴 Hard | Show the quarter label of the first order in the style Q1-2025. |

## Exercise 1 · 🟢 Easy

**Task:** What year is the first order in?

<details>
<summary>Show solution</summary>

```excel
=YEAR(Sales!B2)
```
**Result:** `2025`

**Explanation:** Use YEAR on the order date.

</details>

## Exercise 2 · 🟢 Easy

**Task:** Show the weekday name of the first order.

<details>
<summary>Show solution</summary>

```excel
=TEXT(Sales!B2,"dddd")
```
**Result:** `Saturday`

**Explanation:** TEXT with dddd.

</details>

## Exercise 3 · 🟢 Easy

**Task:** How many days passed between the first and the last order on the Sales sheet?

<details>
<summary>Show solution</summary>

```excel
=Sales!B41-Sales!B2
```
**Result:** `349`

**Explanation:** Subtract the first date from the last.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Find the last day of the month of the tenth order (row 11).

<details>
<summary>Show solution</summary>

```excel
=EOMONTH(Sales!B11,0)
```
**Result:** `2025-04-30`

**Explanation:** EOMONTH with 0 months.

</details>

## Exercise 5 · 🟡 Medium

**Task:** How many complete years of service does the second employee (row 3) have on 7 November 2026?

<details>
<summary>Show solution</summary>

```excel
=DATEDIF(Employees!E3,DATE(2026,11,7),"Y")
```
**Result:** `8`

**Explanation:** DATEDIF with "Y".

</details>

## Exercise 6 · 🟡 Medium

**Task:** How many working days are in December 2026 (1 to 31 December), ignoring holidays?

<details>
<summary>Show solution</summary>

```excel
=NETWORKDAYS(DATE(2026,12,1),DATE(2026,12,31))
```
**Result:** `23`

**Explanation:** NETWORKDAYS counts Monday to Friday.

</details>

## Exercise 7 · 🔴 Hard

**Task:** An invoice is due 45 days after the first order. If that day is a weekend, move it to the next Monday.

<details>
<summary>Show solution</summary>

```excel
=WORKDAY(Sales!B2+45-1,1)
```
**Result:** `2025-02-18`

**Explanation:** WORKDAY(date-1,1) returns the date itself if it is a working day, otherwise the next working day.

</details>

## Exercise 8 · 🔴 Hard

**Task:** Show the quarter label of the first order in the style Q1-2025.

<details>
<summary>Show solution</summary>

```excel
="Q"&ROUNDUP(MONTH(Sales!B2)/3,0)&"-"&YEAR(Sales!B2)
```
**Result:** `Q1-2025`

**Explanation:** Join the quarter number and the year with &.

</details>

---
[⬅️ Back to the notes](README.md)

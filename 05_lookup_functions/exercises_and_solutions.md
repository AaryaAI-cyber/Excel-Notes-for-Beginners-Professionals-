# 🏋️ Exercises and Solutions · 05 Lookup Functions: VLOOKUP, HLOOKUP, XLOOKUP and INDEX-MATCH

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | Find the salary of employee E103 with VLOOKUP. |
| 2 | 🟢 Easy | Why do we type FALSE as the last argument of VLOOKUP? |
| 3 | 🟢 Easy | Return the department of employee E120 with INDEX and MATCH. |
| 4 | 🟡 Medium | Find the list price of Antivirus in the Prices sheet. |
| 5 | 🟡 Medium | Find the tax rate for an income of 12,000 using the Slabs sheet. |
| 6 | 🟡 Medium | Find the Q4 target of the West region with a two-way INDEX and MATCH. |
| 7 | 🔴 Hard | Look up employee E999 and show "Check ID" instead of an error. |
| 8 | 🔴 Hard | Find the rating of the employee named Marco Bianchi. The rating column is to the right but the name is not in the first column of a ready table. |
| 9 | 🔴 Hard | A colleague inserts a new column inside your VLOOKUP table and the results turn wrong. Explain why and give two fixes. |

## Exercise 1 · 🟢 Easy

**Task:** Find the salary of employee E103 with VLOOKUP.

<details>
<summary>Show solution</summary>

```excel
=VLOOKUP("E103",Employees!$A$2:$H$25,6,FALSE)
```
**Result:** `76,000`

**Explanation:** Search column A and return column 6 with an exact match.

</details>

## Exercise 2 · 🟢 Easy

**Task:** Why do we type FALSE as the last argument of VLOOKUP?

<details>
<summary>Show solution</summary>

**Explanation:** FALSE (or 0) asks for an exact match so Excel does not guess a close value.

</details>

## Exercise 3 · 🟢 Easy

**Task:** Return the department of employee E120 with INDEX and MATCH.

<details>
<summary>Show solution</summary>

```excel
=INDEX(Employees!$C$2:$C$25,MATCH("E120",Employees!$A$2:$A$25,0))
```
**Result:** `Engineering`

**Explanation:** MATCH finds the row of E120 and INDEX reads column C.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Find the list price of Antivirus in the Prices sheet.

<details>
<summary>Show solution</summary>

```excel
=VLOOKUP("Antivirus",Prices!$A$2:$C$7,3,FALSE)
```
**Result:** `55`

**Explanation:** Exact match on the product name and return column 3.

</details>

## Exercise 5 · 🟡 Medium

**Task:** Find the tax rate for an income of 12,000 using the Slabs sheet.

<details>
<summary>Show solution</summary>

```excel
=VLOOKUP(12000,Slabs!$A$2:$B$5,2,TRUE)
```
**Result:** `10.0%`

**Explanation:** Approximate match returns the row for the largest start value that is not above 12,000 (10,000).

</details>

## Exercise 6 · 🟡 Medium

**Task:** Find the Q4 target of the West region with a two-way INDEX and MATCH.

<details>
<summary>Show solution</summary>

```excel
=INDEX(Targets!$B$2:$E$5,MATCH("Q4",Targets!$A$2:$A$5,0),MATCH("West",Targets!$B$1:$E$1,0))
```
**Result:** `40,000`

**Explanation:** One MATCH finds the quarter row and the other finds the region column.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Look up employee E999 and show "Check ID" instead of an error.

<details>
<summary>Show solution</summary>

```excel
=IFERROR(VLOOKUP("E999",Employees!$A$2:$H$25,6,FALSE),"Check ID")
```
**Result:** `Check ID`

**Explanation:** Wrap the lookup in IFERROR (or IFNA).

</details>

## Exercise 8 · 🔴 Hard

**Task:** Find the rating of the employee named Marco Bianchi. The rating column is to the right but the name is not in the first column of a ready table.

<details>
<summary>Show solution</summary>

```excel
=INDEX(Employees!$G$2:$G$25,MATCH("Marco Bianchi",Employees!$B$2:$B$25,0))
```
**Result:** `4`

**Explanation:** INDEX and MATCH let you pick any two columns.

</details>

## Exercise 9 · 🔴 Hard

**Task:** A colleague inserts a new column inside your VLOOKUP table and the results turn wrong. Explain why and give two fixes.

<details>
<summary>Show solution</summary>

**Explanation:** The typed column number now points at a different column. Fix 1: use INDEX-MATCH. Fix 2: use XLOOKUP (or build the column number with MATCH).

</details>

---
[⬅️ Back to the notes](README.md)

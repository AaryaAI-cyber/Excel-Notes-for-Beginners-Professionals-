# 🏋️ Exercises and Solutions · 28 Collaboration, Sharing, Protection and Security

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | Which Review tab command stops people changing formulas? |
| 2 | 🟢 Easy | Is Sales!J2 a formula? |
| 3 | 🟢 Easy | How many formula cells are in the Revenue column? |
| 4 | 🟡 Medium | Show only the first letter of the employee ID in Employees!A3 followed by asterisks. |
| 5 | 🟡 Medium | Show a salary band (nearest 10,000 below) for Employees!F3 instead of the exact salary. |
| 6 | 🟡 Medium | Is the Protected!B5 discount input locked? |
| 7 | 🔴 Hard | Describe the steps to protect a model so that only the yellow input cells can be edited. |
| 8 | 🔴 Hard | A colleague asks to email the budget model to an outside consultant. What do you check first? |

## Exercise 1 · 🟢 Easy

**Task:** Which Review tab command stops people changing formulas?

<details>
<summary>Show solution</summary>

**Explanation:** Protect Sheet (after unlocking the input cells).

</details>

## Exercise 2 · 🟢 Easy

**Task:** Is Sales!J2 a formula?

<details>
<summary>Show solution</summary>

```excel
=ISFORMULA(Sales!J2)
```
**Result:** `TRUE`

**Explanation:** ISFORMULA returns TRUE or FALSE.

</details>

## Exercise 3 · 🟢 Easy

**Task:** How many formula cells are in the Revenue column?

<details>
<summary>Show solution</summary>

```excel
=SUMPRODUCT(--ISFORMULA(Sales!J2:J41))
```
**Result:** `40`

**Explanation:** Use SUMPRODUCT with ISFORMULA.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Show only the first letter of the employee ID in Employees!A3 followed by asterisks.

<details>
<summary>Show solution</summary>

```excel
=LEFT(Employees!A3,1)&REPT("*",LEN(Employees!A3)-1)
```
**Result:** `E***`

**Explanation:** LEFT, REPT and LEN together.

</details>

## Exercise 5 · 🟡 Medium

**Task:** Show a salary band (nearest 10,000 below) for Employees!F3 instead of the exact salary.

<details>
<summary>Show solution</summary>

```excel
=TEXT(ROUNDDOWN(Employees!F3,-4),"#,##0")&"+"
```
**Result:** `80,000+`

**Explanation:** ROUNDDOWN with -4 digits.

</details>

## Exercise 6 · 🟡 Medium

**Task:** Is the Protected!B5 discount input locked?

<details>
<summary>Show solution</summary>

```excel
=CELL("protect",Protected!B5)
```
**Result:** `0`

**Explanation:** CELL with "protect" returns 0 for unlocked.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Describe the steps to protect a model so that only the yellow input cells can be edited.

<details>
<summary>Show solution</summary>

**Explanation:** 1) Select the input cells, Ctrl + 1, Protection tab, untick Locked. 2) Review, Protect Sheet. 3) Choose the allowed actions and optionally set a password. 4) Test by trying to type in a formula cell.

</details>

## Exercise 8 · 🔴 Hard

**Task:** A colleague asks to email the budget model to an outside consultant. What do you check first?

<details>
<summary>Show solution</summary>

**Explanation:** Remove or mask personal data, check for hidden sheets, comments and links with Inspect Document, share a view-only link or a PDF rather than the full file, and confirm your organisation allows sharing the data.

</details>

---
[⬅️ Back to the notes](README.md)

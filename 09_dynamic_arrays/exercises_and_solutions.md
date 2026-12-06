# 🏋️ Exercises and Solutions · 09 Dynamic Arrays: FILTER, SORT, UNIQUE and SEQUENCE

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | How many orders are from the West region? Use FILTER and ROWS. |
| 2 | 🟢 Easy | In one sentence, what does "spill" mean? |
| 3 | 🟢 Easy | Add the numbers 1 to 5 with SEQUENCE. |
| 4 | 🟡 Medium | How many different product categories are on the Sales sheet? |
| 5 | 🟡 Medium | Total revenue of Software orders using FILTER. |
| 6 | 🟡 Medium | Show the name of the highest paid employee. |
| 7 | 🔴 Hard | Add the three biggest order revenues without helper cells. |
| 8 | 🔴 Hard | How many departments have more than 3 employees? |

## Exercise 1 · 🟢 Easy

**Task:** How many orders are from the West region? Use FILTER and ROWS.

<details>
<summary>Show solution</summary>

```excel
=ROWS(FILTER(Sales!$A$2:$J$41,Sales!$C$2:$C$41="West"))
```
**Result:** `14`

**Explanation:** FILTER keeps West rows, ROWS counts them.

</details>

## Exercise 2 · 🟢 Easy

**Task:** In one sentence, what does "spill" mean?

<details>
<summary>Show solution</summary>

**Explanation:** One formula writes its result into several neighbouring cells. The result resizes when the data changes.

</details>

## Exercise 3 · 🟢 Easy

**Task:** Add the numbers 1 to 5 with SEQUENCE.

<details>
<summary>Show solution</summary>

```excel
=SUM(SEQUENCE(5))
```
**Result:** `15`

**Explanation:** SEQUENCE(5) makes 1 to 5.

</details>

## Exercise 4 · 🟡 Medium

**Task:** How many different product categories are on the Sales sheet?

<details>
<summary>Show solution</summary>

```excel
=ROWS(UNIQUE(Sales!$F$2:$F$41))
```
**Result:** `3`

**Explanation:** UNIQUE then count.

</details>

## Exercise 5 · 🟡 Medium

**Task:** Total revenue of Software orders using FILTER.

<details>
<summary>Show solution</summary>

```excel
=SUM(FILTER(Sales!$J$2:$J$41,Sales!$F$2:$F$41="Software"))
```
**Result:** `15,482.25`

**Explanation:** Filter the revenue column where the category is Software and add it.

</details>

## Exercise 6 · 🟡 Medium

**Task:** Show the name of the highest paid employee.

<details>
<summary>Show solution</summary>

```excel
=INDEX(SORTBY(Employees!$B$2:$B$25,Employees!$F$2:$F$25,-1),1)
```
**Result:** `Ethan Young`

**Explanation:** SORTBY sorts the names by salary (descending) and INDEX takes the first.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Add the three biggest order revenues without helper cells.

<details>
<summary>Show solution</summary>

```excel
=SUM(INDEX(SORT(Sales!$J$2:$J$41,1,-1),SEQUENCE(3)))
```
**Result:** `8028`

**Explanation:** Sort descending, pick positions 1 to 3 with SEQUENCE and add.

</details>

## Exercise 8 · 🔴 Hard

**Task:** How many departments have more than 3 employees?

<details>
<summary>Show solution</summary>

```excel
=SUMPRODUCT(--(COUNTIF(Employees!$C$2:$C$25,UNIQUE(Employees!$C$2:$C$25))>3))
```
**Result:** `6`

**Explanation:** UNIQUE gives each department once. COUNTIF counts the employees of each, and SUMPRODUCT counts the departments above 3.

</details>

---
[⬅️ Back to the notes](README.md)

# 🏋️ Exercises and Solutions · 10 LET, LAMBDA and Array Shaping: TEXTSPLIT, VSTACK, TAKE and GROUPBY

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | In one sentence, why use LET? |
| 2 | 🟢 Easy | Multiply 5 by 7 with LET using the names x and y. |
| 3 | 🟢 Easy | Add 3 and 4 with an inline LAMBDA. |
| 4 | 🟡 Medium | What share of total revenue does the biggest order bring? Use LET. |
| 5 | 🟡 Medium | Add the units of the first three orders using TAKE. |
| 6 | 🟡 Medium | Show the first names of the first three employees separated by commas. |
| 7 | 🔴 Hard | Create the gross price with 18 percent tax for a net price of 100 using LAMBDA. How would you save it for reuse? |
| 8 | 🔴 Hard | Show the total revenue using SCAN and INDEX. |

## Exercise 1 · 🟢 Easy

**Task:** In one sentence, why use LET?

<details>
<summary>Show solution</summary>

**Explanation:** To give names to values or calculations inside a formula so it is shorter, easier to read and faster.

</details>

## Exercise 2 · 🟢 Easy

**Task:** Multiply 5 by 7 with LET using the names x and y.

<details>
<summary>Show solution</summary>

```excel
=LET(x,5,y,7,x*y)
```
**Result:** `35`

**Explanation:** Give x and y values, then finish with the calculation x*y.

</details>

## Exercise 3 · 🟢 Easy

**Task:** Add 3 and 4 with an inline LAMBDA.

<details>
<summary>Show solution</summary>

```excel
=LAMBDA(a,b,a+b)(3,4)
```
**Result:** `7`

**Explanation:** Write the LAMBDA and call it with (3,4).

</details>

## Exercise 4 · 🟡 Medium

**Task:** What share of total revenue does the biggest order bring? Use LET.

<details>
<summary>Show solution</summary>

```excel
=LET(total,SUM(Sales!$J$2:$J$41),top,MAX(Sales!$J$2:$J$41),top/total)
```
**Result:** `6.1%`

**Explanation:** Name the total and the top order, then divide.

</details>

## Exercise 5 · 🟡 Medium

**Task:** Add the units of the first three orders using TAKE.

<details>
<summary>Show solution</summary>

```excel
=SUM(TAKE(Sales!$G$2:$G$41,3))
```
**Result:** `13`

**Explanation:** TAKE with 3 returns the first three rows.

</details>

## Exercise 6 · 🟡 Medium

**Task:** Show the first names of the first three employees separated by commas.

<details>
<summary>Show solution</summary>

```excel
=TEXTJOIN(", ",TRUE,TEXTBEFORE(Employees!B2:B4," "))
```
**Result:** `Priya, Rahul, Sara`

**Explanation:** TEXTBEFORE works on a whole range and TEXTJOIN joins the results.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Create the gross price with 18 percent tax for a net price of 100 using LAMBDA. How would you save it for reuse?

<details>
<summary>Show solution</summary>

```excel
=LAMBDA(net,rate,net*(1+rate))(100,0.18)
```
**Result:** `118`

**Explanation:** Call the LAMBDA inline. To save it, name it GROSS in the Name Manager and refer to that name.

</details>

## Exercise 8 · 🔴 Hard

**Task:** Show the total revenue using SCAN and INDEX.

<details>
<summary>Show solution</summary>

```excel
=INDEX(SCAN(0,Sales!$J$2:$J$41,LAMBDA(a,v,a+v)),ROWS(Sales!$J$2:$J$41))
```
**Result:** `47,476.75`

**Explanation:** SCAN builds the running totals and INDEX picks the last one.

</details>

---
[⬅️ Back to the notes](README.md)

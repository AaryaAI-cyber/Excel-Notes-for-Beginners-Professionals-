# 🏋️ Exercises and Solutions · 27 Python in Excel and Office Scripts

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | Which function stores Python code in a cell? |
| 2 | 🟢 Easy | In pandas, what is a DataFrame? |
| 3 | 🟢 Easy | What Excel formula gives the same result as df["Units"].sum()? |
| 4 | 🟡 Medium | Which formula matches df[df["Region"]=="North"]["Revenue"].mean()? |
| 5 | 🟡 Medium | Which formula matches df["Region"].nunique()? |
| 6 | 🟡 Medium | Write the pandas line that gives the total revenue per category. |
| 7 | 🔴 Hard | Which formula matches (df["Units"] * df["UnitPrice"]).sum()? |
| 8 | 🔴 Hard | In the Office Script, why does the loop start at r = 1 and why is the Revenue column index 9? |

## Exercise 1 · 🟢 Easy

**Task:** Which function stores Python code in a cell?

<details>
<summary>Show solution</summary>

**Explanation:** The PY function, for example =PY(code).

</details>

## Exercise 2 · 🟢 Easy

**Task:** In pandas, what is a DataFrame?

<details>
<summary>Show solution</summary>

**Explanation:** A table of rows and named columns, like an Excel range with headers.

</details>

## Exercise 3 · 🟢 Easy

**Task:** What Excel formula gives the same result as df["Units"].sum()?

<details>
<summary>Show solution</summary>

```excel
=SUM(Sales!$G$2:$G$41)
```
**Result:** `339`

**Explanation:** SUM of the Units column.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Which formula matches df[df["Region"]=="North"]["Revenue"].mean()?

<details>
<summary>Show solution</summary>

```excel
=AVERAGEIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"North")
```
**Result:** `996.75`

**Explanation:** AVERAGEIFS with the region.

</details>

## Exercise 5 · 🟡 Medium

**Task:** Which formula matches df["Region"].nunique()?

<details>
<summary>Show solution</summary>

```excel
=SUMPRODUCT(1/COUNTIF(Sales!$C$2:$C$41,Sales!$C$2:$C$41))
```
**Result:** `4`

**Explanation:** Count distinct values with SUMPRODUCT and COUNTIF.

</details>

## Exercise 6 · 🟡 Medium

**Task:** Write the pandas line that gives the total revenue per category.

<details>
<summary>Show solution</summary>

**Explanation:** df.groupby("Category")["Revenue"].sum()

</details>

## Exercise 7 · 🔴 Hard

**Task:** Which formula matches (df["Units"] * df["UnitPrice"]).sum()?

<details>
<summary>Show solution</summary>

```excel
=SUMPRODUCT(Sales!$G$2:$G$41,Sales!$H$2:$H$41)
```
**Result:** `49,565`

**Explanation:** SUMPRODUCT of the two columns.

</details>

## Exercise 8 · 🔴 Hard

**Task:** In the Office Script, why does the loop start at r = 1 and why is the Revenue column index 9?

<details>
<summary>Show solution</summary>

**Explanation:** Row 0 of the values array is the header row. Column index counts from 0, so column J (the tenth column) is index 9.

</details>

---
[⬅️ Back to the notes](README.md)

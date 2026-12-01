# 🏋️ Exercises and Solutions · 08 Math and Statistical Functions: SUMIFS, COUNTIFS, AVERAGEIFS and SUMPRODUCT

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | How many units of Laptop were sold? |
| 2 | 🟢 Easy | How many orders are from the South region? |
| 3 | 🟢 Easy | What is the median salary of the employees? |
| 4 | 🟡 Medium | Average revenue of orders with 10 or more units. |
| 5 | 🟡 Medium | What is the third largest order revenue? |
| 6 | 🟡 Medium | Revenue from the Services category in the second half of 2025 (1 July to 31 December). |
| 7 | 🔴 Hard | How much money was given away in discounts in total (units times unit price times discount)? |
| 8 | 🔴 Hard | Count the orders from East or West using one formula (OR logic). |

## Exercise 1 · 🟢 Easy

**Task:** How many units of Laptop were sold?

<details>
<summary>Show solution</summary>

```excel
=SUMIF(Sales!$E$2:$E$41,"Laptop",Sales!$G$2:$G$41)
```
**Result:** `12`

**Explanation:** SUMIF with the product as the rule.

</details>

## Exercise 2 · 🟢 Easy

**Task:** How many orders are from the South region?

<details>
<summary>Show solution</summary>

```excel
=COUNTIF(Sales!$C$2:$C$41,"South")
```
**Result:** `7`

**Explanation:** COUNTIF on the region column.

</details>

## Exercise 3 · 🟢 Easy

**Task:** What is the median salary of the employees?

<details>
<summary>Show solution</summary>

```excel
=MEDIAN(Employees!$F$2:$F$25)
```
**Result:** `68,000`

**Explanation:** MEDIAN returns the middle value.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Average revenue of orders with 10 or more units.

<details>
<summary>Show solution</summary>

```excel
=AVERAGEIFS(Sales!$J$2:$J$41,Sales!$G$2:$G$41,">=10")
```
**Result:** `1,513.8333`

**Explanation:** AVERAGEIFS with a number rule.

</details>

## Exercise 5 · 🟡 Medium

**Task:** What is the third largest order revenue?

<details>
<summary>Show solution</summary>

```excel
=LARGE(Sales!$J$2:$J$41,3)
```
**Result:** `2508`

**Explanation:** LARGE with k equal to 3.

</details>

## Exercise 6 · 🟡 Medium

**Task:** Revenue from the Services category in the second half of 2025 (1 July to 31 December).

<details>
<summary>Show solution</summary>

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$F$2:$F$41,"Services",Sales!$B$2:$B$41,">="&DATE(2025,7,1),Sales!$B$2:$B$41,"<="&DATE(2025,12,31))
```
**Result:** `4425`

**Explanation:** Two date rules and one category rule.

</details>

## Exercise 7 · 🔴 Hard

**Task:** How much money was given away in discounts in total (units times unit price times discount)?

<details>
<summary>Show solution</summary>

```excel
=SUMPRODUCT(Sales!$G$2:$G$41,Sales!$H$2:$H$41,Sales!$I$2:$I$41)
```
**Result:** `2,088.25`

**Explanation:** SUMPRODUCT with three lists.

</details>

## Exercise 8 · 🔴 Hard

**Task:** Count the orders from East or West using one formula (OR logic).

<details>
<summary>Show solution</summary>

```excel
=SUMPRODUCT(COUNTIF(Sales!$C$2:$C$41,{"East","West"}))
```
**Result:** `25`

**Explanation:** COUNTIF with an array constant returns two counts. SUMPRODUCT adds them.

</details>

---
[⬅️ Back to the notes](README.md)

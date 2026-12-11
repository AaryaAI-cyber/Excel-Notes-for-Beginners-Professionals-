# 🏋️ Exercises and Solutions · 14 Conditional Formatting

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | Which menu do you use to add a colour scale? |
| 2 | 🟢 Easy | Write the test (TRUE or FALSE) that says the first order is from the West. |
| 3 | 🟢 Easy | How many orders are from the West (the number of cells a West rule would colour)? |
| 4 | 🟡 Medium | Write a rule test for "units are 10 or more AND discount is above zero" for the first row. |
| 5 | 🟡 Medium | Test whether the first order's revenue is above the median revenue. |
| 6 | 🟡 Medium | How many orders have revenue above the average? |
| 7 | 🔴 Hard | Highlight whole rows A2:J41 where Units are 10 or more. What formula do you type in the rule? |
| 8 | 🔴 Hard | Flag orders older than 30 days from today in column B and keep the flag fresh every day. Which rule formula would you use? |

## Exercise 1 · 🟢 Easy

**Task:** Which menu do you use to add a colour scale?

<details>
<summary>Show solution</summary>

**Explanation:** Home, Conditional Formatting, Color Scales.

</details>

## Exercise 2 · 🟢 Easy

**Task:** Write the test (TRUE or FALSE) that says the first order is from the West.

<details>
<summary>Show solution</summary>

```excel
=Sales!C2="West"
```
**Result:** `TRUE`

**Explanation:** Compare the Region cell to "West".

</details>

## Exercise 3 · 🟢 Easy

**Task:** How many orders are from the West (the number of cells a West rule would colour)?

<details>
<summary>Show solution</summary>

```excel
=COUNTIF(Sales!$C$2:$C$41,"West")
```
**Result:** `14`

**Explanation:** COUNTIF with the region.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Write a rule test for "units are 10 or more AND discount is above zero" for the first row.

<details>
<summary>Show solution</summary>

```excel
=AND(Sales!G2>=10,Sales!I2>0)
```
**Result:** `FALSE`

**Explanation:** Combine two tests with AND.

</details>

## Exercise 5 · 🟡 Medium

**Task:** Test whether the first order's revenue is above the median revenue.

<details>
<summary>Show solution</summary>

```excel
=Sales!J2>MEDIAN(Sales!$J$2:$J$41)
```
**Result:** `FALSE`

**Explanation:** Compare with MEDIAN.

</details>

## Exercise 6 · 🟡 Medium

**Task:** How many orders have revenue above the average?

<details>
<summary>Show solution</summary>

```excel
=SUMPRODUCT(--(Sales!$J$2:$J$41>AVERAGE(Sales!$J$2:$J$41)))
```
**Result:** `20`

**Explanation:** SUMPRODUCT of the test.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Highlight whole rows A2:J41 where Units are 10 or more. What formula do you type in the rule?

<details>
<summary>Show solution</summary>

**Explanation:** Select A2:J41, New Rule, Use a formula. Type =$G2>=10. The $ locks column G so each row is tested on its own Units.

</details>

## Exercise 8 · 🔴 Hard

**Task:** Flag orders older than 30 days from today in column B and keep the flag fresh every day. Which rule formula would you use?

<details>
<summary>Show solution</summary>

**Explanation:** =TODAY()-$B2>30 applied to the range, because TODAY() recalculates each day.

</details>

---
[⬅️ Back to the notes](README.md)

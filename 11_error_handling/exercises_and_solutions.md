# 🏋️ Exercises and Solutions · 11 Error Handling: IFERROR and Every Error Type

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | Which error appears when you divide by zero? |
| 2 | 🟢 Easy | Show "n/a" instead of an error for 10 divided by 0. |
| 3 | 🟢 Easy | What does #NAME? usually mean? |
| 4 | 🟡 Medium | Show revenue per unit for the first order, and 0 if anything goes wrong. |
| 5 | 🟡 Medium | Look up the price of the product ZZZ in Prices. If it is missing show "Unknown product". |
| 6 | 🟡 Medium | Add the values in Errors!A2:A5 while ignoring the error. |
| 7 | 🔴 Hard | Why is wrapping a whole report in IFERROR(…,0) a bad idea? |
| 8 | 🔴 Hard | Errors!C2 holds revenue and Errors!D2 is blank. Divide C2 by D2 but show an empty result when D2 is blank. |

## Exercise 1 · 🟢 Easy

**Task:** Which error appears when you divide by zero?

<details>
<summary>Show solution</summary>

**Explanation:** #DIV/0!. It also appears when you divide by an empty cell.

</details>

## Exercise 2 · 🟢 Easy

**Task:** Show "n/a" instead of an error for 10 divided by 0.

<details>
<summary>Show solution</summary>

```excel
=IFERROR(10/0,"n/a")
```
**Result:** `n/a`

**Explanation:** IFERROR returns the text when the first part is an error.

</details>

## Exercise 3 · 🟢 Easy

**Task:** What does #NAME? usually mean?

<details>
<summary>Show solution</summary>

**Explanation:** Excel does not recognise a name: a typo in a function name, text without quotes or a missing named range.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Show revenue per unit for the first order, and 0 if anything goes wrong.

<details>
<summary>Show solution</summary>

```excel
=IFERROR(Sales!J2/Sales!G2,0)
```
**Result:** `42.75`

**Explanation:** IFERROR around the division.

</details>

## Exercise 5 · 🟡 Medium

**Task:** Look up the price of the product ZZZ in Prices. If it is missing show "Unknown product".

<details>
<summary>Show solution</summary>

```excel
=IFNA(VLOOKUP("ZZZ",Prices!$A$2:$C$7,3,FALSE),"Unknown product")
```
**Result:** `Unknown product`

**Explanation:** IFNA shows the message for #N/A only.

</details>

## Exercise 6 · 🟡 Medium

**Task:** Add the values in Errors!A2:A5 while ignoring the error.

<details>
<summary>Show solution</summary>

```excel
=AGGREGATE(9,6,Errors!A2:A5)
```
**Result:** `70`

**Explanation:** AGGREGATE with function 9 and option 6.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Why is wrapping a whole report in IFERROR(…,0) a bad idea?

<details>
<summary>Show solution</summary>

**Explanation:** It hides real problems such as deleted references or missing IDs, and turns them into zeros that look like genuine data. Fix causes first and trap only expected errors.

</details>

## Exercise 8 · 🔴 Hard

**Task:** Errors!C2 holds revenue and Errors!D2 is blank. Divide C2 by D2 but show an empty result when D2 is blank.

<details>
<summary>Show solution</summary>

```excel
=IF(Errors!D2="","",Errors!C2/Errors!D2)
```
**Result:** `(blank)`

**Explanation:** Test the denominator first instead of trapping the error.

</details>

---
[⬅️ Back to the notes](README.md)

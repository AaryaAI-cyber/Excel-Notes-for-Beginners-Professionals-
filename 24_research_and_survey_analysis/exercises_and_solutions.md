# 🏋️ Exercises and Solutions · 24 Research and Survey Analysis

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | How many respondents are in the survey? |
| 2 | 🟢 Easy | What is the average answer to Q2 (value for money)? |
| 3 | 🟢 Easy | What does NPS stand for and what range can it take? |
| 4 | 🟡 Medium | What share of respondents rated Q3 (support) as 4 or 5? |
| 5 | 🟡 Medium | How many engineers are in the 36 to 45 age group? |
| 6 | 🟡 Medium | What is the average Recommend score of managers? |
| 7 | 🔴 Hard | How many respondents are detractors (Recommend 0 to 6)? |
| 8 | 🔴 Hard | A report says "90 percent satisfaction" from 10 respondents. What would you ask before trusting it? |

## Exercise 1 · 🟢 Easy

**Task:** How many respondents are in the survey?

<details>
<summary>Show solution</summary>

```excel
=COUNTA(Survey!$A$2:$A$31)
```
**Result:** `30`

**Explanation:** Count the IDs.

</details>

## Exercise 2 · 🟢 Easy

**Task:** What is the average answer to Q2 (value for money)?

<details>
<summary>Show solution</summary>

```excel
=AVERAGE(Survey!$E$2:$E$31)
```
**Result:** `3.7333`

**Explanation:** AVERAGE of column E.

</details>

## Exercise 3 · 🟢 Easy

**Task:** What does NPS stand for and what range can it take?

<details>
<summary>Show solution</summary>

**Explanation:** Net Promoter Score. It ranges from -100 to +100.

</details>

## Exercise 4 · 🟡 Medium

**Task:** What share of respondents rated Q3 (support) as 4 or 5?

<details>
<summary>Show solution</summary>

```excel
=COUNTIF(Survey!$F$2:$F$31,">=4")/COUNT(Survey!$F$2:$F$31)
```
**Result:** `60.0%`

**Explanation:** COUNTIF divided by COUNT.

</details>

## Exercise 5 · 🟡 Medium

**Task:** How many engineers are in the 36 to 45 age group?

<details>
<summary>Show solution</summary>

```excel
=COUNTIFS(Survey!$C$2:$C$31,"Engineer",Survey!$B$2:$B$31,"36-45")
```
**Result:** `5`

**Explanation:** COUNTIFS on role and age group.

</details>

## Exercise 6 · 🟡 Medium

**Task:** What is the average Recommend score of managers?

<details>
<summary>Show solution</summary>

```excel
=AVERAGEIFS(Survey!$H$2:$H$31,Survey!$C$2:$C$31,"Manager")
```
**Result:** `8.3333`

**Explanation:** AVERAGEIFS with the role.

</details>

## Exercise 7 · 🔴 Hard

**Task:** How many respondents are detractors (Recommend 0 to 6)?

<details>
<summary>Show solution</summary>

```excel
=COUNTIF(Survey!$H$2:$H$31,"<=6")
```
**Result:** `11`

**Explanation:** COUNTIF with a less-than-or-equal rule.

</details>

## Exercise 8 · 🔴 Hard

**Task:** A report says "90 percent satisfaction" from 10 respondents. What would you ask before trusting it?

<details>
<summary>Show solution</summary>

**Explanation:** How were respondents chosen, what is the response rate, what exactly was asked, and what is the margin of error. With 10 people the margin of error at 90 percent is around 19 percentage points, so the true value could be much lower.

</details>

---
[⬅️ Back to the notes](README.md)

# 🏋️ Exercises and Solutions · 21 Statistics in Excel: Descriptive Statistics, Correlation, Regression, t-Test, ANOVA and Forecasting

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | What is the median of study hours? |
| 2 | 🟢 Easy | In one sentence, when is the median better than the mean? |
| 3 | 🟢 Easy | What is the sample standard deviation of attendance? |
| 4 | 🟡 Medium | Predict the score for a student who studies 5 hours. |
| 5 | 🟡 Medium | What does the slope tell you in this data? |
| 6 | 🟡 Medium | Is Method A different from Method C? Give the t-test p-value. |
| 7 | 🔴 Hard | How many scores are more than 2 standard deviations away from the mean? |
| 8 | 🔴 Hard | Run ANOVA on the Groups sheet and explain the result. |

## Exercise 1 · 🟢 Easy

**Task:** What is the median of study hours?

<details>
<summary>Show solution</summary>

```excel
=MEDIAN(Scores!$B$2:$B$21)
```
**Result:** `6`

**Explanation:** MEDIAN of column B.

</details>

## Exercise 2 · 🟢 Easy

**Task:** In one sentence, when is the median better than the mean?

<details>
<summary>Show solution</summary>

**Explanation:** When the data has outliers or is skewed, because the median is not pulled by extreme values.

</details>

## Exercise 3 · 🟢 Easy

**Task:** What is the sample standard deviation of attendance?

<details>
<summary>Show solution</summary>

```excel
=STDEV.S(Scores!$D$2:$D$21)
```
**Result:** `12.9558`

**Explanation:** STDEV.S on column D.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Predict the score for a student who studies 5 hours.

<details>
<summary>Show solution</summary>

```excel
=FORECAST.LINEAR(5,Scores!$C$2:$C$21,Scores!$B$2:$B$21)
```
**Result:** `66.9441`

**Explanation:** FORECAST.LINEAR with y values first.

</details>

## Exercise 5 · 🟡 Medium

**Task:** What does the slope tell you in this data?

<details>
<summary>Show solution</summary>

```excel
=SLOPE(Scores!$C$2:$C$21,Scores!$B$2:$B$21)
```
**Result:** `5.1059`

**Explanation:** It is the average increase in score for one extra study hour. Read it with the formula.

</details>

## Exercise 6 · 🟡 Medium

**Task:** Is Method A different from Method C? Give the t-test p-value.

<details>
<summary>Show solution</summary>

```excel
=T.TEST(Groups!A2:A8,Groups!C2:C7,2,2)
```
**Result:** `0.4624`

**Explanation:** Compare the two groups with a two-sided, equal variance test.

</details>

## Exercise 7 · 🔴 Hard

**Task:** How many scores are more than 2 standard deviations away from the mean?

<details>
<summary>Show solution</summary>

```excel
=SUMPRODUCT(--(ABS(Scores!$C$2:$C$21-AVERAGE(Scores!$C$2:$C$21))>2*STDEV.S(Scores!$C$2:$C$21)))
```
**Result:** `0`

**Explanation:** ABS of the gap, compared to twice the standard deviation, then count.

</details>

## Exercise 8 · 🔴 Hard

**Task:** Run ANOVA on the Groups sheet and explain the result.

<details>
<summary>Show solution</summary>

**Explanation:** Data, Data Analysis, Anova: Single Factor with input range Groups!A1:C8, grouped by columns, labels in the first row. The P-value is about 0.77, which is above 0.05, so there is no evidence that the teaching methods have different average scores.

</details>

---
[⬅️ Back to the notes](README.md)

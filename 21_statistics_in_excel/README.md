# 21 · Statistics in Excel: Descriptive Statistics, Correlation, Regression, t-Test, ANOVA and Forecasting

> Describe data, find relationships, predict values and test differences with Excel's statistics functions and the Analysis ToolPak.

| | |
|---|---|
| **Level** | 🔴 Advanced |
| **Best for** | Analysts · Researchers · Students · Finance · Data Scientists |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 90–120 minutes |
| **Prerequisite** | Module 20 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of statistical tasks: describe data, relate two measures, predict, compare two groups with a t-test, compare three or more with ANOVA.](images/21_stats_flow.png)

## 🎯 Objective & Business Use Case

Statistics turns a pile of numbers into evidence. Is the new training method really better? Do study hours predict the exam score? How much will sales be next month? Finance, research, HR and operations all use these tools. Knowing what a p-value or R-squared means keeps you from believing a result that is just noise.

**By the end of this module you will be able to:**

- Describe the data first
- Switch on the Analysis ToolPak
- Correlation and regression
- Compare two groups with a t-test
- Compare three or more groups with ANOVA
- Forecast and be careful

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Mean and median**: the average (sum divided by count) and the middle value. The median is less affected by extreme values.
> - **Standard deviation**: a number that shows how spread out the values are around the mean.
> - **Correlation**: how strongly two measures move together, from -1 to 1. It does not prove that one causes the other.
> - **Regression**: finding the straight line that best predicts one measure from another.
> - **R-squared**: the share of the variation the line explains (0 to 1).
> - **p-value**: the chance of seeing a result at least this strong if nothing really differs. Below 0.05 is the usual rule of thumb for "significant".
> - **Sample and population**: a sample is part of the group; the population is everyone. STDEV.S is for samples and STDEV.P for populations.

## 🪜 Step-by-Step Practical Walkthrough

![Scores sheet with study hours, scores and teaching method.](images/21_scores_grid.png)

_Fictional exam data used for regression, t-tests and ANOVA._

### Step 1. Describe the data first

Use `AVERAGE`, `MEDIAN`, `MODE.SNGL`, `MIN`, `MAX`, `STDEV.S`, `QUARTILE.INC` and `PERCENTILE.INC`. If the mean and median are far apart, the data is skewed or has outliers. For a quick summary, use Data, Data Analysis, Descriptive Statistics (ToolPak).

### Step 2. Switch on the Analysis ToolPak

File, Options, Add-ins, Manage Excel Add-ins, Go, tick Analysis ToolPak, OK. On a Mac use Tools, Excel Add-ins. A Data Analysis button then appears on the Data tab. It offers Descriptive Statistics, Histogram, Regression, t-Test, ANOVA, Correlation and more.

![Groups sheet with the scores arranged in three columns for the t-test and ANOVA.](images/21_groups_grid.png)

### Step 3. Correlation and regression

`CORREL(x, y)` gives the correlation. `SLOPE`, `INTERCEPT` and `RSQ` describe the best-fit line: score = slope x hours + intercept. `FORECAST.LINEAR(x, known_y, known_x)` predicts a value. In this data each extra study hour adds about five points, and hours explain about 90 percent of the variation. Always check the scatter chart first: a straight-line model only fits straight-line data.

### Step 4. Compare two groups with a t-test

`=T.TEST(range1, range2, tails, type)`. Use tails 2 (two-sided) and type 2 (two samples, equal variance) or 3 (unequal variance). It returns a p-value. Here the p-value for Method A against Method B is about 0.69, far above 0.05, so the difference in the sample means could easily be chance.

### Step 5. Compare three or more groups with ANOVA

Data, Data Analysis, Anova: Single Factor. Input range Groups!A1:C8, Grouped by Columns, tick Labels in first row. Read the F and P-value. For these three methods the P-value is about 0.77, so there is no evidence that the methods differ. A small p-value would tell you that at least one group differs, not which one.

### Step 6. Forecast and be careful

`FORECAST.LINEAR` fits a straight line. `FORECAST.ETS` and Data, Forecast Sheet handle seasonal time series. Small samples, outliers and a confusion between correlation and cause are the common traps. Report the sample size and the assumptions with every result.

![Scatter chart of study hours against score with a straight trendline and its equation and R-squared.](images/21_scatter_regression.png)

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Mean score

**Scenario:** The average exam score of the 20 students.

```excel
=AVERAGE(Scores!$C$2:$C$21)
```
**Result:** `72.05`  
**What happened:** AVERAGE adds the scores and divides by 20.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Median score

**Scenario:** The middle score.

```excel
=MEDIAN(Scores!$C$2:$C$21)
```
**Result:** `74.5`  
**What happened:** Half of the students score below it.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Sample standard deviation

**Scenario:** How spread out are the scores?

```excel
=STDEV.S(Scores!$C$2:$C$21)
```
**Result:** `16.0869`  
**What happened:** STDEV.S divides by n minus 1 because the 20 students are a sample.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. First quartile

**Scenario:** The score that 25 percent of students are below.

```excel
=QUARTILE.INC(Scores!$C$2:$C$21,1)
```
**Result:** `61.75`  
**What happened:** Quartile 1 is the 25th percentile.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. 90th percentile

**Scenario:** The score that 90 percent of students are below.

```excel
=PERCENTILE.INC(Scores!$C$2:$C$21,0.9)
```
**Result:** `88.3`  
**What happened:** PERCENTILE.INC takes a fraction between 0 and 1.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Correlation

**Scenario:** How strongly are study hours and score related?

```excel
=CORREL(Scores!$B$2:$B$21,Scores!$C$2:$C$21)
```
**Result:** `0.9494`  
**What happened:** Close to 1 means the two rise together almost in a straight line.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Slope

**Scenario:** How many points does one more study hour add?

```excel
=SLOPE(Scores!$C$2:$C$21,Scores!$B$2:$B$21)
```
**Result:** `5.1059`  
**What happened:** The y values (scores) come first, then the x values (hours).  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Intercept

**Scenario:** The predicted score at zero hours.

```excel
=INTERCEPT(Scores!$C$2:$C$21,Scores!$B$2:$B$21)
```
**Result:** `41.4147`  
**What happened:** The point where the line meets the vertical axis.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. R-squared

**Scenario:** How much of the variation do the hours explain?

```excel
=RSQ(Scores!$C$2:$C$21,Scores!$B$2:$B$21)
```
**Result:** `0.9014`  
**What happened:** A value of 0.9 means 90 percent.  
_Find it in sheet `Demo`, cell `D12`._

### Example 10. Forecast

**Scenario:** The predicted score for 8 study hours.

```excel
=FORECAST.LINEAR(8,Scores!$C$2:$C$21,Scores!$B$2:$B$21)
```
**Result:** `82.2618`  
**What happened:** It uses the slope and intercept of the best-fit line.  
_Find it in sheet `Demo`, cell `D13`._

### Example 11. t-test p-value

**Scenario:** Is Method A different from Method B?

```excel
=T.TEST(Groups!A2:A8,Groups!B2:B8,2,2)
```
**Result:** `0.6885`  
**What happened:** A p-value far above 0.05 means no clear difference.  
_Find it in sheet `Demo`, cell `D14`._

### Example 12. z-score

**Scenario:** How many standard deviations is the first student's score from the mean?

```excel
=STANDARDIZE(Scores!C2,AVERAGE(Scores!$C$2:$C$21),STDEV.S(Scores!$C$2:$C$21))
```
**Result:** `-0.5004`  
**What happened:** A z-score above 2 or below -2 is unusual.  
_Find it in sheet `Demo`, cell `D15`._

## ⚠️ Common Pitfalls & Performance Tips

- Using STDEV.P on a sample. The result is too small. Use STDEV.S unless you have the whole population.
- Saying "correlation proves cause". Hours and score may both depend on motivation.
- Running a t-test with tiny samples and treating p = 0.049 as a sure thing.
- Forgetting to look at a scatter chart. One outlier can fake a high correlation.
- Mixing up the order in SLOPE and RSQ (y first, then x).

### 💡 Pro Tips

- Report the effect size (the difference or slope) with the p-value, not the p-value alone.
- Use a histogram (Insert, Statistic Chart, Histogram) to see the spread before you pick a test.
- Add a trendline with the equation and R-squared to a scatter chart (right-click the series).
- Copy ToolPak results into your report and note the date, because they do not update.
- Use `STDEV.S` and `VAR.S` in new files. The old STDEV and VAR names still work but are kept for compatibility.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

All functions here work in Excel 2016 and later. The Analysis ToolPak is an add-in for Windows and Mac that you switch on once. ToolPak results are fixed values, so run them again when the data changes.

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What is the difference between mean and median, and when would you use the median?</b></summary>

The mean is the average; the median is the middle value. Use the median when data is skewed or has outliers, such as salaries.

</details>

<details>
<summary><b>Q2. What does a correlation of 0.95 tell you?</b></summary>

A very strong positive straight-line relationship. It does not prove one variable causes the other.

</details>

<details>
<summary><b>Q3. What does R-squared mean?</b></summary>

The share of the variation in y that the model explains. 0.90 means 90 percent.

</details>

<details>
<summary><b>Q4. How do you read a p-value of 0.03 in a t-test?</b></summary>

If there were really no difference, a result this extreme would happen about 3 percent of the time, so it is evidence of a difference. It does not say how big or important the difference is.

</details>

<details>
<summary><b>Q5. When do you use ANOVA instead of a t-test?</b></summary>

When you compare the means of three or more groups. Repeated t-tests raise the chance of a false positive.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Scores, Groups, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

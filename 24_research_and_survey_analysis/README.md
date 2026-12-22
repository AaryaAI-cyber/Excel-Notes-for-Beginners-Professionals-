# 24 · Research and Survey Analysis

> Clean survey responses, summarise Likert scales, calculate NPS and margins of error, and report results honestly.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Researchers · Students · Marketing · HR · Analysts |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 23 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of survey analysis: design, collect, clean, summarise and report with the sample size and margin of error.](images/24_survey_flow.png)

## 🎯 Objective & Business Use Case

Surveys drive product decisions, employee programmes and research papers. Excel is the first tool most researchers use to code, summarise and chart the answers. Doing it carefully (clean data, correct percentages, honest uncertainty) separates a trustworthy report from a misleading one.

**By the end of this module you will be able to:**

- Design before you collect
- Set up the data sheet
- Clean the responses
- Summarise each question
- Measure loyalty and the uncertainty
- Report honestly

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Likert scale**: a rating scale such as 1 (strongly disagree) to 5 (strongly agree).
> - **Top-2-box**: the share of respondents who chose the top two answers (4 or 5).
> - **NPS**: Net Promoter Score: percent of promoters (9 to 10) minus percent of detractors (0 to 6) on a 0 to 10 recommend question.
> - **Cross-tab**: a table that counts answers for two questions together (role by age group).
> - **Margin of error**: how far a survey percentage might be from the true value because you asked only a sample.
> - **Reverse coding**: flipping a scale for negatively worded questions so that high always means good.

## 🪜 Step-by-Step Practical Walkthrough

![Survey sheet with one row per respondent and ratings from 1 to 5.](images/24_survey_grid.png)

_Fictional survey data. Q1 to Q4 are 1 to 5 ratings and Recommend is 0 to 10._

### Step 1. Design before you collect

Ask one thing per question, use neutral wording ("How easy was it to use?" not "How great was it?"), keep scales the same across questions and offer a "not applicable" option. Decide the analysis plan first: what table or chart will answer each question.

### Step 2. Set up the data sheet

One row per respondent, one column per question, a unique ID and one clear code per answer (1 to 5, not "Agree"). Keep the raw export untouched. Add a separate codebook sheet that explains each column and scale.

### Step 3. Clean the responses

Remove duplicates, test entries and rows with too many blanks. Look for straight-lining (the same answer to every question) and impossible values (age 250). Use COUNTBLANK, COUNTIF and filters. Reverse code negative questions with `=6-A2` on a 1 to 5 scale. Document every deletion.

### Step 4. Summarise each question

For a 1 to 5 scale show the count and percentage of each answer, the mean and the top-2-box share. Frequencies come from `COUNTIF`; percentages divide by the number of answers to **that** question. For comparisons by group (role, age) use `AVERAGEIFS`, `COUNTIFS` or a pivot table.

### Step 5. Measure loyalty and the uncertainty

NPS = (promoters minus detractors) divided by total answers, times 100. The margin of error for a percentage p from a simple random sample of n is about `1.96 * SQRT(p*(1-p)/n)` at 95 percent confidence. With 30 respondents the margin is wide, so avoid strong claims. To plan a sample for a margin of 5 percent use `=ROUNDUP(1.96^2*0.5*0.5/0.05^2,0)`, which is 385 people.

### Step 6. Report honestly

Show the number of respondents (n) on every chart. Use stacked bars for Likert scales. State how people were chosen and the response rate. Do not cherry-pick. Protect people: remove names and any personal data, and follow your organisation's consent and privacy rules.

![Stacked bar chart showing the percentage of 1 to 5 answers for four survey questions.](images/24_likert_chart.png)

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Number of responses

**Scenario:** How many people answered?

```excel
=COUNTA(Survey!$A$2:$A$31)
```
**Result:** `30`  
**What happened:** One row per respondent.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Mean rating

**Scenario:** The average answer to Q1 (easy to use).

```excel
=AVERAGE(Survey!$D$2:$D$31)
```
**Result:** `3.1`  
**What happened:** Add all the ratings and divide by the number of answers.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Top-2-box

**Scenario:** The share who rated Q1 as 4 or 5.

```excel
=COUNTIF(Survey!$D$2:$D$31,">=4")/COUNT(Survey!$D$2:$D$31)
```
**Result:** `50.0%`  
**What happened:** Count the good answers and divide by all answers.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Net Promoter Score

**Scenario:** NPS from the 0 to 10 recommend question.

```excel
=(COUNTIF(Survey!$H$2:$H$31,">=9")-COUNTIF(Survey!$H$2:$H$31,"<=6"))/COUNT(Survey!$H$2:$H$31)*100
```
**Result:** `-3.3`  
**What happened:** Promoters (9 to 10) minus detractors (0 to 6), divided by all answers, times 100.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Mean by group

**Scenario:** The average Q2 (value for money) rating of analysts.

```excel
=AVERAGEIFS(Survey!$E$2:$E$31,Survey!$C$2:$C$31,"Analyst")
```
**Result:** `3.5`  
**What happened:** AVERAGEIFS compares a group with the whole.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Cross-tab cell

**Scenario:** How many students are aged 18 to 25?

```excel
=COUNTIFS(Survey!$C$2:$C$31,"Student",Survey!$B$2:$B$31,"18-25")
```
**Result:** `0`  
**What happened:** COUNTIFS with two rules gives one cell of a role by age cross-tab.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Reverse coding

**Scenario:** Flip the Q4 rating of the first respondent on a 1 to 5 scale.

```excel
=6-Survey!G2
```
**Result:** `2`  
**What happened:** Six minus the answer turns 1 into 5 and 5 into 1.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Margin of error

**Scenario:** The 95 percent margin of error for the Q1 top-2-box share.

```excel
=1.96*SQRT((COUNTIF(Survey!$D$2:$D$31,">=4")/COUNT(Survey!$D$2:$D$31))*(1-COUNTIF(Survey!$D$2:$D$31,">=4")/COUNT(Survey!$D$2:$D$31))/COUNT(Survey!$D$2:$D$31))
```
**Result:** `17.9%`  
**What happened:** With only 30 respondents the margin is large, around 17 percentage points.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Sample size

**Scenario:** Respondents needed for a 5 percent margin at 95 percent confidence.

```excel
=ROUNDUP(1.96^2*0.5*0.5/0.05^2,0)
```
**Result:** `385`  
**What happened:** The worst case p is 0.5.  
_Find it in sheet `Demo`, cell `D12`._

### Example 10. Correlation of two answers

**Scenario:** Do people who find it easy to use also recommend it?

```excel
=CORREL(Survey!$D$2:$D$31,Survey!$H$2:$H$31)
```
**Result:** `-0.049`  
**What happened:** A value near 0 means little straight-line link in this sample.  
_Find it in sheet `Demo`, cell `D13`._

### Example 11. Respondent score

**Scenario:** The average of the four ratings of the first respondent.

```excel
=AVERAGE(Survey!D2:G2)
```
**Result:** `3.75`  
**What happened:** A composite score for one person.  
_Find it in sheet `Demo`, cell `D14`._

## ⚠️ Common Pitfalls & Performance Tips

- Calculating percentages from the total number of respondents when some skipped the question. Divide by the answers to that question.
- Averaging a Likert scale without saying it. It is common, but also show the distribution.
- Drawing conclusions from a tiny or self-selected sample.
- Leaving personal details (names, emails) in the shared workbook.
- Mixing codes: 1 means agree in one question and disagree in another.

### 💡 Pro Tips

- Keep a codebook sheet so that you and others know what each number means.
- Use a pivot table with Show Values As, % of Row Total for a cross-tab of percentages.
- Always report n (the number of respondents) next to each result.
- Use CHISQ.TEST to test whether two categorical answers are related.
- Keep the raw data and the cleaned data on different sheets.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. How do you analyse a Likert scale in Excel?</b></summary>

Count each answer with COUNTIF, show the percentages, the mean and the top-2-box share, and chart it as a stacked bar. Compare groups with AVERAGEIFS or a pivot table.

</details>

<details>
<summary><b>Q2. How is NPS calculated?</b></summary>

Percentage of promoters (scores 9 and 10) minus percentage of detractors (scores 0 to 6). Passives (7 and 8) are ignored. The result ranges from -100 to 100.

</details>

<details>
<summary><b>Q3. What is a margin of error?</b></summary>

The range around a survey result that reflects sampling uncertainty. It gets smaller as the sample size increases.

</details>

<details>
<summary><b>Q4. What is reverse coding and when do you do it?</b></summary>

Flipping the scale of negatively worded items (for example 6 minus the score on a 1 to 5 scale) so that all items point in the same direction before combining them.

</details>

<details>
<summary><b>Q5. How would you clean survey data?</b></summary>

Remove duplicates and test rows, check for blanks, impossible values and straight-lining, recode answers and keep a log of every change.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Survey, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

# 16 · Charts and Graphs: Every Type and When to Use It

> Choose the right chart for the question, build it in a few clicks, and make it clear.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Analysts · Managers · CEOs · Students · Marketing |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 15 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of building a chart: start with the question, prepare the data, choose a chart type, clean it up, and check that it answers the question.](images/16_chart_flow.png)

## 🎯 Objective & Business Use Case

A good chart makes a decision obvious. A bad chart hides it. Managers read charts before tables, so a clear chart on the first page of a report is worth ten pages of numbers. Knowing which chart fits which question is a core analyst skill.

**By the end of this module you will be able to:**

- Ask the question first
- Chart chooser
- Build it in a few clicks
- Clean it up
- Special charts for finance and quality
- Keep charts live

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Series**: one set of values drawn on the chart, such as the revenue of one region.
> - **Category**: the labels along an axis, such as month names.
> - **Axis**: the horizontal or vertical scale of the chart.
> - **Data label**: the number written on a bar, point or slice.
> - **Combo chart**: a chart that mixes types, for example columns plus a line.
> - **Sparkline**: a tiny chart that sits inside one cell.

## 🪜 Step-by-Step Practical Walkthrough

![Charts sheet with the cells that feed the native Excel charts.](images/16_charts_grid.png)

_The chart data is built with SUMIFS formulas. The Charts sheet also holds real Excel charts._

### Step 1. Ask the question first

Do not pick a chart because it looks nice. Ask what the reader should see: a comparison, a trend, parts of a whole, a relationship, or a spread. Then use the chooser table below.

### Step 2. Chart chooser

| Question | Best chart |
|---|---|
| Compare groups | Column or bar (use bars for long labels) |
| Change over time | Line (or column for few periods) |
| Parts of a whole | Stacked column, or a pie with 5 slices or fewer |
| Relationship between two measures | Scatter (add a trendline) |
| Spread of values | Histogram, box and whisker |
| Build-up of a total | Waterfall |
| Ranking by importance | Pareto |
| Stages that shrink | Funnel (Excel 2019 and later) |
| Hierarchy of parts | Treemap or sunburst |
| Two scales together | Combo chart with a secondary axis |
| Trend inside a table | Sparklines (Insert, Sparklines) |

### Step 3. Build it in a few clicks

Click inside the data, choose Insert, Recommended Charts or pick a type. Press `Alt + F1` to place a chart on the sheet or `F11` for a new chart sheet. In Chart Design use Switch Row/Column if the series are the wrong way round. Use the + button to add titles, data labels and gridlines.

### Step 4. Clean it up

Write a title that states the message ("North leads revenue"), not just the topic. Remove clutter: extra gridlines, 3-D effects, heavy borders. Label axes with units. Sort bars from big to small. Use one highlight colour for the point you want people to see.

### Step 5. Special charts for finance and quality

Waterfall shows how a profit builds from revenue and costs. Histogram shows the shape of a distribution. Pareto sorts causes and adds a cumulative line (80/20 view). Box and whisker shows median, quartiles and outliers. Find these under Insert, Statistic and Waterfall charts.

### Step 6. Keep charts live

Build charts from an Excel Table or a named range so new rows are included automatically. In Microsoft 365 and Excel 2024 a chart can follow a spilling formula range. Copy a chart into PowerPoint as a linked chart if the deck must update.

![Six small charts: column, line, pie, scatter, histogram and waterfall, each titled with its job.](images/16_chart_types.png)

![Line chart of monthly revenue with a 3-month moving average.](images/16_revenue_line.png)

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Chart data point

**Scenario:** The bar for the North region in the chart on the Charts sheet.

```excel
=Charts!B4
```
**Result:** `7974`  
**What happened:** The chart reads its values from cells built with SUMIFS.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Pie slice share

**Scenario:** What share of revenue is Software (the size of its pie slice)?

```excel
=Charts!E5/SUM(Charts!E4:E6)
```
**Result:** `32.6%`  
**What happened:** Part divided by whole, formatted as a percentage.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Moving average

**Scenario:** Average of revenue for January to March (the first point of a 3-month moving average).

```excel
=AVERAGE(Finance!B2:B4)
```
**Result:** `95,169`  
**What happened:** A moving average smooths a noisy line so the trend is easier to see.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Month-on-month growth

**Scenario:** February revenue growth compared with January.

```excel
=Finance!B3/Finance!B2-1
```
**Result:** `0.7%`  
**What happened:** Divide the new value by the old value and take 1 off.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Peak month

**Scenario:** Which month had the highest revenue?

```excel
=TEXT(INDEX(Finance!A2:A13,MATCH(MAX(Finance!B2:B13),Finance!B2:B13,0)),"mmmm")
```
**Result:** `December`  
**What happened:** MAX finds the biggest value, MATCH its position and INDEX the month. TEXT shows the month name.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Year to date

**Scenario:** Revenue from January to May.

```excel
=SUM(Finance!B2:B6)
```
**Result:** `490,541`  
**What happened:** A running total is a common line or area chart.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Correlation for a scatter chart

**Scenario:** How strongly are study hours and score related?

```excel
=CORREL(Scores!B2:B21,Scores!C2:C21)
```
**Result:** `0.9494`  
**What happened:** A value close to 1 means the points rise together in a tight line.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Round the axis maximum up

**Scenario:** Choose a clean axis maximum above the biggest monthly revenue.

```excel
=CEILING(MAX(Finance!B2:B13),10000)
```
**Result:** `130,000`  
**What happened:** CEILING rounds up to the next multiple of 10,000, a tidy axis limit.  
_Find it in sheet `Demo`, cell `D11`._

## ⚠️ Common Pitfalls & Performance Tips

- Using a pie with many slices or similar sizes. Use a bar chart instead.
- Starting a bar chart axis above zero. It exaggerates small differences.
- 3-D effects, shadows and rainbow colours. They make values harder to read.
- Too many series on one chart. Split it or highlight one.
- Forgetting units and a clear title. A chart should work without anyone explaining it.

### 💡 Pro Tips

- Press `Alt + F1` for an instant chart of the selected data.
- Right-click a series, Add Trendline, and show R-squared on a scatter chart.
- Use Select Data to point a chart at a new range without rebuilding it.
- Save a styled chart as a template (right-click, Save as Template) for a consistent look.
- For two very different scales use a secondary axis, but label both clearly.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

Column, bar, line, pie, scatter, histogram, waterfall, Pareto, box and whisker, treemap and sunburst are in Excel 2016 and later. Funnel and Filled Map charts need Excel 2019 or Microsoft 365.

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. When would you use a line chart and when a column chart?</b></summary>

A line chart for trends over many time points. A column chart for comparing a few categories or a few periods.

</details>

<details>
<summary><b>Q2. What is wrong with most pie charts?</b></summary>

People compare angles poorly. With many slices or close values it is hard to read. A sorted bar chart is clearer.

</details>

<details>
<summary><b>Q3. How do you show a relationship between two numeric variables?</b></summary>

A scatter chart with a trendline. Report the correlation or R-squared.

</details>

<details>
<summary><b>Q4. What is a waterfall chart used for?</b></summary>

To show how a starting value changes through increases and decreases to reach an end value, such as revenue to profit.

</details>

<details>
<summary><b>Q5. How do you make a chart update automatically when new data is added?</b></summary>

Base it on an Excel Table or a dynamic named range, so the series range grows with the data.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Finance, Scores, Charts, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

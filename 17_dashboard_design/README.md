# 17 · Dashboard Design

> Design a one-page dashboard with KPIs, charts and filters that answers a manager's questions at a glance.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Analysts · Managers · CEOs · Finance · Operations |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 16 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of dashboard layers: data, calculations, dashboard, filters, and sharing.](images/17_dashboard_flow.png)

## 🎯 Objective & Business Use Case

A dashboard is a one-page answer to "how are we doing?". Executives look at it for 30 seconds before a meeting. A well designed dashboard shows the few numbers that matter, highlights what needs attention and lets people explore. A cluttered one gets ignored.

**By the end of this module you will be able to:**

- Start with the audience and the question
- Build three layers: data, calculations, dashboard
- Layout: KPIs on top, trends in the middle, detail below
- Pick charts and colours with purpose
- Add interactivity
- Finish: protect, print and test

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **KPI**: key performance indicator, a number that tells you how you are doing against a goal (revenue, attainment, defect rate).
> - **Dashboard**: a one-page view of KPIs and charts built from your data.
> - **Target attainment**: actual divided by target, shown as a percentage.
> - **Drill-down**: moving from a summary to the rows behind it.
> - **Data-ink ratio**: a design idea: most of the ink on a chart should show data, not decoration.
> - **Refresh**: bring new data into pivots, charts and Power Query results.

## 🪜 Step-by-Step Practical Walkthrough

![Dashboard sheet with KPI formulas and the target input cell.](images/17_dashboard_grid.png)

_The KPI block. B3 is the target input and the KPIs are formulas._

### Step 1. Start with the audience and the question

Ask who will read it and what decision they make. A sales director wants revenue against target by region. A support lead wants tickets open and response time. Write down 3 to 6 KPIs. If a number does not change a decision, leave it out.

### Step 2. Build three layers: data, calculations, dashboard

Keep the raw data on one sheet, the calculations (SUMIFS, pivots) on another and the dashboard sheet only for display. It is like a restaurant: kitchen, pass and table. When data changes, only the kitchen needs to be updated and everything refreshes.

### Step 3. Layout: KPIs on top, trends in the middle, detail below

People read top-left first. Put KPI cards across the top (big number, small label, comparison to target). Under them put one or two charts that explain the numbers (trend by month, comparison by region). Put the detail table last. Use a grid and consistent spacing.

### Step 4. Pick charts and colours with purpose

One colour for normal, one accent for what needs attention (red or orange). Use bars for comparison and a line for time. Avoid pies with many slices and 3-D effects. Add a clear title that states the message. Use number formats like 12.4K or 1.2M for large numbers.

### Step 5. Add interactivity

Convert the data to a Table or pivot and add slicers for Region or Product and a timeline for dates. Link one slicer to several pivots with Report Connections. Add hyperlinks or buttons to jump between sheets. Keep it simple: three filters at most.

### Step 6. Finish: protect, print and test

Hide the gridlines (View tab), set a print area and fit to one page. Protect the dashboard sheet so formulas cannot be broken (Review, Protect Sheet). Test with new data, and ask a colleague to explain what they see in 10 seconds. Add the data refresh date on the page.

![Mock dashboard with four KPI cards, a revenue by region bar chart and a revenue by month line chart drawn from the workbook data.](images/17_dashboard_layout.png)

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Total revenue KPI

**Scenario:** The big number at the top of the dashboard.

```excel
=Dashboard!B5
```
**Result:** `47,476.75`  
**What happened:** A single SUM that sums every Revenue value.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Order count KPI

**Scenario:** How many orders sit behind the revenue?

```excel
=Dashboard!B6
```
**Result:** `40`  
**What happened:** COUNTA counts the order IDs.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Average order value KPI

**Scenario:** Revenue divided by orders.

```excel
=Dashboard!B7
```
**Result:** `1,186.9188`  
**What happened:** Two KPIs combine into a third, using cell references, not typed numbers.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Target attainment KPI

**Scenario:** Revenue against a target of 50,000.

```excel
=Dashboard!B8
```
**Result:** `95.0%`  
**What happened:** Actual divided by the target in Dashboard!B3. Change the target and it updates.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Top region KPI

**Scenario:** Which region leads?

```excel
=Dashboard!B9
```
**Result:** `West`  
**What happened:** INDEX and MATCH read the region name next to the biggest revenue.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Quarter on quarter growth

**Scenario:** Revenue growth of the fourth quarter over the third quarter.

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$B$2:$B$41,">="&DATE(2025,10,1),Sales!$B$2:$B$41,"<"&DATE(2026,1,1))/SUMIFS(Sales!$J$2:$J$41,Sales!$B$2:$B$41,">="&DATE(2025,7,1),Sales!$B$2:$B$41,"<"&DATE(2025,10,1))-1
```
**Result:** `104.2%`  
**What happened:** Two SUMIFS by date range, divided and reduced by 1.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Best month number

**Scenario:** Which month number had the highest revenue?

```excel
=MATCH(MAX(Dashboard!B19:B30),Dashboard!B19:B30,0)
```
**Result:** `11`  
**What happened:** The monthly table has months 1 to 12 in order, so MATCH returns the month number.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Share of the top region

**Scenario:** How much of revenue does the top region bring?

```excel
=MAX(Dashboard!B12:B15)/Dashboard!B5
```
**Result:** `32.8%`  
**What happened:** A concentration KPI: the risk of relying on one region.  
_Find it in sheet `Demo`, cell `D11`._

## ⚠️ Common Pitfalls & Performance Tips

- Putting too many KPIs and charts on one page. If everything is important, nothing is.
- Typing numbers into the dashboard. Every number should come from a formula or a pivot.
- Using colour with no meaning. Red should always mean "needs attention".
- Forgetting to say when the data was last refreshed.
- Making charts that need a legend lesson. Label directly.

### 💡 Pro Tips

- Use an F-shaped layout: the eye starts top-left. Put the most important KPI there.
- Compare every KPI to something: a target, last month or last year. A number alone has no meaning.
- Use sparklines (Insert, Sparklines) to show a trend inside a KPI card.
- Name your KPI cells (TotalRevenue, TargetRevenue) so formulas on the dashboard are easy to read.
- Keep a hidden "How it works" sheet that lists data sources and formulas.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

Everything here works in Excel 2016 and later. Slicers need Excel 2010 or later and timelines need Excel 2013 or later. In Microsoft 365 you can also drive KPI cells with dynamic array formulas.

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What makes a good dashboard?</b></summary>

A clear purpose and audience, a few meaningful KPIs compared to targets, simple charts, a logical layout and filters, all driven by formulas so it refreshes easily.

</details>

<details>
<summary><b>Q2. How do you keep a dashboard updated with new data?</b></summary>

Base calculations on Tables or pivots, use Power Query for imports, and press Refresh All. The dashboard sheet only points to those results.

</details>

<details>
<summary><b>Q3. What is the difference between a report and a dashboard?</b></summary>

A report gives detail for study. A dashboard gives a quick view of the key numbers and trends on one screen.

</details>

<details>
<summary><b>Q4. How do slicers help a dashboard?</b></summary>

They let users filter tables, pivots and charts with a click and show the current selection clearly.

</details>

<details>
<summary><b>Q5. How do you choose which KPIs to show?</b></summary>

Start from the decisions the audience must make, pick measures that link to goals, and drop vanity numbers that change no decision.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Dashboard, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

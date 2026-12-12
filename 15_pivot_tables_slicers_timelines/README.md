# 15 · Pivot Tables, Slicers and Timelines

> Summarise thousands of rows in seconds with PivotTables, then filter them with slicers and timelines.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Analysts · Managers · Finance · Sales · Operations |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 14 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of a PivotTable: start with clean data, insert the pivot, drag fields, add slicers and a timeline, and refresh when data changes.](images/15_pivot_flow.png)

## 🎯 Objective & Business Use Case

A PivotTable is the fastest way to answer questions like "revenue by region and category" or "orders per month". You drag fields, and Excel builds the summary. Managers use them to explore data without writing a formula. Slicers and timelines make the result interactive for a meeting.

**By the end of this module you will be able to:**

- Get the data ready
- Drag fields into the four areas
- Change how values are calculated
- Group dates and numbers
- Slicers and timelines
- Refresh, tidy and chart

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **PivotTable**: an interactive summary table built from a list of data.
> - **Field**: a column of your source data, such as Region or Revenue.
> - **Values area**: the box where you drop the field to be added, counted or averaged.
> - **Slicer**: a visual button panel that filters the PivotTable.
> - **Timeline**: a slicer for dates that filters by month, quarter or year.
> - **Pivot cache**: Excel's saved copy of the source data. Refresh it to bring in changes.

## 🪜 Step-by-Step Practical Walkthrough

![Summary sheet that rebuilds a pivot-style table with SUMIFS so the numbers can be checked.](images/15_summary_grid.png)

_Region by category totals. A real PivotTable gives the same figures._

### Step 1. Get the data ready

Use a clean list or a Table (topic 13): headers in row 1, no blanks, one type of data per column. Click inside it and choose Insert, PivotTable (Alt, N, V on Windows). Pick New Worksheet. A blank pivot and the field list appear.

### Step 2. Drag fields into the four areas

Think of arranging a table on a board. **Rows** go down the side, **Columns** go across the top, **Values** are what you calculate, and **Filters** sit above for the whole report. Drag Region to Rows, Category to Columns and Revenue to Values and you get the same table as the Summary sheet in this workbook (built there with SUMIFS so you can check it).

![Demo sheet with pivot-style calculations and their results.](images/15_demo_grid.png)

### Step 3. Change how values are calculated

Click a value field, choose Value Field Settings. Pick Sum, Count, Average, Max or Min. On the Show Values As tab choose % of Grand Total, % of Column Total, Running Total or Difference From. Format numbers here with the Number Format button, not on the cells.

### Step 4. Group dates and numbers

Right-click a date in Rows, choose Group, and pick Months, Quarters and Years to build a trend. Right-click a number field and choose Group to make bins (0 to 10, 10 to 20). In recent versions, Excel groups dates automatically when you drag them in.

### Step 5. Slicers and timelines

Click inside the pivot, choose PivotTable Analyze, Insert Slicer and tick fields such as Salesperson. Click buttons to filter (hold Ctrl for several). Insert Timeline adds a date slider. Use Report Connections to link one slicer to several pivots.

### Step 6. Refresh, tidy and chart

A pivot does **not** update by itself. Press `Alt + F5` to refresh one pivot or `Ctrl + Alt + F5` for all. Design tab: choose Tabular layout, Repeat All Item Labels and a report style. Insert, PivotChart makes a chart that follows the pivot. Use Calculated Field for simple extra measures.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Region total

**Scenario:** Total revenue for the North region (the pivot's Row total).

```excel
=Summary!E4
```
**Result:** `7974`  
**What happened:** The Summary sheet is built with SUMIFS, so it matches what a PivotTable shows.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. One cell of the pivot

**Scenario:** East region, Software category.

```excel
=Summary!C6
```
**Result:** `2,433.75`  
**What happened:** Row East and column Software meet here.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Grand total

**Scenario:** The bottom-right total of the pivot.

```excel
=Summary!E8
```
**Result:** `47,476.75`  
**What happened:** A grand total should always equal the total of the source data.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Percent of grand total

**Scenario:** What share of the grand total is the North region?

```excel
=Summary!E4/Summary!E8
```
**Result:** `16.8%`  
**What happened:** This is what Show Values As, % of Grand Total does.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Top region

**Scenario:** Which region has the biggest total?

```excel
=INDEX(Summary!A4:A7,MATCH(MAX(Summary!E4:E7),Summary!E4:E7,0))
```
**Result:** `West`  
**What happened:** MAX finds the biggest total. MATCH finds where it is and INDEX returns the region name.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Reconciliation check

**Scenario:** The pivot grand total minus the source total should be zero.

```excel
=ROUND(Summary!E8-SUM(Sales!$J$2:$J$41),2)
```
**Result:** `0`  
**What happened:** Always reconcile a pivot to the source data.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Group by month

**Scenario:** Revenue of March (what grouping dates by month gives).

```excel
=SUMPRODUCT((MONTH(Sales!$B$2:$B$41)=3)*Sales!$J$2:$J$41)
```
**Result:** `1215`  
**What happened:** MONTH turns each date into a month number. The test keeps only March rows.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Count of orders

**Scenario:** What the Count of OrderID value field shows for the West region.

```excel
=COUNTIF(Sales!$C$2:$C$41,"West")
```
**Result:** `14`  
**What happened:** A pivot Count and COUNTIF give the same number.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Average per order

**Scenario:** What the Average of Revenue value field shows for the West region.

```excel
=AVERAGEIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"West")
```
**Result:** `1,110.8929`  
**What happened:** Value Field Settings, Average gives the same number.  
_Find it in sheet `Demo`, cell `D12`._

## ⚠️ Common Pitfalls & Performance Tips

- Forgetting to refresh. The pivot still shows old numbers after the data changes.
- Using a source range with blank rows or merged headers. The pivot stops early or errors with "field name is not valid".
- Typing over a pivot's cells. Change values through the field settings.
- Counting when you meant to sum. Excel counts a text or empty-containing column by default. Check Value Field Settings.
- Building many pivots from many copies of the data. Use one Table as the source and refresh.

### 💡 Pro Tips

- Use Recommended PivotTables (Insert tab) for a quick start.
- Double-click a number in the pivot to drill down to the rows behind it on a new sheet.
- Right-click a pivot field and choose Sort or Filter, Top 10 for a ranking.
- Use Show Values As, Running Total In to see a cumulative trend.
- Use GETPIVOTDATA (it is created when you click a pivot cell from a formula) to read a pivot value safely into a report.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

PivotTables, slicers and timelines work in all versions listed. The newer GROUPBY and PIVOTBY functions can build similar summaries with one formula but need Microsoft 365.

_Verified as of November 7, 2026. Microsoft lists GROUPBY (and PIVOTBY) as functions for Excel for Microsoft 365, so use a PivotTable when colleagues use older versions._

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What are the four areas of the PivotTable field list?</b></summary>

Filters, Columns, Rows and Values.

</details>

<details>
<summary><b>Q2. Why does a pivot table not show my new rows?</b></summary>

The pivot needs to be refreshed, and its source range may not include the new rows. Use a Table as the source and press Refresh.

</details>

<details>
<summary><b>Q3. What is a slicer and how is it different from a filter?</b></summary>

A slicer is a visual set of buttons that filters a pivot (or a table). It shows the current filter state on screen and can drive several pivots at once.

</details>

<details>
<summary><b>Q4. How do you group dates by month and year?</b></summary>

Right-click a date in the pivot, Group, then choose Months and Years (Excel does this automatically in newer versions when dates are added).

</details>

<details>
<summary><b>Q5. How can you check that a pivot table is correct?</b></summary>

Reconcile its grand total with the source data (SUM) and spot check one or two cells with SUMIFS.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Summary, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

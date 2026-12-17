# 19 · Power Pivot, the Data Model and DAX Basics

> Join many tables in the Data Model and write your first DAX measures for fast, flexible pivot tables.

| | |
|---|---|
| **Level** | 🔴 Advanced |
| **Best for** | Analysts · Finance · Business Intelligence · Managers |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 90–120 minutes |
| **Prerequisite** | Module 18 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram: dimension tables link to a central fact table through relationships, then DAX measures feed a pivot table.](images/19_model_flow.png)

## 🎯 Objective & Business Use Case

Ordinary pivot tables work with one table. Real companies have many: Sales, Products, Customers, Dates. The Data Model lets you link them and build one pivot over all of them, with millions of rows, and write measures such as "revenue this year versus last year". It is the same engine as Power BI, so it is a stepping stone to business intelligence work.

**By the end of this module you will be able to:**

- Add tables to the Data Model
- Create relationships
- Write measures, not columns, for totals
- CALCULATE is the key function
- Time intelligence needs a date table
- Use the model in pivots and know when to move on

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Data Model**: a hidden database inside the workbook that holds many tables and the links between them.
> - **Power Pivot**: the add-in (window) used to manage the Data Model, relationships and DAX.
> - **Relationship**: a link between two tables on a matching column, such as Product.
> - **Fact table**: a long table of events or transactions (Sales).
> - **Dimension table**: a short table that describes things (Products, Regions, Dates).
> - **DAX**: Data Analysis Expressions, the formula language of Power Pivot and Power BI.
> - **Measure**: a DAX formula that calculates when the pivot needs it, using the current filters.

## 🪜 Step-by-Step Practical Walkthrough

![Regions dimension table that would link to Sales on the Region column in the Data Model.](images/19_regions_grid.png)

_A dimension table: one row per region. Sales (the fact table) links to it on Region._

### Step 1. Add tables to the Data Model

Convert each source to a Table (Ctrl + T) or load it with Power Query using Add to the Data Model. In a pivot table dialog tick "Add this data to the Data Model". Think of it as putting several spreadsheets into one small database.

### Step 2. Create relationships

In the Power Pivot window choose Diagram View, or use Data, Relationships. Drag Product from the Prices table (one side, unique values) to Product in Sales (many side). A small star shape forms: one fact table in the middle and dimension tables around it. Filters now flow from the one side to the many side.

![Demo sheet with Excel formulas that match each DAX measure.](images/19_demo_grid.png)

### Step 3. Write measures, not columns, for totals

A **calculated column** works row by row and is stored. A **measure** is calculated when a pivot cell needs it and reacts to filters. Create one in Power Pivot, Measures, New Measure. Examples (DAX):
```text
Total Revenue := SUM(Sales[Revenue])
Orders := COUNTROWS(Sales)
West Revenue := CALCULATE([Total Revenue], Sales[Region] = "West")
Revenue Share := DIVIDE([Total Revenue], CALCULATE([Total Revenue], ALL(Sales)))
Salespeople := DISTINCTCOUNT(Sales[Salesperson])
Avg Order Value := DIVIDE([Total Revenue], [Orders])
```

### Step 4. CALCULATE is the key function

`CALCULATE(measure, filter)` evaluates a measure after changing the filters. It is like asking "what is the total, but only for the West?". `ALL(Sales)` removes filters, which gives you the denominator for a percent of total. `DIVIDE` is a safe division that avoids divide-by-zero errors.

### Step 5. Time intelligence needs a date table

Create a Calendar table with one row per date, mark it as a Date Table and relate it to Sales[OrderDate]. Then functions such as `TOTALYTD([Total Revenue], 'Calendar'[Date])`, `SAMEPERIODLASTYEAR('Calendar'[Date])` and `DATEADD` work.

### Step 6. Use the model in pivots and know when to move on

Build a PivotTable from the Data Model, drag fields from several tables, and add measures to Values. When data volumes or sharing needs grow, the same model and DAX move straight to Power BI.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Total Revenue measure

**Scenario:** The meaning of Total Revenue := SUM(Sales[Revenue]).

```excel
=SUM(Sales!$J$2:$J$41)
```
**Result:** `47,476.75`  
**What happened:** SUM adds the Revenue column. In a pivot the measure also reacts to filters.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Orders measure

**Scenario:** The meaning of Orders := COUNTROWS(Sales).

```excel
=COUNTA(Sales!$A$2:$A$41)
```
**Result:** `40`  
**What happened:** COUNTROWS counts table rows. In Excel COUNTA of a full column gives the same.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. CALCULATE with a filter

**Scenario:** The meaning of CALCULATE([Total Revenue], Sales[Region]="West").

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"West")
```
**Result:** `15,552.5`  
**What happened:** CALCULATE changes the filter, and SUMIFS adds only the West rows.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Revenue Share

**Scenario:** The meaning of DIVIDE([West Revenue],[Total Revenue]).

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"West")/SUM(Sales!$J$2:$J$41)
```
**Result:** `32.8%`  
**What happened:** The share of the whole. DIVIDE also handles a zero denominator.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. DISTINCTCOUNT

**Scenario:** The meaning of DISTINCTCOUNT(Sales[Salesperson]).

```excel
=SUMPRODUCT(1/COUNTIF(Sales!$D$2:$D$41,Sales!$D$2:$D$41))
```
**Result:** `5`  
**What happened:** Each name counts 1 divided by how often it appears.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Average order value

**Scenario:** The meaning of DIVIDE([Total Revenue],[Orders]).

```excel
=SUM(Sales!$J$2:$J$41)/COUNTA(Sales!$A$2:$A$41)
```
**Result:** `1,186.9188`  
**What happened:** Two measures combine into a ratio.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. RELATED price

**Scenario:** The meaning of RELATED(Prices[ListPrice]) in a calculated column on the first order.

```excel
=VLOOKUP(Sales!E2,Prices!$A$2:$C$7,3,FALSE)
```
**Result:** `45`  
**What happened:** RELATED follows the relationship from Sales to Prices, like a lookup.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. RELATED manager

**Scenario:** The meaning of RELATED(Regions[Manager]) for the first order.

```excel
=INDEX(Regions!$B$2:$B$5,MATCH(Sales!C2,Regions!$A$2:$A$5,0))
```
**Result:** `Dev`  
**What happened:** One lookup through the Regions dimension table.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Year to date

**Scenario:** The meaning of TOTALYTD up to 30 June 2025.

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$B$2:$B$41,">="&DATE(2025,1,1),Sales!$B$2:$B$41,"<="&DATE(2025,6,30))
```
**Result:** `21,636`  
**What happened:** TOTALYTD adds from 1 January to the last date in the filter.  
_Find it in sheet `Demo`, cell `D12`._

## ⚠️ Common Pitfalls & Performance Tips

- Building a relationship on a column with duplicates on the "one" side. A dimension table needs unique keys.
- Using calculated columns for totals. Use measures. Calculated columns grow the file and ignore filters.
- Forgetting that text keys must match exactly (spaces and case).
- Not marking a Date Table. Time intelligence functions fail or give odd results.
- Writing the pivot without relationships and then using VLOOKUP to join. Let the model do the join.

### 💡 Pro Tips

- Name measures clearly and put them in one table so they are easy to find.
- Use DIVIDE instead of the `/` sign to avoid divide-by-zero errors.
- Keep a star schema: one central fact table and simple dimension tables.
- Test a measure in a pivot and compare it with a SUMIFS on the raw data.
- Read the DAX formulas from your Power BI colleagues. The language is the same.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

Power Pivot and the Data Model are in Excel 2016 and later, but the Power Pivot window and add-in depend on your edition. It is included in Microsoft 365 desktop apps for Windows and in some perpetual editions (for example Professional Plus). Check File, Options, Add-ins, COM Add-ins for Microsoft Power Pivot for Excel. The formulas on the Demo sheet are plain Excel formulas that match each DAX measure.

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What is the Data Model?</b></summary>

A hidden database in the workbook that holds multiple tables and relationships. Pivot tables can use it to summarise across tables.

</details>

<details>
<summary><b>Q2. What is the difference between a measure and a calculated column?</b></summary>

A calculated column is evaluated row by row when the data is loaded and stored. A measure is evaluated on demand using the current filters, so it is used for totals, ratios and KPIs.

</details>

<details>
<summary><b>Q3. What does CALCULATE do?</b></summary>

It evaluates an expression after modifying the filter context, for example the total revenue for the West only.

</details>

<details>
<summary><b>Q4. What is a star schema?</b></summary>

One fact table (transactions) linked to several dimension tables (products, customers, dates) with one-to-many relationships.

</details>

<details>
<summary><b>Q5. When would you use Power Pivot instead of normal pivot tables?</b></summary>

When data has several tables, many rows (beyond a worksheet), or needs measures such as year-to-date, ratios and distinct counts.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Prices, Regions, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

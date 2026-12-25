# 27 · Python in Excel and Office Scripts

> Use Python inside cells and TypeScript Office Scripts to analyse and automate data beyond what formulas do easily.

| | |
|---|---|
| **Level** | 🔴 Advanced |
| **Best for** | Analysts · Data Scientists · Software Engineers · Power Users |
| **Excel version** | Microsoft 365 only |
| **Time to complete** | 90–120 minutes |
| **Prerequisite** | Module 26 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of choosing a tool: formulas for everyday tables, Power Query for repeatable clean-up, Python in Excel for analysis, Office Scripts for web and cloud tasks and VBA for desktop tasks.](images/27_tool_flow.png)

## 🎯 Objective & Business Use Case

Formulas are great for tables and totals. Python is better for large data, statistics, machine learning and charts such as histograms and heat maps. Office Scripts automate Excel for the web and cloud flows. Knowing both lets you pick the right tool and speak the language of data science teams.

**By the end of this module you will be able to:**

- Turn a cell into Python
- Bring data into Python with xl()
- Do what formulas find hard
- Record an Office Script
- Write a small script
- Choose the right tool

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Python in Excel**: a feature that runs Python code in cells, using libraries such as pandas and matplotlib, in a secure Microsoft cloud container.
> - **PY function**: the Excel function that holds Python code for a cell (=PY(...)).
> - **DataFrame**: a table of data in pandas, like an Excel range with named columns.
> - **Office Scripts**: automation scripts written in TypeScript that run on Excel workbooks (Automate tab).
> - **TypeScript**: JavaScript with types. Office Scripts use it.
> - **Power Automate**: Microsoft's cloud flow tool that can run Office Scripts on a schedule or a trigger.

## 🪜 Step-by-Step Practical Walkthrough

![Sales sheet that the Python code reads with xl("Sales!A1:J41", headers=True).](images/27_sales_grid.png)

_The range read by xl() becomes a pandas DataFrame with these column names._

### Step 1. Turn a cell into Python

Select an empty cell, then Formulas, Insert Python (or type =PY( and press Tab). The cell becomes a Python editor. Press Enter to add a new line in the code and `Ctrl + Enter` to run it. Python cells calculate in the same order as you read a page: left to right, top to bottom.

### Step 2. Bring data into Python with xl()

Use `xl("Sales!A1:J41", headers=True)` to read a range as a pandas DataFrame, or `xl("tblSales[#All]", headers=True)` for a Table. Then use pandas as normal:
```python
df = xl("Sales!A1:J41", headers=True)
df.groupby("Region")["Revenue"].sum().sort_values(ascending=False)
```
You can choose to return the result as an Excel value (it spills into cells) or as a Python object (it stays as a compact card that other Python cells can use).

![Demo sheet listing pandas calls and the Excel formulas that match them.](images/27_demo_grid.png)

### Step 3. Do what formulas find hard

Examples that need little code in pandas: `df["Revenue"].describe()` for a summary, `df["Units"].corr(df["Revenue"])` for a correlation, `df.pivot_table(index="Region", columns="Category", values="Revenue", aggfunc="sum")` for a pivot, and `df.groupby("Region")["Revenue"].sum().plot(kind="bar")` for a chart (shown as an image in the cell). Because the Python runs in the cloud, you cannot read a file from your computer. Load files with Power Query first.

### Step 4. Record an Office Script

Open the workbook in Excel (web, or Windows or Mac where available), choose the Automate tab, then Record Actions. Do the task once, then Stop. Excel writes TypeScript. Choose Edit to read it. You can run it from the Automate tab or from Power Automate.

### Step 5. Write a small script

This script totals the Revenue column and writes the result next to the table:
```typescript
function main(workbook: ExcelScript.Workbook) {
  const sheet = workbook.getWorksheet("Sales");
  const values = sheet.getUsedRange().getValues();
  let total = 0;
  for (let r = 1; r < values.length; r++) {
    total += Number(values[r][9]);
  }
  sheet.getRange("L1").setValue("Total revenue");
  sheet.getRange("L2").setValue(total);
}
```
Row 0 holds the headers, so the loop starts at 1. Column index 9 is the tenth column (J). Another script can highlight big orders with `used.getCell(r, 6).getFormat().getFill().setColor("#FFF2CC")`.

### Step 6. Choose the right tool

Use formulas for everyday tables and live results. Use Power Query for repeatable clean-up. Use Python in Excel for analysis and charts that need pandas or matplotlib. Use Office Scripts to automate steps in Excel for the web or in Power Automate flows. Use VBA for desktop automation of older files. Always test results against a formula.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Group by region (West)

**Scenario:** What df.groupby("Region")["Revenue"].sum()["West"] returns.

```excel
=SUMIFS(Sales!$J$2:$J$41,Sales!$C$2:$C$41,"West")
```
**Result:** `15,552.5`  
**What happened:** The pandas group total and SUMIFS must agree.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Mean units

**Scenario:** What df["Units"].mean() returns.

```excel
=AVERAGE(Sales!$G$2:$G$41)
```
**Result:** `8.475`  
**What happened:** The mean of the Units column.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Standard deviation

**Scenario:** What df["Revenue"].std() returns.

```excel
=STDEV.S(Sales!$J$2:$J$41)
```
**Result:** `788.3991`  
**What happened:** pandas uses the sample standard deviation by default, like STDEV.S.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Median

**Scenario:** What df["Revenue"].median() returns.

```excel
=MEDIAN(Sales!$J$2:$J$41)
```
**Result:** `1140`  
**What happened:** The middle revenue.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Correlation

**Scenario:** What df["Units"].corr(df["Revenue"]) returns.

```excel
=CORREL(Sales!$G$2:$G$41,Sales!$J$2:$J$41)
```
**Result:** `0.3143`  
**What happened:** Both give the Pearson correlation.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Value counts

**Scenario:** What df["Product"].value_counts()["Laptop"] returns.

```excel
=COUNTIF(Sales!$E$2:$E$41,"Laptop")
```
**Result:** `4`  
**What happened:** A count of rows per product.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Quantile

**Scenario:** What df["Revenue"].quantile(0.9) returns.

```excel
=PERCENTILE.INC(Sales!$J$2:$J$41,0.9)
```
**Result:** `2,378.4`  
**What happened:** pandas interpolates linearly, the same as PERCENTILE.INC.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Month filter

**Scenario:** What df[df["OrderDate"].dt.month == 3]["Revenue"].sum() returns.

```excel
=SUMPRODUCT((MONTH(Sales!$B$2:$B$41)=3)*Sales!$J$2:$J$41)
```
**Result:** `1215`  
**What happened:** The March revenue.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Script loop result

**Scenario:** What the Office Script total in L2 should equal.

```excel
=SUM(Sales!$J$2:$J$41)
```
**Result:** `47,476.75`  
**What happened:** Compare a script's result with a formula to test it.  
_Find it in sheet `Demo`, cell `D12`._

## ⚠️ Common Pitfalls & Performance Tips

- Trying to read a local file or call the internet from a Python cell. The environment is isolated. Use Power Query.
- Using Python for something a simple SUMIFS does well. Keep it simple.
- Forgetting that script row 0 is the header row.
- Hard-coding column positions in scripts. Read the header names instead if columns may move.
- Not checking Python results against a formula or a pivot.

### 💡 Pro Tips

- Return small results as Excel values and keep large objects as Python objects.
- Put your Python data prep in cells at the top of the sheet. Later cells can reuse the DataFrame.
- Name Office Scripts clearly and add a comment on what they change.
- Run a script on a copy of the workbook first.
- Use pandas for analysis and keep your formulas for the report layout.

## 🧰 Excel Version & Compatibility

**Minimum:** Microsoft 365 only

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ❌ | ❌ | ❌ | ❌ | ✅ |

Python in Excel and Office Scripts are Microsoft 365 features. Availability depends on your plan, platform and update channel, so check Microsoft's availability pages before you plan work around them. The Demo sheet uses ordinary formulas that give the same answers as the Python code.

_Verified as of November 7, 2026. Microsoft documents Python in Excel as running in the Microsoft cloud with an Anaconda Python distribution. Python cells use the PY function and read worksheet data with the xl() function. The Python environment has no access to your local files or the internet, so bring data in with Power Query first. Office Scripts are written in TypeScript, can be recorded with the Action Recorder, and are available on the Automate tab for eligible Microsoft 365 business and education plans (Excel on the web, Windows and Mac). Check the current availability pages for your plan._

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What is Python in Excel?</b></summary>

A feature that lets you run Python (with pandas, matplotlib and more) in cells. It runs in a Microsoft cloud container, reads sheet data with xl() and returns results to the sheet.

</details>

<details>
<summary><b>Q2. Can Python in Excel read files from your computer?</b></summary>

No. The Python environment is isolated from local files and the internet. Bring data into the workbook with Power Query first.

</details>

<details>
<summary><b>Q3. What are Office Scripts and how are they different from VBA?</b></summary>

Office Scripts are TypeScript automation scripts for Excel (web, Windows and Mac) that you can record, edit and run from Power Automate. VBA is older, desktop-only and macro-based.

</details>

<details>
<summary><b>Q4. When would you use Python in Excel instead of formulas?</b></summary>

For statistics, large data transformations, machine learning and charts that need pandas or matplotlib.

</details>

<details>
<summary><b>Q5. How do you check that a Python result is right?</b></summary>

Compare it with an Excel formula or a pivot table for a few groups, and test with a small known data set.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

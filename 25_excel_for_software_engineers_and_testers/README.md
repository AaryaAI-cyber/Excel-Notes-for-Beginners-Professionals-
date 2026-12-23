# 25 · Excel for Software Engineers and Testers

> Track tests and defects, import CSV and JSON, call APIs with Power Query and compare data sets.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Software Engineers · Testers · QA Leads · Product Managers |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 24 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of an engineer's Excel workflow: import, clean, track, report, and automate with code when needed.](images/25_tester_flow.png)

## 🎯 Objective & Business Use Case

Software teams live in spreadsheets more than they admit: test plans, bug lists, release checklists, usage exports and cost reports. Excel gives quick answers without writing code, and it is a common way to share results with managers. Knowing when to use it, and when to move to code, makes an engineer effective.

**By the end of this module you will be able to:**

- Build a test tracker
- Report with formulas and pivots
- Import CSV and JSON
- Call an API with Power Query
- Compare two data sets
- Know the limits and use code when needed

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **CSV**: comma-separated values, a plain text table that most tools can export.
> - **JSON**: a text format for structured data, used by most web APIs.
> - **API**: an address a program can call to get or send data.
> - **Defect density**: defects found divided by the size of what was tested (tests, features or code).
> - **Pass rate**: tests passed divided by tests run.
> - **Test run**: one execution of a set of test cases.

## 🪜 Step-by-Step Practical Walkthrough

![Tests sheet with test ID, module, priority, tester, status, duration, run date and defect ID.](images/25_tests_grid.png)

_Fictional test tracking data. Only failed tests have a defect ID._

### Step 1. Build a test tracker

Columns: Test ID, Module, Priority, Tester, Status, Duration, Run date, Defect ID. Use data validation lists for Status (Pass, Fail, Blocked), conditional formatting to colour Fail red, and a Table (Ctrl + T) so new rows join the report. One row equals one test case, and one cell equals one fact.

### Step 2. Report with formulas and pivots

Pass rate: `=COUNTIF(Status,"Pass")/COUNTA(TestID)`. Failures by module: `COUNTIFS(Module,"Payment",Status,"Fail")`. A pivot table with Module in Rows, Status in Columns and Count of Test ID in Values gives the whole picture. Add a chart of pass, fail and blocked per module for the release meeting.

### Step 3. Import CSV and JSON

Data, Get Data, From File, From Text/CSV for CSV exports (set the delimiter and encoding to UTF-8). For JSON choose From File, From JSON: Power Query shows a list or records that you expand with the small expand button, then Close and Load. Each import is a recorded query, so the next export only needs Refresh.

### Step 4. Call an API with Power Query

Data, Get Data, From Other Sources, From Web. Paste the address of a public API that returns JSON, then expand the records. An example query:
```text
let
    Source = Json.Document(Web.Contents("https://api.example.com/v1/tests", [Headers=[Accept="application/json"]])),
    AsTable = Table.FromList(Source, Splitter.SplitByNothing(), null, null, ExtraValues.Error),
    Expanded = Table.ExpandRecordColumn(AsTable, "Column1", {"id", "status", "duration"}, {"id", "status", "duration"})
in
    Expanded
```
Never paste secret keys into a shared workbook. Treat keys and tokens like passwords.

### Step 5. Compare two data sets

To find IDs that are in list A but not in list B use `=COUNTIF(B:B, A2)=0`, or `XLOOKUP` in newer Excel. To find changed values compare columns side by side with `=A2<>B2`. For big or repeated comparisons use Power Query Merge with Left Anti join.

### Step 6. Know the limits and use code when needed

An .xlsx file is a zipped bundle of XML, so it does not diff well in Git. Keep source data as CSV in version control. Excel has no built-in unit tests and large files slow down. When the job repeats daily or the data is huge, use Python. A short example that reads a sheet from this workbook (run it from this lesson's folder after installing the packages in requirements.txt):
```python
import pandas as pd

tests = pd.read_excel("practice_workbook.xlsx", sheet_name="Tests")
summary = tests.groupby(["Module", "Status"]).size().unstack(fill_value=0)
print(summary)
```

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Pass rate

**Scenario:** What share of tests passed?

```excel
=COUNTIF(Tests!$E$2:$E$31,"Pass")/COUNTA(Tests!$A$2:$A$31)
```
**Result:** `53.3%`  
**What happened:** Passed tests divided by all tests.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Failed tests

**Scenario:** How many tests failed?

```excel
=COUNTIF(Tests!$E$2:$E$31,"Fail")
```
**Result:** `9`  
**What happened:** COUNTIF counts the cells equal to Fail.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Defects logged

**Scenario:** How many defect IDs are on the sheet?

```excel
=COUNTA(Tests!$H$2:$H$31)
```
**Result:** `9`  
**What happened:** COUNTA counts the non-empty defect cells.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Failures in one module

**Scenario:** How many Payment tests failed?

```excel
=COUNTIFS(Tests!$B$2:$B$31,"Payment",Tests!$E$2:$E$31,"Fail")
```
**Result:** `1`  
**What happened:** Two rules: module and status.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. High priority that is not passing

**Scenario:** How many High priority tests are not Pass?

```excel
=COUNTIFS(Tests!$C$2:$C$31,"High",Tests!$E$2:$E$31,"<>Pass")
```
**Result:** `4`  
**What happened:** The operator <> means not equal.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Average duration of a tester

**Scenario:** Average run time for the tester Ira in minutes.

```excel
=AVERAGEIFS(Tests!$F$2:$F$31,Tests!$D$2:$D$31,"Ira")
```
**Result:** `14.8`  
**What happened:** AVERAGEIFS gives the mean for one tester.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Total test time

**Scenario:** How many hours of testing were logged?

```excel
=SUM(Tests!$F$2:$F$31)/60
```
**Result:** `7.7`  
**What happened:** Minutes divided by 60.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Defect rate of a module

**Scenario:** Share of Login tests that failed.

```excel
=COUNTIFS(Tests!$B$2:$B$31,"Login",Tests!$E$2:$E$31,"Fail")/COUNTIF(Tests!$B$2:$B$31,"Login")
```
**Result:** `0.0%`  
**What happened:** Fails divided by tests for the module.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Tests run on one day

**Scenario:** How many tests ran on 10 March 2026?

```excel
=COUNTIF(Tests!$G$2:$G$31,DATE(2026,3,10))
```
**Result:** `1`  
**What happened:** A date is a number, so COUNTIF can match it.  
_Find it in sheet `Demo`, cell `D12`._

### Example 10. ID exists check

**Scenario:** Is test TC-005 in the list?

```excel
=COUNTIF(Tests!$A$2:$A$31,"TC-005")>0
```
**Result:** `TRUE`  
**What happened:** A count above zero means the ID exists.  
_Find it in sheet `Demo`, cell `D13`._

## ⚠️ Common Pitfalls & Performance Tips

- Mixing results in free text ("passed", "OK", "Pass"). Use a validation list.
- Several tests in one row or several bugs in one cell. One row, one record.
- Pasting API keys or passwords into queries and sharing the workbook.
- Using Excel as a database for shared editing without co-authoring. Two people overwrite each other.
- Storing the only copy of important data in a file with no version control.

### 💡 Pro Tips

- Keep a Status dropdown and a Priority dropdown, and colour them. They make reports reliable.
- Use Power Query for imports so the clean-up is repeatable.
- Export a summary as CSV for Git and keep the Excel file for people.
- Use `Ctrl + Shift + L` and filter by Module to focus a triage meeting.
- Move to Python (pandas) when you repeat the same steps daily or the file gets large.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. How would you track test cases in Excel?</b></summary>

A Table with Test ID, module, priority, tester, status, run date and defect ID, with validation lists, conditional formatting and a pivot table or formulas for pass rate and failures by module.

</details>

<details>
<summary><b>Q2. How do you import JSON into Excel?</b></summary>

Data, Get Data, From File, From JSON. Power Query opens the data; expand the list and records, set types and Close and Load.

</details>

<details>
<summary><b>Q3. How can you call a REST API from Excel without code?</b></summary>

Use Power Query, Get Data, From Web, with the API address (and headers if needed). Then expand the JSON into columns and load it.

</details>

<details>
<summary><b>Q4. How do you compare two lists to find missing items?</b></summary>

Use COUNTIF or XLOOKUP in a helper column to flag items that are not found, or Power Query Merge with a Left Anti join.

</details>

<details>
<summary><b>Q5. When should an engineer stop using Excel and write code?</b></summary>

When the process runs repeatedly, the data is large, you need tests and version control, or multiple systems must be integrated.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Tests, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

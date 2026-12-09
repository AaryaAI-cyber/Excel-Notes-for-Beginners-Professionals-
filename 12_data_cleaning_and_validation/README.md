# 12 · Data Cleaning and Data Validation

> Find and fix messy data, then stop bad data at the door with data validation.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Analysts · Researchers · Operations · Finance · Software Engineers |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 11 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of data cleaning: keep a raw copy, inspect, clean, remove duplicates, and add validation to stop new errors.](images/12_cleaning_flow.png)

## 🎯 Objective & Business Use Case

Analysts spend a large part of their time cleaning data. Duplicate customers inflate counts, text dates break timelines, and blank cells hide missing information. Clean data makes every later step (lookups, pivot tables, charts) work. Data validation stops mistakes at the time of entry, which is far cheaper than fixing them later.

**By the end of this module you will be able to:**

- Look before you clean
- Fix text problems
- Fix numbers and dates stored as text
- Handle duplicates and blanks
- Add data validation
- Check the result

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Data cleaning**: finding and fixing errors, duplicates, blanks and inconsistent formats in a data set.
> - **Duplicate**: a row (or value) that appears more than once when it should appear once.
> - **Data validation**: rules on a cell that decide what may be typed there.
> - **Dropdown list**: a data validation rule that lets users pick from a list.
> - **Outlier**: a value far away from the rest, which may be an error or a real surprise.
> - **Text to Columns**: a Data tool that splits one column into several at a delimiter or fixed width.

## 🪜 Step-by-Step Practical Walkthrough

![Contacts sheet with extra spaces and mixed case that need cleaning.](images/12_contacts_grid.png)

_Cities such as ' austin ' and 'Austin' look similar but are not equal._

### Step 1. Look before you clean

Check the shape of the data: any blanks, text in number columns, mixed date styles, extra spaces, odd values. Use filters to scan each column, and `COUNTBLANK`, `COUNTIF` and `LEN` to measure the problem. Keep an untouched copy of the raw data on its own sheet, like keeping the original receipt.

### Step 2. Fix text problems

Remove extra spaces and odd characters with `TRIM` and `CLEAN`. Standardise case with `PROPER`, `UPPER` or `LOWER`. Replace symbols with `SUBSTITUTE` or Find and Replace (`Ctrl + H`). Split combined columns with Text to Columns (Data tab) or Flash Fill (`Ctrl + E`).

![Validation sheet with yellow input cells that have data validation rules.](images/12_validation_grid.png)

### Step 3. Fix numbers and dates stored as text

Signs are left-aligned numbers and a green triangle. Use `VALUE`, Convert to Number, or Text to Columns (Finish) to convert. For text dates like 2024-04-17 build the date with `DATE(LEFT(),MID(),RIGHT())` or use `DATEVALUE`.

### Step 4. Handle duplicates and blanks

Select the table and use Data, Remove Duplicates, choosing the columns that make a row unique. To only mark them, use a helper column `=COUNTIF($A$2:A2,A2)>1` or Conditional Formatting, Duplicate Values. For blanks, use Home, Find & Select, Go To Special, Blanks, then fill or flag them.

### Step 5. Add data validation

Select the cells, then Data, Data Validation. Choose a rule: List, Whole number, Decimal, Date, Text length or Custom formula. Add an input message (a hint) and an error alert (a stop message). Lists can come from a typed list ("North,South") or from a range. Remember: validation does not check data that was pasted in.

### Step 6. Check the result

Re-run the counts: blanks, duplicates, out-of-range values. Use Data, Data Validation, Circle Invalid Data to see old values that break a new rule. Document what you changed so someone else can repeat it.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Raw count vs real count

**Scenario:** How many contacts live in Austin if you count exactly "Austin"?

```excel
=COUNTIF(Contacts!F2:F13,"Austin")
```
**Result:** `1`  
**What happened:** Two Austin cells have hidden spaces, so COUNTIF misses them.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Count after cleaning

**Scenario:** Count Austin after trimming spaces.

```excel
=SUMPRODUCT(--(TRIM(Contacts!F2:F13)="Austin"))
```
**Result:** `3`  
**What happened:** TRIM fixes every cell inside the formula, then SUMPRODUCT counts the matches.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Text amount to number

**Scenario:** Convert $980.50 in Contacts!E3 into a number.

```excel
=VALUE(SUBSTITUTE(SUBSTITUTE(Contacts!E3,"$",""),",",""))
```
**Result:** `980.5`  
**What happened:** Remove the symbols and convert the rest.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Text date to real date

**Scenario:** Convert the text 2024-04-17 in Contacts!D3 into a date.

```excel
=DATE(LEFT(Contacts!D3,4),MID(Contacts!D3,6,2),RIGHT(Contacts!D3,2))
```
**Result:** `2024-04-17`  
**What happened:** LEFT, MID and RIGHT cut out year, month and day. DATE builds a real date.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Emails with stray spaces

**Scenario:** How many emails have extra spaces at the start or end?

```excel
=SUMPRODUCT(--(LEN(Contacts!B2:B13)<>LEN(TRIM(Contacts!B2:B13))))
```
**Result:** `6`  
**What happened:** If the length changes after TRIM, the cell had extra spaces.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Count blanks

**Scenario:** How many tests have no defect ID?

```excel
=COUNTBLANK(Tests!H2:H31)
```
**Result:** `21`  
**What happened:** COUNTBLANK counts empty cells. Only failed tests have a defect ID.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Duplicate flag

**Scenario:** Is the first order ID a repeat of an earlier one?

```excel
=IF(COUNTIF(Sales!$A$2:A2,Sales!A2)>1,"Duplicate","OK")
```
**Result:** `OK`  
**What happened:** The range grows as you copy the formula down, so it only looks at rows above.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Remove hidden line breaks

**Scenario:** Count the characters in a text with a line break after CLEAN.

```excel
=LEN(CLEAN("A"&CHAR(10)&"B"))
```
**Result:** `2`  
**What happened:** CHAR(10) is a line break. CLEAN removes it, leaving two characters.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Out-of-range check

**Scenario:** How many orders have units below 1 or above 15?

```excel
=COUNTIFS(Sales!$G$2:$G$41,"<1")+COUNTIFS(Sales!$G$2:$G$41,">15")
```
**Result:** `0`  
**What happened:** A range check finds values that break a business rule.  
_Find it in sheet `Demo`, cell `D12`._

## ⚠️ Common Pitfalls & Performance Tips

- Cleaning the only copy of the data. Always keep the raw data.
- Using Remove Duplicates on a selection of one column when the rows depend on each other. You break rows apart. Select the whole table.
- Converting numbers stored as text by retyping them. Use VALUE or Text to Columns instead.
- Trusting validation for pasted data. Pasting overwrites validation rules.
- Making dropdown lists from long typed text. Point to a range or a table column so the list is easy to update.

### 💡 Pro Tips

- Do all cleaning in one place (a Cleaned sheet or Power Query) so it can be repeated on next month's file.
- Use Conditional Formatting, Highlight Cells Rules to spot odd values quickly.
- Use `Ctrl + Shift + L` to turn filters on and look at the unique values list of each column.
- Validation messages are teaching moments. Write them in plain language.
- For a dropdown that updates itself, use a table column or a spill range as the list source.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What are the first checks you do on a new data set?</b></summary>

Count rows and columns, look for blanks, duplicates, text in number columns, mixed formats and outliers. I also keep a raw copy and note every change.

</details>

<details>
<summary><b>Q2. How do you remove duplicates without losing data?</b></summary>

Copy the data to a cleaning sheet. Select the whole table, use Data, Remove Duplicates and choose the columns that make a row unique. Or flag them first with COUNTIF.

</details>

<details>
<summary><b>Q3. How do you convert numbers stored as text?</b></summary>

Use Convert to Number, Text to Columns, VALUE, or multiply by 1. For text with symbols, SUBSTITUTE first.

</details>

<details>
<summary><b>Q4. What types of data validation rules exist?</b></summary>

Any value, whole number, decimal, list, date, time, text length and custom formula.

</details>

<details>
<summary><b>Q5. Does data validation stop bad data completely?</b></summary>

No. It checks typed entries but not pasted values. Existing data is not checked either, except by Circle Invalid Data.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Contacts, Tests, Sales, Validation, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

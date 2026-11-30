# 07 · Date and Time Functions

> Calculate ages, due dates, working days, month ends and time gaps with DATE, DATEDIF, EOMONTH, NETWORKDAYS and more.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Analysts · HR · Finance · Operations · Project Managers |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 06 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of the date toolkit: build dates, move them, measure gaps, count working days and show them with formats.](images/07_date_flow.png)

## 🎯 Objective & Business Use Case

Deadlines, invoices, leave, contracts and subscriptions all run on dates. HR needs years of service, finance needs month-end dates, project managers need working days between two milestones, and operations needs delivery dates that skip weekends. Date functions replace error-prone counting on a calendar.

**By the end of this module you will be able to:**

- A date is a number, so you can calculate
- Build and split dates
- Move by months: EDATE and EOMONTH
- Measure the gap: DATEDIF and YEARFRAC
- Skip weekends: NETWORKDAYS and WORKDAY
- Use a fixed date for repeatable reports

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Serial number**: the whole number Excel stores for a date. Time is stored as a fraction of a day.
> - **Volatile function**: a function such as TODAY() or NOW() that recalculates every time Excel recalculates.
> - **Working days**: Monday to Friday, without weekends or listed holidays.
> - **Fiscal year**: a company's accounting year, which may not start in January.
> - **Date unit**: the letter in DATEDIF that says what to count: "Y" years, "M" months, "D" days.
> - **Holiday list**: a range of dates that NETWORKDAYS and WORKDAY skip.

## 🪜 Step-by-Step Practical Walkthrough

![Employees sheet with join dates used for years of service.](images/07_employees_grid.png)

_Join dates (column E) are real dates, so DATEDIF can measure the gap._

### Step 1. A date is a number, so you can calculate

Because Excel counts days, `=B2+30` gives the date 30 days later and `=C2-B2` gives the number of days between two dates. Format the result as a date or as a number depending on what you want to see.

### Step 2. Build and split dates

`DATE(year, month, day)` builds a date from three numbers. `YEAR`, `MONTH` and `DAY` pull the parts out. `TEXT(date,"mmmm")` gives the month name and `TEXT(date,"dddd")` gives the weekday name. `WEEKDAY(date,2)` gives Monday=1 to Sunday=7.

![Demo sheet with the date and time examples and their live results.](images/07_demo_grid.png)

### Step 3. Move by months: EDATE and EOMONTH

`EDATE(date, 3)` moves the same day three months ahead. `EOMONTH(date, 0)` gives the last day of the month and `EOMONTH(date, -1)+1` gives the first day. Finance teams use EOMONTH for month-end reporting.

### Step 4. Measure the gap: DATEDIF and YEARFRAC

`DATEDIF(start, end, "Y")` counts complete years (age, years of service). Use "M" for complete months and "D" for days. It works but does not appear in Excel's function list, so type it by hand. `YEARFRAC` returns the gap as a fraction of a year.

### Step 5. Skip weekends: NETWORKDAYS and WORKDAY

`NETWORKDAYS(start, end, [holidays])` counts working days between two dates. `WORKDAY(start, days, [holidays])` gives the date after a number of working days, like a delivery promise of five working days.

### Step 6. Use a fixed date for repeatable reports

`TODAY()` changes every day, so a report you saved last week shows a different answer today. For reports you must repeat exactly, type the reporting date in one cell and point formulas to it. The examples here use 7 November 2026 as the fixed date.

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Years of service

**Scenario:** How many complete years has the first employee worked as of 7 November 2026?

```excel
=DATEDIF(Employees!E2,DATE(2026,11,7),"Y")
```
**Result:** `5`  
**What happened:** DATEDIF counts complete years between the join date and the fixed date.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Complete months

**Scenario:** How many complete months of service?

```excel
=DATEDIF(Employees!E2,DATE(2026,11,7),"M")
```
**Result:** `63`  
**What happened:** The unit "M" counts complete months.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Month name

**Scenario:** Show the month name of the first order.

```excel
=TEXT(Sales!B2,"mmmm")
```
**Result:** `January`  
**What happened:** The format "mmmm" gives the full month name as text.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Quarter number

**Scenario:** Which quarter is the first order in?

```excel
=ROUNDUP(MONTH(Sales!B2)/3,0)
```
**Result:** `1`  
**What happened:** Months 1 to 3 give 1, months 4 to 6 give 2, and so on.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. End of month

**Scenario:** Find the last day of the month of the first order.

```excel
=EOMONTH(Sales!B2,0)
```
**Result:** `2025-01-31`  
**What happened:** Zero months ahead means the same month. EOMONTH returns its last day.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Two months later

**Scenario:** Payment is due two months after the first order.

```excel
=EDATE(Sales!B2,2)
```
**Result:** `2025-03-04`  
**What happened:** EDATE moves the same day number forward by two months.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Weekday number

**Scenario:** Which day of the week is the first order (Monday = 1)?

```excel
=WEEKDAY(Sales!B2,2)
```
**Result:** `6`  
**What happened:** The second argument 2 makes Monday 1 and Sunday 7. 6 means Saturday.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Working days

**Scenario:** How many working days are there from 2 to 13 November 2026?

```excel
=NETWORKDAYS(DATE(2026,11,2),DATE(2026,11,13))
```
**Result:** `10`  
**What happened:** NETWORKDAYS counts Monday to Friday and includes both end dates.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Delivery date

**Scenario:** An order shipped on Friday 6 November 2026 is promised in 5 working days.

```excel
=WORKDAY(DATE(2026,11,6),5)
```
**Result:** `2026-11-13`  
**What happened:** WORKDAY skips Saturday and Sunday.  
_Find it in sheet `Demo`, cell `D12`._

### Example 10. Year fraction

**Scenario:** What part of a year is 1 January to 1 July 2026?

```excel
=YEARFRAC(DATE(2026,1,1),DATE(2026,7,1))
```
**Result:** `0.5`  
**What happened:** YEARFRAC returns 0.5 with the default 30/360 basis.  
_Find it in sheet `Demo`, cell `D13`._

### Example 11. Hours worked

**Scenario:** A shift runs from 09:15 to 17:30. How many hours?

```excel
=(TIME(17,30,0)-TIME(9,15,0))*24
```
**Result:** `8.25`  
**What happened:** Times are fractions of a day. Subtract and multiply by 24 to get hours.  
_Find it in sheet `Demo`, cell `D14`._

## ⚠️ Common Pitfalls & Performance Tips

- Typing dates as text (like `7th Nov`). Use real dates or build them with DATE.
- Using DATEDIF with the start date after the end date. It returns #NUM!.
- Forgetting that NETWORKDAYS includes both the start and end day.
- Relying on TODAY() in files that must stay fixed. Type the reporting date in a cell.
- Mixing up the date formats of different countries (day-first and month-first).

### 💡 Pro Tips

- Keep a holiday list in a named range called Holidays and use it in every NETWORKDAYS and WORKDAY formula.
- To get the first day of the month use `=EOMONTH(A2,-1)+1`.
- `=A2-TODAY()` gives days remaining until a deadline. Add conditional formatting to turn it red when it is below 7.
- Format a time difference as `[h]:mm` so totals above 24 hours display correctly.
- Press `Ctrl + ;` for today's date as a fixed value (it does not change tomorrow).

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. How does Excel store dates and times?</b></summary>

Dates are whole numbers counting days. Times are fractions of a day (0.5 is noon). That is why you can add, subtract and compare them.

</details>

<details>
<summary><b>Q2. How do you calculate someone's age in complete years?</b></summary>

=DATEDIF(birth_date, reference_date, "Y"). Use TODAY() as the reference date only when you really want the age today.

</details>

<details>
<summary><b>Q3. What is the difference between EDATE and EOMONTH?</b></summary>

EDATE keeps the same day number and moves by months. EOMONTH returns the last day of the month you land on.

</details>

<details>
<summary><b>Q4. How do you find the due date that skips weekends and holidays?</b></summary>

=WORKDAY(start_date, days, holidays) where holidays is a range of dates.

</details>

<details>
<summary><b>Q5. Why is TODAY() called volatile?</b></summary>

It recalculates every time the workbook calculates, so results change daily and many volatile functions can slow big files.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Sales, Employees, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

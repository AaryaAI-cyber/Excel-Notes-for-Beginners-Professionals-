# 06 · Text Functions: Clean, Split and Join Text

> Clean messy names, split emails and join text with LEFT, MID, FIND, TRIM, SUBSTITUTE and TEXTJOIN.

| | |
|---|---|
| **Level** | 🟢 Beginner |
| **Best for** | Students · Analysts · HR · Marketing · Researchers |
| **Excel version** | Excel 2019 or later |
| **Time to complete** | 45–60 minutes |
| **Prerequisite** | Module 05 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of cleaning text: look at the data, clean it, locate the separator, cut out the part you need, and join parts back.](images/06_text_flow.png)

## 🎯 Objective & Business Use Case

Data from forms, exports and other systems is messy: extra spaces, ALL CAPS, phone numbers in five styles, full names in one cell. Marketing needs first names for emails, HR needs clean employee IDs, finance needs amounts without currency symbols. Text functions turn untidy data into data you can trust.

**By the end of this module you will be able to:**

- See what is really in the cell
- Clean first: TRIM, CLEAN and case
- Cut text out: LEFT, RIGHT and MID
- Find the cut point: FIND and SEARCH
- Replace and rebuild: SUBSTITUTE and REPLACE
- Join text: & and TEXTJOIN

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **String**: another word for text, a chain of characters.
> - **Character**: one letter, digit, space or symbol.
> - **Concatenate**: to join pieces of text into one (with & or TEXTJOIN).
> - **Delimiter**: a character that separates parts of a text, such as the @ in an email or a comma.
> - **Wildcard**: a stand-in character: ? is any one character and * is any number of characters.
> - **Case-sensitive**: treats "A" and "a" as different.

## 🪜 Step-by-Step Practical Walkthrough

![Contacts sheet with messy names, emails and phone numbers to clean.](images/06_contacts_grid.png)

_Messy data: extra spaces, mixed case and different phone styles._

### Step 1. See what is really in the cell

Think of text like a row of beads. `LEN` counts the beads. Hidden extra spaces count too, which is why two names that look the same do not match. `LEN(A2)-LEN(TRIM(A2))` tells you how many extra spaces there are.

### Step 2. Clean first: TRIM, CLEAN and case

`TRIM` removes extra spaces (it keeps one space between words). `CLEAN` removes invisible control characters from imported data. `UPPER`, `LOWER` and `PROPER` change the case. A very common recipe is `=PROPER(TRIM(A2))`.

![Demo sheet showing the cleaned name and email formulas and their results.](images/06_demo_grid.png)

### Step 3. Cut text out: LEFT, RIGHT and MID

`LEFT(text, n)` takes the first n characters, `RIGHT` takes the last n, and `MID(text, start, n)` takes n characters from a starting position. Think of cutting a slice from a loaf: you tell Excel where to start and how thick to cut.

### Step 4. Find the cut point: FIND and SEARCH

`FIND("@", text)` tells you the position of the @ so you know where to cut. `FIND` is case-sensitive. `SEARCH` is not case-sensitive and allows wildcards. Combine them: first name is `=LEFT(A2,FIND(" ",A2)-1)`.

### Step 5. Replace and rebuild: SUBSTITUTE and REPLACE

`SUBSTITUTE(text, old, new)` swaps matching text anywhere (remove a symbol by swapping it for ""). `REPLACE(text, start, n, new)` swaps by position. Use SUBSTITUTE for cleaning phone numbers and symbols.

### Step 6. Join text: & and TEXTJOIN

The `&` operator glues pieces together: `=A2&" "&B2`. `TEXTJOIN(", ",TRUE,A2:A6)` joins a whole range with a separator and skips blanks (Excel 2019 and later). Newer Microsoft 365 functions `TEXTSPLIT`, `TEXTBEFORE` and `TEXTAFTER` split text in one step (see topic 10).

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Clean a name

**Scenario:** Turn the messy name in Contacts!A2 into a proper name.

```excel
=PROPER(TRIM(Contacts!A2))
```
**Result:** `Priya Sharma`  
**What happened:** TRIM removes the extra spaces and PROPER capitalises each word.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. First name

**Scenario:** Take the first name from Contacts!A3 (it has a double space inside).

```excel
=PROPER(LEFT(TRIM(Contacts!A3),FIND(" ",TRIM(Contacts!A3))-1))
```
**Result:** `Rahul`  
**What happened:** FIND gives the position of the first space. LEFT takes everything before it.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. Last name

**Scenario:** Take the last name from Contacts!A2.

```excel
=PROPER(MID(TRIM(Contacts!A2),FIND(" ",TRIM(Contacts!A2))+1,50))
```
**Result:** `Sharma`  
**What happened:** MID starts one character after the space and takes up to 50 characters.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Clean email

**Scenario:** Make the email in Contacts!B2 lower case with no spaces.

```excel
=LOWER(TRIM(Contacts!B2))
```
**Result:** `priya.sharma@example.com`  
**What happened:** TRIM and LOWER together make emails consistent for matching.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Email domain

**Scenario:** Find the domain of the email in Contacts!B2.

```excel
=MID(LOWER(TRIM(Contacts!B2)),FIND("@",TRIM(Contacts!B2))+1,50)
```
**Result:** `example.com`  
**What happened:** FIND locates the @ and MID returns everything after it.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Phone digits only

**Scenario:** Remove brackets, spaces and dashes from Contacts!C2.

```excel
=SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(Contacts!C2,"(",""),")","")," ",""),"-","")
```
**Result:** `5550102299`  
**What happened:** Each SUBSTITUTE removes one symbol by swapping it for nothing.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Count extra spaces

**Scenario:** How many extra spaces are hiding in Contacts!A2?

```excel
=LEN(Contacts!A2)-LEN(TRIM(Contacts!A2))
```
**Result:** `3`  
**What happened:** LEN counts all characters. TRIM removes the extras. The difference is the number of extra spaces.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Case-sensitive FIND

**Scenario:** Look for "sharma" (lower case) in Contacts!A2, which holds SHARMA.

```excel
=IFERROR(FIND("sharma",Contacts!A2),"not found")
```
**Result:** `not found`  
**What happened:** FIND is case-sensitive, so it fails and IFERROR shows a friendly message.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. SEARCH ignores case

**Scenario:** Same search with SEARCH.

```excel
=SEARCH("sharma",Contacts!A2)
```
**Result:** `9`  
**What happened:** SEARCH ignores case and returns the starting position (the cell starts with two spaces and the word priya).  
_Find it in sheet `Demo`, cell `D12`._

### Example 10. Build an employee code

**Scenario:** Join the first 3 letters of the department with the employee ID.

```excel
=UPPER(LEFT(Employees!C2,3))&"-"&Employees!A2
```
**Result:** `SAL-E101`  
**What happened:** LEFT takes 3 letters, UPPER capitalises them and & glues the parts together.  
_Find it in sheet `Demo`, cell `D13`._

### Example 11. Join a list

**Scenario:** List the first four employee names in one cell.

```excel
=TEXTJOIN(", ",TRUE,Employees!B2:B5)
```
**Result:** `Priya Shah, Rahul Rao, Sara Khan, Liam Ford`  
**What happened:** TEXTJOIN puts a comma and space between each name.  
_Find it in sheet `Demo`, cell `D14`._

## ⚠️ Common Pitfalls & Performance Tips

- Forgetting that functions return text. `=LEFT("2026",2)` returns the text "20", not the number 20. Wrap in VALUE when you need a number.
- Cutting with a fixed length when the data varies (`LEFT(A2,5)`). Use FIND to locate the separator instead.
- Not cleaning with TRIM first. A trailing space makes lookups fail.
- Using FIND when the case may differ. Use SEARCH instead.
- Typing the delimiter wrongly. A comma followed by a space is a different delimiter from a comma alone.

### 💡 Pro Tips

- Build text formulas in small steps in helper columns (clean, find, cut) and then combine them into one formula.
- When you are done, copy the results and use Paste Special, Values so you can delete the original messy column.
- Flash Fill (`Ctrl + E`) can split and join simple patterns with no formula at all.
- Use `Ctrl + H` (Find and Replace) for one-off clean-ups and SUBSTITUTE for repeatable ones.
- The wildcard `*` works in SEARCH, SUMIF and COUNTIF but not in FIND.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2019 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ❌ | ✅ | ✅ | ✅ | ✅ |

Every function here except TEXTJOIN and CONCAT works in Excel 2016. In 2016, join text with the & operator instead. The newer TEXTBEFORE, TEXTAFTER and TEXTSPLIT (Microsoft 365 and Excel 2024) are covered in topic 10.

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. What is the difference between FIND and SEARCH?</b></summary>

FIND is case-sensitive and does not allow wildcards. SEARCH ignores case and allows ? and * wildcards. Both return the starting position of the text.

</details>

<details>
<summary><b>Q2. How do you split a full name into first and last name with older functions?</b></summary>

First name: =LEFT(A2,FIND(" ",A2)-1). Last name: =MID(A2,FIND(" ",A2)+1,100). Clean with TRIM first.

</details>

<details>
<summary><b>Q3. What does TRIM do and why does it matter?</b></summary>

It removes leading and trailing spaces and reduces repeated inner spaces to one. Hidden spaces make lookups and comparisons fail.

</details>

<details>
<summary><b>Q4. How do you remove all dashes from a phone number?</b></summary>

=SUBSTITUTE(A2,"-",""). Nest more SUBSTITUTE functions to remove other symbols.

</details>

<details>
<summary><b>Q5. How is TEXTJOIN better than the & operator?</b></summary>

It joins a whole range with one separator, can skip empty cells and is much shorter when you have many items. It needs Excel 2019 or later.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Contacts, Employees, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

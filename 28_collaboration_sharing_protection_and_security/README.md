# 28 · Collaboration, Sharing, Protection and Security

> Work on one workbook together, share it safely, and protect formulas and sensitive data.

| | |
|---|---|
| **Level** | 🟡 Intermediate |
| **Best for** | Managers · Finance · HR · Analysts · Team Leads |
| **Excel version** | Excel 2016 or later |
| **Time to complete** | 60–90 minutes |
| **Prerequisite** | Module 27 (recommended) |
| **Files** | [Notes](README.md) · [Practice workbook](practice_workbook.xlsx) · [Exercises and solutions](exercises_and_solutions.md) |

![Flow diagram of sharing safely: clean data, lock formulas, encrypt if needed, share with specific people and track versions.](images/28_share_flow.png)

## 🎯 Objective & Business Use Case

A workbook is rarely used by one person. Finance sends a model to the CEO, HR shares a headcount list, and a team edits the same budget. Without good habits, people overwrite each other, formulas get broken and private data leaks. A few features and rules prevent most of these problems.

**By the end of this module you will be able to:**

- Co-author in real time
- Comment instead of emailing
- Lock formulas, leave inputs open
- Protect the structure and the file
- Share safely
- Understand the risks

## 📖 Core Concepts, Syntax & Jargon Buster

> **New words in this lesson**
>
> - **Co-authoring**: several people editing the same workbook at the same time.
> - **AutoSave**: saving changes automatically for files stored in OneDrive or SharePoint.
> - **Comment and note**: a comment is a threaded conversation on a cell. A note is a simple sticky note.
> - **Locked cell**: a cell that cannot be changed while the sheet is protected.
> - **Encryption**: scrambling the file so it needs a password to open.
> - **Sensitivity label**: a tag such as Confidential that an organisation applies to files to control sharing.

## 🪜 Step-by-Step Practical Walkthrough

![Protected sheet where the yellow input cells are unlocked and the revenue formula is locked.](images/28_protected_grid.png)

_Yellow cells can be edited. B7 holds a locked formula._

### Step 1. Co-author in real time

Save the workbook to OneDrive or SharePoint, then choose Share (top right) and pick the people and permission (can edit or can view). Several people can edit at once and AutoSave keeps the file current. You see coloured cursors where others are working. For heavy models agree who edits which sheet.

### Step 2. Comment instead of emailing

Right-click a cell and choose New Comment to start a threaded conversation. Use `@name` to mention a colleague, who gets an email. Resolve a thread when it is done. Notes (Shift + F2) are plain sticky notes that are good for documenting a cell. Version History (File, Info, Version History) shows earlier versions so you can restore one.

![Demo sheet with audit and masking formulas for sharing safely.](images/28_demo_grid.png)

### Step 3. Lock formulas, leave inputs open

By default every cell is locked, but locking does nothing until the sheet is protected. Select the input cells, Format Cells, Protection tab, untick Locked. Then Review, Protect Sheet and choose what users may do. Now people can change the inputs and cannot overwrite the formulas. The Protected sheet in this workbook is set up this way.

### Step 4. Protect the structure and the file

Review, Protect Workbook stops people adding, deleting or moving sheets. To require a password to open the file use File, Info, Protect Workbook, Encrypt with Password. If you forget the password the file cannot be recovered. Sheet and workbook protection passwords only prevent accidents. They are not strong security.

### Step 5. Share safely

Send a link with specific people and the lowest permission they need instead of "anyone with the link". Check for hidden sheets, hidden rows, comments and personal details with File, Info, Check for Issues, Inspect Document. Remove personal data you do not need, for example names or IDs. Before emailing a model, consider sending a PDF or values only copy.

### Step 6. Understand the risks

Do not store passwords or secret keys in cells. Be careful with external links and macros from unknown sources. Follow your organisation's rules for personal data (such as employee records) and use sensitivity labels if available. Keep backups and version history, and name files clearly (Budget_2027_v3).

## 🧪 Real-World Scenarios & Worked Examples

All examples use the fictional data in [practice_workbook.xlsx](practice_workbook.xlsx). The sheet name and cell are shown so you can find each one.

### Example 1. Is it a formula?

**Scenario:** Is Sales!J2 a formula cell?

```excel
=ISFORMULA(Sales!J2)
```
**Result:** `TRUE`  
**What happened:** ISFORMULA tells you whether a cell holds a formula, useful when you audit a model.  
_Find it in sheet `Demo`, cell `D4`._

### Example 2. Is it a typed value?

**Scenario:** Is Sales!G2 a formula cell?

```excel
=ISFORMULA(Sales!G2)
```
**Result:** `FALSE`  
**What happened:** G2 is a typed value (units), so FALSE.  
_Find it in sheet `Demo`, cell `D5`._

### Example 3. How many formulas are in a column?

**Scenario:** Count the formula cells in the Revenue column.

```excel
=SUMPRODUCT(--ISFORMULA(Sales!J2:J41))
```
**Result:** `40`  
**What happened:** All 40 revenue cells are formulas that should be protected.  
_Find it in sheet `Demo`, cell `D6`._

### Example 4. Mask an ID

**Scenario:** Show the first letter of an employee ID and hide the rest.

```excel
=LEFT(Employees!A2,1)&REPT("*",LEN(Employees!A2)-1)
```
**Result:** `E***`  
**What happened:** Masking lets you share a list without exposing IDs.  
_Find it in sheet `Demo`, cell `D7`._

### Example 5. Initials instead of names

**Scenario:** Show an employee as initials.

```excel
=LEFT(Employees!B2,1)&"."&MID(Employees!B2,FIND(" ",Employees!B2)+1,1)&"."
```
**Result:** `P.S.`  
**What happened:** Initials hide the full name in a shared report.  
_Find it in sheet `Demo`, cell `D8`._

### Example 6. Salary band instead of salary

**Scenario:** Show a band instead of the exact salary.

```excel
=TEXT(ROUNDDOWN(Employees!F2,-4),"#,##0")&"+"
```
**Result:** `70,000+`  
**What happened:** Rounding down to the nearest 10,000 hides the exact pay.  
_Find it in sheet `Demo`, cell `D9`._

### Example 7. Locked formula result

**Scenario:** The revenue formula on the Protected sheet (10 units, price 50, 10 percent discount).

```excel
=Protected!B7
```
**Result:** `450`  
**What happened:** The formula cell is locked, the three inputs are unlocked.  
_Find it in sheet `Demo`, cell `D10`._

### Example 8. Is the cell locked?

**Scenario:** Is the input cell Protected!B3 locked?

```excel
=CELL("protect",Protected!B3)
```
**Result:** `0`  
**What happened:** CELL returns 1 for a locked cell and 0 for an unlocked cell. B3 is unlocked.  
_Find it in sheet `Demo`, cell `D11`._

### Example 9. Is the formula cell locked?

**Scenario:** Is Protected!B7 locked?

```excel
=CELL("protect",Protected!B7)
```
**Result:** `1`  
**What happened:** The formula cell is locked, so the answer is 1.  
_Find it in sheet `Demo`, cell `D12`._

## ⚠️ Common Pitfalls & Performance Tips

- Protecting the sheet without unlocking the input cells first. Nobody can type anything.
- Relying on sheet protection as security. Passwords on sheets are easy to remove.
- Emailing different versions (final, final2, final_FINAL). Use one shared file and version history.
- Sharing a workbook with hidden sheets full of personal data.
- Giving everyone edit rights. Use view-only for readers.

### 💡 Pro Tips

- Use `Ctrl + 1`, Protection tab, to lock or unlock cells and hide formulas.
- Use Allow Edit Ranges (Review tab) to let named people edit certain cells.
- Put a README or Notes sheet in every shared workbook with purpose, owner and last update.
- Use Track Changes through version history, or comments. The old Shared Workbook feature is retired.
- Before you share a link, open it in a private window to see what an outsider would see.

## 🧰 Excel Version & Compatibility

**Minimum:** Excel 2016 or later

| Excel 2016 | Excel 2019 | Excel 2021 | Excel 2024 | Microsoft 365 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅ | ✅ |

Real-time co-authoring needs the file on OneDrive or SharePoint and a Microsoft 365 subscription or a recent Excel version. Threaded comments need Microsoft 365. Older Excel versions show them as notes. Sensitivity labels need a Microsoft 365 organisation that has turned them on.

## 🎤 Interview Questions with Solutions

<details>
<summary><b>Q1. How do you let people edit inputs but not formulas?</b></summary>

Unlock the input cells (Format Cells, Protection), then protect the sheet (Review, Protect Sheet). Locked cells with formulas cannot be changed.

</details>

<details>
<summary><b>Q2. Is sheet protection secure?</b></summary>

No. It prevents accidental changes. Real protection comes from file encryption, access permissions and keeping sensitive data out of the file.

</details>

<details>
<summary><b>Q3. How does co-authoring work in Excel?</b></summary>

Save the file in OneDrive or SharePoint, share it, and several people edit it at the same time with AutoSave. Changes appear for everyone almost immediately.

</details>

<details>
<summary><b>Q4. How can you remove hidden personal information before sharing?</b></summary>

Use Inspect Document (File, Info, Check for Issues) to find comments, hidden sheets, personal properties and external links, then remove them.

</details>

<details>
<summary><b>Q5. What should you do if you forget a workbook's open password?</b></summary>

Nothing can be recovered if the file is properly encrypted. That is why you keep a copy of the password in a trusted password manager.

</details>

## 🏋️ Practice Exercises with Solutions

- Do the exercises: [exercises_and_solutions.md](exercises_and_solutions.md)
- Open the workbook: [practice_workbook.xlsx](practice_workbook.xlsx) (sheets: ReadMe, Employees, Sales, Protected, Demo, Exercises, Solutions)

---
[📚 Course index](../README.md) · [🧠 Interview questions](../INTERVIEW_QUESTIONS.md) · [⚡ Cheat sheet](../CHEATSHEET.md)

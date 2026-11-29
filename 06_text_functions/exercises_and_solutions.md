# 🏋️ Exercises and Solutions · 06 Text Functions: Clean, Split and Join Text

Try each task yourself first. Open [practice_workbook.xlsx](practice_workbook.xlsx), use the data sheets, and type your answer in the yellow cells of the `Exercises` sheet. Then open the solution here (or the `Solutions` sheet).

| # | Level | Task |
|---|---|---|
| 1 | 🟢 Easy | Make the city in Contacts!F2 upper case with no extra spaces. |
| 2 | 🟢 Easy | How many characters are in the cleaned name in Contacts!A3? |
| 3 | 🟢 Easy | Show the name in Contacts!A5 as a proper name. |
| 4 | 🟡 Medium | Show only the part of the email in Contacts!B2 before the @, in lower case. |
| 5 | 🟡 Medium | Build the initials of the person in Contacts!A2 (for example AB). |
| 6 | 🟡 Medium | Join the first three employee names with a slash between them. |
| 7 | 🔴 Hard | Show only the last 4 digits of the phone number in Contacts!C2 after removing brackets, spaces and dashes. |
| 8 | 🔴 Hard | Count how many words are in the cleaned name in Contacts!A3. |

## Exercise 1 · 🟢 Easy

**Task:** Make the city in Contacts!F2 upper case with no extra spaces.

<details>
<summary>Show solution</summary>

```excel
=UPPER(TRIM(Contacts!F2))
```
**Result:** `AUSTIN`

**Explanation:** Nest TRIM inside UPPER.

</details>

## Exercise 2 · 🟢 Easy

**Task:** How many characters are in the cleaned name in Contacts!A3?

<details>
<summary>Show solution</summary>

```excel
=LEN(TRIM(Contacts!A3))
```
**Result:** `9`

**Explanation:** Clean it with TRIM first, then count with LEN.

</details>

## Exercise 3 · 🟢 Easy

**Task:** Show the name in Contacts!A5 as a proper name.

<details>
<summary>Show solution</summary>

```excel
=PROPER(TRIM(Contacts!A5))
```
**Result:** `Liam Ford`

**Explanation:** TRIM then PROPER.

</details>

## Exercise 4 · 🟡 Medium

**Task:** Show only the part of the email in Contacts!B2 before the @, in lower case.

<details>
<summary>Show solution</summary>

```excel
=LOWER(LEFT(TRIM(Contacts!B2),FIND("@",TRIM(Contacts!B2))-1))
```
**Result:** `priya.sharma`

**Explanation:** FIND the @, LEFT up to one character before it, then LOWER.

</details>

## Exercise 5 · 🟡 Medium

**Task:** Build the initials of the person in Contacts!A2 (for example AB).

<details>
<summary>Show solution</summary>

```excel
=UPPER(LEFT(TRIM(Contacts!A2),1)&MID(TRIM(Contacts!A2),FIND(" ",TRIM(Contacts!A2))+1,1))
```
**Result:** `PS`

**Explanation:** Take the first letter of the cleaned name and the first letter after the space.

</details>

## Exercise 6 · 🟡 Medium

**Task:** Join the first three employee names with a slash between them.

<details>
<summary>Show solution</summary>

```excel
=TEXTJOIN(" / ",TRUE,Employees!B2:B4)
```
**Result:** `Priya Shah / Rahul Rao / Sara Khan`

**Explanation:** TEXTJOIN with " / " as the delimiter.

</details>

## Exercise 7 · 🔴 Hard

**Task:** Show only the last 4 digits of the phone number in Contacts!C2 after removing brackets, spaces and dashes.

<details>
<summary>Show solution</summary>

```excel
=RIGHT(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(Contacts!C2,"(",""),")","")," ",""),"-",""),4)
```
**Result:** `2299`

**Explanation:** Clean with nested SUBSTITUTE, then take RIGHT 4.

</details>

## Exercise 8 · 🔴 Hard

**Task:** Count how many words are in the cleaned name in Contacts!A3.

<details>
<summary>Show solution</summary>

```excel
=LEN(TRIM(Contacts!A3))-LEN(SUBSTITUTE(TRIM(Contacts!A3)," ",""))+1
```
**Result:** `2`

**Explanation:** Count the spaces (length minus length without spaces) and add 1.

</details>

---
[⬅️ Back to the notes](README.md)

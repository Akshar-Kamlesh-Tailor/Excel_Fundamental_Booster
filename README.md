# 📊 PR 1: Fundamental Booster

> An Excel practical covering lookups, text, date, math and dynamic range functions across three datasets: **students**, **sales** and **employees**.

![Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Records](https://img.shields.io/badge/Records-60-blue?style=for-the-badge)
![Sheets](https://img.shields.io/badge/Sheets-4-orange?style=for-the-badge)

---

## 📑 Table of Contents

- [Overview](#-overview)
- [Workbook Structure](#-workbook-structure)
- [Project Flow](#-project-flow)
- [Student Grades](#-student-grades)
- [Sales Data](#-sales-data)
- [Employee Data](#-employee-data)
- [Function Reference](#-function-reference)
- [How to Use](#-how-to-use)
- [Skills Demonstrated](#-skills-demonstrated)

---

## 🎯 Overview

This project applies core Excel functions to practical tasks: grading students, calculating discounts, searching records and summarising salaries.

## 🗂 Workbook Structure

| Sheet | Description | Records |
|---|---|---|
| 📋 `Project Instructions` | Task list for the practical | – |
| 🎓 `Students Grade` | Marks, grades, names and ages | 20 |
| 💰 `Sales Data` | Product sales, discounts and lookups | 20 |
| 👥 `Employee Data` | Departments, salaries and joining dates | 20 |

## 🔄 Project Flow

```mermaid
flowchart TD
    A[📁 PR__1_Fundamental_Booster.xlsx] --> B[🎓 Students Grade]
    A --> C[💰 Sales Data]
    A --> D[👥 Employee Data]
    B --> B1[Totals, grades, averages]
    B --> B2[Text and age functions]
    B --> B3[VLOOKUP and FILTER]
    C --> C1[Discount calculation]
    C --> C2[Region x Product matrix]
    C --> C3[Lookups, OFFSET, INDIRECT]
    D --> D1[INDEX MATCH and XLOOKUP]
    D --> D2[Average salary by department]
```

---

## 🎓 Student Grades

![Student data](Screenshots/Screenshot-1.png)
![Student analysis](Screenshots/Screenshot-2.png)

### 🏅 Grading Logic

```mermaid
flowchart LR
    T[Total marks] --> Q1{Total > 200?}
    Q1 -- Yes --> A[🟢 Grade A]
    Q1 -- No --> Q2{Total > 150?}
    Q2 -- Yes --> B[🟡 Grade B]
    Q2 -- No --> C[🔴 Grade C]
```

| Task | Formula |
|---|---|
| Total | `=SUM($C2:$E2)` |
| Grade | `=IF($G2 > 200, "A", IF($G2 > 150, "B","C"))` |
| Maths and Science above 80 | `=IF(AND($C2 > 80, $D2 > 80), "YES", "NO")` |
| Average | `=AVERAGE($C2:$E2)` |
| First name | `=LEFT($B2,FIND(" ",$B2)-1)` |
| Upper case | `=UPPER($B2)` |
| Lower case | `=LOWER($B2)` |
| Age | `=DATEDIF($I2,TODAY(),"Y")` |
| Count: Maths and Science above 80 | `=COUNTIF($J2:$J21, "YES")` |
| Count: Maths above 50 | `=COUNTIF($C2:$C21,">"&50)` |
| Count: Average above 60 | `=COUNTIF($K2:$K21, ">"&60)` |
| VLOOKUP: Name | `=VLOOKUP($B$29,Student_Academic_Grades[],2,)` |
| VLOOKUP: Grade | `=VLOOKUP($B$29,Student_Academic_Grades[],8,)` |
| Top performers (average above 80) | `=FILTER($A$2:$E$21,$K$2:$K$21>80)` |

### 📈 Key Results

- ✅ **3** students scored above 80 in both Maths and Science
- ✅ **19** students scored above 50 in Maths
- ✅ **16** students have an average above 60
- 🏆 Top performers: **Neha Shah** and **Yash Mehta**

---

## 💰 Sales Data

![Sales data](Screenshots/Screenshot-3.png)
![Sales matrix and lookups](Screenshots/Screenshot-4.png)
![Advanced lookups](Screenshots/Screenshot-5.png)

### 🏷 Discount Logic

```mermaid
flowchart LR
    S[Sale amount] --> Q1{Above ₹20,000?}
    Q1 -- Yes --> D1[10% discount]
    Q1 -- No --> Q2{Above ₹10,000?}
    Q2 -- Yes --> D2[5% discount]
    Q2 -- No --> D3[No discount]
```

| Task | Formula |
|---|---|
| Discount % | `=IF($E2>20000, 10%, IF($E2>10000, 5%, 0%))` |
| Discounted price | `=$E2-($E2 * $H2)` |
| Eligible for discount | `=IF(OR($H2 = 10%, $H2 = 5%), "YES", "NO")` |
| 3-row rolling total | `=IF(ROW()-ROW($I$2)<2,"-",SUM(OFFSET(I2,-2,0,3,1)))` |
| Region x Product total | `=SUMIFS($I2:$I21, $B2:$B21, B$29, $C2:$C21, $A30)` |
| VLOOKUP: Product name | `=VLOOKUP($B$36, {$G$2:$G$21, $B$2:$B$21}, 2, FALSE)` |
| VLOOKUP: Product price | `=CEILING(VLOOKUP($B$36,{$G2:$G21, $I2:$I21},2,False),1)` |
| INDEX and MATCH: Sale by person and month | `=ROUND(INDEX($I$2:$I$21, MATCH(1, ($D$2:$D$21=$B$41) * (TEXT($F$2:$F$21, "mm/yyyy")=TEXT($B$42, "mm/yyyy")), 0)),5)` |
| XLOOKUP: Product | `=XLOOKUP($B$46, $A$2:$A$21,$B$2:$B$21)` |
| XLOOKUP: Salesperson | `=XLOOKUP($B$46, $A$2:$A$21,$D$2:$D$21)` |
| XLOOKUP: Region | `=XLOOKUP($B$46, $A$2:$A$21,$C$2:$C$21)` |
| XLOOKUP: Discounted price | `=XLOOKUP($B$46, $A$2:$A$21,$I$2:$I$21)` |
| XMATCH: Product position | `=XMATCH($B$53,$B2:$B21,0,1)` |
| INDIRECT: Total | `=SUM(INDIRECT("E"&$B$57&":E"&$B$58))` |
| INDIRECT: Discounted total | `=FLOOR(SUM(INDIRECT("I"&$B$57&":I"&$B$58)),1)` |

### 📈 Key Results

- 💵 Total sales: **₹507,725**
- 🧾 Total after discounts: **₹463,848**

---

## 👥 Employee Data

![Employee directory](Screenshots/Screenshot-6.png)
![Employee analysis](Screenshots/Screenshot-7.png)

### 🔍 Lookup Flow

```mermaid
flowchart LR
    I[⌨️ Enter Employee ID] --> M[🔎 Search ID column]
    M --> N[Name]
    M --> D[Department]
    M --> S[Salary]
```

| Method | Formula |
|---|---|
| INDEX and MATCH: Name | `=INDEX($B$2:$B$21,MATCH($B$24,$A$2:$A$21,0))` |
| INDEX and MATCH: Department | `=INDEX($C$2:$C$21,MATCH($B$24,$A$2:$A$21,0))` |
| INDEX and MATCH: Salary | `=INDEX($D$2:$D$21,MATCH($B$24,$A$2:$A$21,0))` |
| XLOOKUP: Name | `=XLOOKUP($B$30,$A$2:$A$21,$B$2:$B$21,0,0)` |
| XLOOKUP: Department | `=XLOOKUP($B$30,$A$2:$A$21,$C$2:$C$21,0,0)` |
| XLOOKUP: Salary | `=XLOOKUP($B$30,$A$2:$A$21,$D$2:$D$21,0,0)` |

### 🏢 Average Salary by Department

| Department | Average Salary | Rounding Used |
|---|---|---|
| 💻 IT | ₹86,241 | `ROUND` |
| 💼 Finance | ₹80,953 | `CEILING` |
| 🧑‍🤝‍🧑 HR | ₹69,618 | `FLOOR` |
| 📣 Marketing | ₹84,055.67 | None |

| Department | Formula |
|---|---|
| IT | `=ROUND(AVERAGEIF($C$2:$C$21, "=IT",$D$2:$D$21),0)` |
| Finance | `=CEILING(AVERAGEIF($C$2:$C$21, "=Finance",$D$2:$D$21),1)` |
| HR | `=FLOOR(AVERAGEIF($C$2:$C$21, "=HR",$D$2:$D$21),1)` |
| Marketing | `=AVERAGEIF($C$2:$C$21, "=Marketing",$D$2:$D$21)` |

---

## 🧰 Function Reference

| Category | Functions |
|---|---|
| 🔎 Lookup | `VLOOKUP`, `INDEX`, `MATCH`, `XLOOKUP`, `XMATCH` |
| 🔤 Text | `LEFT`, `FIND`, `UPPER`, `LOWER`, `TEXT` |
| 🧮 Math and aggregation | `SUM`, `AVERAGE`, `COUNTIF`, `SUMIFS`, `AVERAGEIF`, `ROUND`, `CEILING`, `FLOOR` |
| 🧠 Logical | `IF`, `AND`, `OR` |
| 📅 Date | `DATEDIF`, `TODAY` |
| ⚡ Dynamic | `FILTER`, `OFFSET`, `INDIRECT` |

## 🚀 How to Use

1. Download or clone this repository.
2. Open `PR__1_Fundamental_Booster.xlsx` in **Microsoft Excel 365** or **Excel 2021+** (needed for `XLOOKUP`, `XMATCH` and `FILTER`).
3. Change the input cells (Student ID, Product Code, Sales ID, Employee ID) to see the results update.

> ℹ️ The workbook was exported from Google Sheets, so the `FILTER` result may appear as fixed values in Excel. Re-enter the formula above in cell `A35` to make it live.

## 📁 Repository Structure

```
📦 PR-1-Fundamental-Booster
 ┣ 📊 PR__1_Fundamental_Booster.xlsx
 ┣ 📂 Screenshots
 ┃ ┗ 🖼 Screenshot-1.png … Screenshot-7.png
 ┗ 📄 README.md
```

## 🎓 Skills Demonstrated

`Data Analysis` · `Lookup Functions` · `Conditional Logic` · `Data Cleaning with Text Functions` · `Dynamic Ranges`

---

⭐ **If you found this project helpful, consider giving it a star!**

# 🔎 Practice-Excel-Advanced-Lookup-Reference-Formulas

This repository is my hands-on practice collection for **Advanced Lookup & Reference Formulas in Excel**. It is Part 5 of my Excel learning series, where I practice finding and fetching data from large tables using `VLOOKUP`, `MATCH` and `INDEX`. I am learning Data Analytics (target role: MIS Executive / Junior Data Analyst), and lookup formulas are used in almost every MIS report to pull data from one table into another.

## 🖼️ Preview

![Excel Preview](excel-5-preview.png)

*The image above shows the sheet `5.8 - Assignment on Vlookup`: marks of 16 students converted into a Grade (approximate match) and then into Performance (exact match) using two lookup tables.*

## 📁 File

| Detail | Info |
|---|---|
| File name | `Advanced Lookup Reference Formulas.xlsx` |
| File link | [View / download the file](https://github.com/Ajayv867/Practice-Excel-Advanced-Lookup-Reference-Formulas-/blob/7fb8d798fe586456012174c2d449e91c9b0db049/Advanced%20Lookup%20Reference%20Formulas.xlsx) |
| Total sheets | 11 |
| Named ranges | `Sales_data`, `Source_data`, `Age_Group`, `Target_100`, `Target_70`, `Mark_grade`, `Grade_perf` |

## 📚 What's Inside

| Sheet | Topic | What I practiced |
|---|---|---|
| **5.1 - Vlookup Formula Introduction** | VLOOKUP Basics | Looked up one customer ID in a table of 1,000 electricity-bill records and fetched every detail (name, meter number, address, readings, billing amount, due date) using a column index number |
| **5.2 - Fetching info from Large Data** | Large Dataset | A 3,900-row customer purchase dataset (age, gender, item, category, amount, location, size, colour, season, rating and more) used as the source table |
| **5.2 Sol** | Solution | Fetched a full customer profile for two customer IDs side by side using `VLOOKUP` with `ROW()-2` so the column number changes automatically as the formula is copied down |
| **5.3 - Vlookup with Match** | VLOOKUP + MATCH | Replaced the fixed column number with `MATCH`, so the formula finds the right column by its heading name and never breaks if columns are added or moved |
| **5.4 - Use of Approx Match** | Approximate Match | Grouped users into age brackets (Below 6, 06-18, 18-30, 30-45, 45-60 and more) using `VLOOKUP(..., 1)` on a sorted slab table |
| **5.5 - Vlookup Formula Find Match** | Finding Matches | Source dataset used to check whether a customer ID exists |
| **5.5-sol** | Solution | Checked 16 complaint IDs against the source data and returned **Found / Not Found** (14 found, 2 not found) using `IF` + `ISTEXT` + `VLOOKUP` |
| **5.6 - Double Vlookup** | Nested VLOOKUP | Calculated each salesman's incentive % by choosing between two slab tables (Target 100 or Target 70) based on the target, and then looking up the sales slab |
| **5.7 - Match and Index** | INDEX + MATCH | Customer purchase table (24 rows) used to practice the INDEX + MATCH combination |
| **5.7-Sol** | Solution | Pulled a whole column by its heading name with a single dynamic array formula using `INDEX` and `MATCH` |
| **5.8 - Assignment on Vlookup** | Assignment | Marks → Grade (approximate match) → Performance (exact match) for 16 students using two lookup tables |

## 🧮 Key Formulas Used

| Formula | Purpose |
|---|---|
| `=VLOOKUP($L$4,$A$1:$H$1001,J5,0)` | Exact-match lookup; the column number comes from a helper cell |
| `=VLOOKUP($D$3,Sales_data,ROW()-2,0)` | Column number changes automatically while copying down |
| `=VLOOKUP($D$4,Sales_data,MATCH(C5,'5.2 - Fetching info from Large '!$A$1:$S$1,0),0)` | Dynamic column lookup with `MATCH` |
| `=VLOOKUP(C2,Age_Group,2,1)` | Approximate match for slabs and brackets |
| `=IF(ISTEXT(VLOOKUP(A2,Source_data,1,0))=TRUE,"Found","Not Found")` | Check if a value exists in another list |
| `=IF(B2=100,VLOOKUP(C2,Target_100,2,1),VLOOKUP(C2,Target_70,2,1))` | Double VLOOKUP: choose the right table, then look up the slab |
| `=INDEX(A2:S25,,MATCH(A1,A1:S1,0))` | Return an entire column by its heading name |
| `=VLOOKUP(C2,Mark_grade,2,1)` / `=VLOOKUP(D2,Grade_perf,2,0)` | Two-step lookup: marks to grade, then grade to performance |

## 📏 Lookup Tables Used in the Assignment

| Marks from | Grade | Performance |
|---|---|---|
| 0 | Fail | Poor |
| 35 | C | Ok |
| 45 | B | Average |
| 60 | A | Good |
| 75 | A+ | Best |
| 90 | A++ | Very Best |

## 🎯 Learning Goals

- Fetch exact data from large tables in seconds
- Understand exact match (`0`) and approximate match (`1`) in `VLOOKUP`
- Make formulas flexible with `MATCH` and `ROW()` instead of fixed column numbers
- Use named ranges to keep formulas short and readable
- Combine `INDEX` and `MATCH` as a powerful alternative to `VLOOKUP`
- Build real MIS-style calculations such as incentives, grades and match checks

## 🚀 What's Next

More practice files will be added as I progress (Pivot Tables, Charts, Dashboards, Power Query and more).

## ▶️ How to Use

1. Download the `.xlsx` file using the link above.
2. Open it in Microsoft Excel.
3. Go through each sheet, click on the formulas and see how every part works. Try changing the lookup value to see the result update.

---

👤 **Author:** Ajay · [GitHub: Ajayv867](https://github.com/Ajayv867)

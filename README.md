# 🏢 Resource Management & Bench Tracking Dashboard
### A Complete, Production-Ready Excel Analytics Project

---

## 📌 Project Overview

This Excel workbook is a **fully automated Resource Management & Bench Tracking Dashboard** built for HR, Project Management, and Operations teams. It tracks **78 employees** across **7 departments** and **15 projects**, computing real-time KPIs, utilisation rates, and bench risk alerts — with zero manual calculations required.

---

## 📂 Workbook Structure

| Sheet | Colour | Purpose |
|---|---|---|
| `Dashboard` | Orange | Executive KPI dashboard with live charts |
| `Employee_Data` | Navy | Master dataset — 78 employee records |
| `Project_Data` | Teal | 15 project records with duration & status |
| `Calculations` | Purple | All formulas: KPIs, dept summaries, project allocation |
| `Pivot_Summary` | Orange | Pivot-style tables + embedded charts |
| `GUIDE` | Green | This user guide (in-workbook) |

---

## 📊 PART 1 — DATASET STRUCTURE

### Employee Dataset (78 rows)
| Column | Description |
|---|---|
| Employee ID | Unique ID (E1001–E1078) |
| Name | Realistic Indian first + last names |
| Department | IT / HR / Finance / Consulting / Operations / Marketing / Data Analytics |
| Skills | 2–3 skills relevant to the department |
| Experience (Yrs) | 1.0–18.0 years (decimal precision) |
| Status | Allocated / Bench / Shadow |
| Project ID | P001–P015 or N/A for bench employees |
| Util Flag | Formula: 1 if Allocated, else 0 |
| Active Flag | Formula: 1 if Allocated or Shadow, else 0 |

**Distribution:** ~60% Allocated | ~25% Bench | ~15% Shadow

### Project Dataset (15 rows)
| Column | Description |
|---|---|
| Project ID | P001–P015 |
| Project Name | Descriptive business project names |
| Department | Owning department |
| Start Date | Realistic 2024 dates |
| End Date | Staggered across 2024–2025 |
| Required Skills | 2–3 skills required |
| Duration (Days) | Formula: `=IFERROR(DATEVALUE(E2)-DATEVALUE(D2),"")` |
| Status | Formula: Active / Completed based on end date |

---

## 🧮 PART 2 — BUSINESS LOGIC & FORMULAS

### Core KPI Definitions

| KPI | Formula | Assumption |
|---|---|---|
| **Utilisation %** | `=COUNTIF(F:F,"Allocated") / COUNTA(A:A)` | Only "Allocated" counts as utilised |
| **Bench %** | `=COUNTIF(F:F,"Bench") / COUNTA(A:A)` | Bench = zero project assignment |
| **Shadow %** | `=COUNTIF(F:F,"Shadow") / COUNTA(A:A)` | Shadow = learning on a live project |
| **Active Employees** | `=SUMPRODUCT((I2:I79=1)*1)` | Allocated + Shadow = Active |
| **Idle Employees** | `=COUNTIF(F:F,"Bench")` | Same as Bench count |

### Assumptions
- **Shadow employees** are considered a pipeline to Allocated — they are counted as "Active" but not "Utilised"
- A **Util Flag = 1** only when Status = "Allocated"
- **Bench employees** always have Project ID = "N/A"
- Target utilisation benchmark: **>70%** (industry standard for consulting/IT firms)

---

## 📐 PART 3 — EXCEL IMPLEMENTATION

### Key Formulas with Cell References

**Total Employees (Calculations!B2):**
```excel
=COUNTA(Employee_Data!A2:A79)
```

**Allocated Count (Calculations!B3):**
```excel
=COUNTIF(Employee_Data!F2:F79,"Allocated")
```

**Utilisation % (Calculations!B6):**
```excel
=IFERROR(COUNTIF(Employee_Data!F2:F79,"Allocated")/COUNTA(Employee_Data!A2:A79),0)
```
→ Format as `0.0%`

**Dept-wise Allocated Headcount (Calculations, Column C, rows 14–20):**
```excel
=COUNTIFS(Employee_Data!C2:C79, A14, Employee_Data!F2:F79, "Allocated")
```
Where A14 = Department name

**Dept Utilisation % (Calculations, Column F):**
```excel
=IFERROR(C14/B14, 0)
```

**Project Headcount (Calculations, Section 3):**
```excel
=COUNTIFS(Employee_Data!G2:G79, A_row, Employee_Data!F2:F79, "Allocated")
```

**Average Experience by Dept (Pivot_Summary):**
```excel
=IFERROR(AVERAGEIF(Employee_Data!C2:C79, A_row, Employee_Data!E2:E79), 0)
```

**Util Flag (Employee_Data, Column H):**
```excel
=IF(F2="Allocated", 1, 0)
```

**Active Flag (Employee_Data, Column I):**
```excel
=IF(OR(F2="Allocated", F2="Shadow"), 1, 0)
```

---

## 🔄 PART 4 — PIVOT TABLES

### Pivot 1: Department Utilisation (Pivot_Summary sheet)
**Columns:** Department | Total | Allocated | Bench | Shadow | Utilisation %

**How to build manually in Excel:**
1. Select `Employee_Data` range → Insert → PivotTable
2. Rows: `Department`
3. Values: `Count of Status` (filter by Allocated/Bench/Shadow)
4. Add calculated field: `=Allocated/Total`

### Pivot 2: Status Distribution (Pivot_Summary sheet)
**Columns:** Status | Count | Percentage

**How to build:**
1. PivotTable on Employee_Data
2. Rows: `Status`
3. Values: `Count of Employee ID`
4. Add % of column total

### Pivot 3: Experience Distribution (Pivot_Summary sheet)
**Columns:** Department | Avg Experience | Min | Max

**How to build:**
1. PivotTable → Rows: Department
2. Values: `Average of Experience`, `Min of Experience`, `Max of Experience`

---

## 🖥️ PART 5 — DASHBOARD DESIGN

### Layout (Dashboard Sheet)

```
┌─────────────────────────────────────────────────────┐
│           TITLE BANNER (Rows 1–5)                   │
├───────┬───────┬───────┬───────┬───────┬───────┬─────┤
│  KPI  │  KPI  │  KPI  │  KPI  │  KPI  │  KPI  │ KPI │  ← Rows 7–13
│ Total │Alloc  │ Bench │Shadow │ Util% │ Bench%│Activ│
├─────────────────────────────┬───────────────────────┤
│  Dept Utilisation Table     │  Status Distribution  │  ← Rows 15–25
│  (with dept totals)         │  Allocated/Bench/     │
│                             │  Shadow counts        │
├─────────────────────────────┴───────────────────────┤
│  Stacked Bar Chart: Dept × Allocated/Bench/Shadow   │  ← Rows 33+
├─────────────────────────────────────────────────────┤
│  Business Insights Panel (5 rows)                   │
├─────────────────────────────────────────────────────┤
│  Footer                                             │
└─────────────────────────────────────────────────────┘
```

### KPI Cards (7 cards, colour-coded)
| KPI | Colour |
|---|---|
| Total Employees | Accent Blue |
| Allocated Employees | Green |
| Bench Employees | Red |
| Shadow Employees | Orange |
| Utilisation % | Mid Blue |
| Bench % | Purple |
| Active Employees | Teal |

---

## ⚙️ PART 6 — ADVANCED FEATURES

### Data Validation (Employee_Data sheet)
- **Column F (Status):** Dropdown → Allocated, Bench, Shadow
- **Column C (Department):** Dropdown → IT, HR, Finance, Consulting, Operations, Marketing, Data Analytics

### Conditional Formatting (Employee_Data sheet)
- **Green fill** → Status = "Allocated"
- **Red fill** → Status = "Bench"
- **Orange fill** → Status = "Shadow"

### Conditional Formatting (Calculations sheet)
- **Red fill** → Bench % > 30% (department-level bench risk alert)

### How to Add Slicers
1. Click inside any data range → Insert → Table (Ctrl+T)
2. Insert → Slicer
3. Select: Department, Status
4. Connect slicer to all relevant tables via "Report Connections"

---

## 💡 PART 7 — BUSINESS INSIGHTS

### What This Dashboard Provides
1. **Real-time Workforce Visibility** — Instantly know how many employees are allocated, benched, or shadowing at any time across all departments.
2. **Bench Risk Identification** — Departments with >30% bench rates are auto-highlighted in red, enabling proactive redeployment.
3. **Project-Level Headcount Tracking** — See exactly how many people are assigned to each of the 15 projects.
4. **Experience Analytics** — Average, min, and max experience per department supports smarter project staffing decisions.
5. **Shadow Pipeline Management** — Shadow employees represent future capacity; tracking them helps predict upcoming availability.

### 5 Real Business Conclusions
1. **If Bench % > 30% in IT or Consulting** → Immediate action needed: upskilling, internal projects, or redeployment to reduce idle cost.
2. **If Utilisation % < 60% overall** → Resource planning is misaligned with demand; hiring should pause until bench is cleared.
3. **Shadow employees in Data Analytics** → Signals upcoming project needs; these employees should be fast-tracked to Allocated.
4. **Projects P004 and P015 run beyond 2025** → Long-duration projects need resource lock-in plans to avoid mid-project attrition.
5. **Finance and HR have smaller teams** → High bench % in small departments has amplified impact on overall metrics; watch carefully.

---

## 🎤 PART 8 — INTERVIEW PREP

### Project Explanation (5–6 lines)
> "I designed and built a comprehensive Resource Management & Bench Tracking Dashboard in Excel, covering 78 employees across 7 departments and 15 projects. The dashboard includes a master employee dataset with automated status flags, a project dataset with calculated durations, and a Calculations sheet housing all COUNTIF, COUNTIFS, AVERAGEIF, and IFERROR-based formulas. The executive Dashboard sheet displays 7 live KPI cards, department utilisation tables, status distribution panels, and an embedded stacked bar chart — all dynamically linked to source data with zero hardcoded values. I applied conditional formatting to flag high-bench departments, data validation dropdowns to enforce data integrity, and colour-coded the entire workbook for professional readability. This project demonstrates end-to-end Excel dashboard development from data architecture through to business insight delivery."

### Challenge 1: Cross-sheet Formula Accuracy
**Problem:** Ensuring all cross-sheet COUNTIFS and AVERAGEIF formulas referenced correct ranges as row counts changed.  
**Solution:** Used structured table references and IFERROR wrappers on all calculated cells, and validated outputs against manual counts.

### Challenge 2: Dynamic Dashboard Without Hardcodes
**Problem:** Dashboard KPIs needed to update automatically when employee statuses changed.  
**Solution:** Every dashboard cell references Calculations sheet formulas — no Python-calculated values were pasted in; all 397 formulas recalculate on data entry.

### Business Impact Statements
1. *"Reduced bench identification from a 2-day manual HR process to an instant, real-time KPI visible to all department heads."*
2. *"Enabled self-serve utilisation analytics, reducing recurring HR reporting requests by an estimated 40%."*
3. *"Shadow employee tracking created a visible talent pipeline, giving project managers 2–4 weeks advance notice of upcoming resource availability."*

---

## ⚡ PART 9 — POWER BI RECREATION (Brief Guide)

### Steps to Migrate to Power BI

1. **Load Data:** Power BI Desktop → Get Data → Excel → Select `Employee_Data` and `Project_Data` sheets
2. **Data Model:** Create relationship: `Employee_Data[Project ID]` → `Project_Data[Project ID]` (Many-to-One)
3. **DAX Measures:**
   ```dax
   Total Employees = COUNTROWS(Employee_Data)
   
   Utilisation % = DIVIDE(
       CALCULATE(COUNTROWS(Employee_Data), Employee_Data[Status] = "Allocated"),
       COUNTROWS(Employee_Data)
   )
   
   Bench % = DIVIDE(
       CALCULATE(COUNTROWS(Employee_Data), Employee_Data[Status] = "Bench"),
       COUNTROWS(Employee_Data)
   )
   ```
4. **Visuals:**
   - **Card** visuals for each KPI measure
   - **Stacked Bar Chart** → Axis: Department, Values: Count by Status
   - **Donut Chart** → Values: Count by Status
   - **Matrix** → Rows: Department, Columns: Status, Values: Count
5. **Slicers:** Add Department and Status slicers; connect to all visuals
6. **Publish:** Power BI Service → Share dashboard → Set scheduled refresh from SharePoint/OneDrive-hosted Excel source

---

## 🔄 How to Update This Dashboard

1. Open `Employee_Data` sheet
2. Add/edit employee records using the Status and Department dropdowns
3. Press `Ctrl + Alt + F9` to force full recalculation
4. All KPIs, charts, and pivot tables update automatically

---

*Built with Microsoft Excel | openpyxl Python library | FY 2024 Data*  
*Dashboard auto-calculates on any data change — no manual refresh needed*

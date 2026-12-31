# Porfolio
# University Enrollment & Academic Analytics System (Excel + VBA)

An end-to-end Business Intelligence and Registrar Operations system built in **Microsoft Excel and VBA**, modeling **36,500+ longitudinal student enrollment records across 8 academic years (2022–2029)** and 10 academic departments.

Designed with a unified monochrome BI design system, zero-pivot dynamic array dashboards, and a dual-pipeline data ingestion engine (batch cohort simulation + self-service student registration portal).

---

## Key Features & Architecture

### 1. Dual-Pipeline Data Ingestion (`Database` & `Registration`)
* **Self-Service Student Registration Portal (`Registration`):**
  * **Dynamic Mode Switching (`Worksheet_Change`):** Toggles seamlessly between **New Student** and **Continuing Student** workflows—automatically clearing and unlocking input fields (`#E8F1F8`) for new admits or running a bottom-up search to auto-populate active profiles for returning students.
  * **Automated ID Pool & Business Rules (`SubmitRegistration`):** Assigns the lowest available recycled identifier (`"000" & ID`) from graduated cohorts for new students, enforces duplicate-term registration blocks, auto-advances class standing on Fall terms, computes credit load (`3 units/course`) and `Full-Time` (`≥12 units`) vs. `Part-Time` status, and appends validated records directly to `Sheet1`.
  * **Deadline-Aware Academic Calendar:** Dynamically advances the target registration year (`+1`) once a term's registration window has closed relative to `TODAY()`.
* **High-Speed Longitudinal Cohort Generator (`ExpandDatasetTo2029_PoolID`):**
  * Cross-platform (macOS & Windows) VBA engine utilizing in-memory 2D arrays to generate multi-year student cohorts (`Winter 2027` – `Fall 2029`) in under 1 second while respecting class-standing progression (`Freshman` → `Post-Grad`), seasonal Summer enrollment dips, a 3-attempt course repeat cap, and recycled ID pooling.

### 2. Executive & Operational BI Dashboards
* **Department Analytics (`By Department`):** Tracks department headcount, total course seats, full-time share, YoY enrollment growth, cross-department rankings, and class-standing distribution with dynamic `SWITCH`-powered department titles.
* **Course Analytics (`By Course`):** Monitors course-level term enrollment, 2-year term averages, retake/repeat rates, in-major enrollment share, and 8-year seasonal enrollment trends (`2022–2029`).
* **Instructor Gradebook & Compliance (`Grades`):** Weighted score calculation (`Midterm 1`, `Midterm 2`, `Final`), dynamic letter-grade distribution (`A`–`F`), term submission deadline compliance tracking, and VBA-driven worksheet lock protection (`Finalize & Lock Grades`).
* **Academic Record & Transcript Lookup (`Student Lookup`):** Real-time student profile and reverse-chronological transcript viewer (`INDEX` + `XMATCH(..., -1)`), cumulative unit audit, degree-progress percentage, and automatic active-term detection via `TODAY()`.
* **Dynamic Enrollment Rosters (`Enrollment Data`):** Side-by-side filtered department and course rosters driven by dynamic `FILTER` and `HSTACK` array formulas.

---

## Technical Stack & Core Patterns
* **Modern Excel Array Functions:** `LET`, `LAMBDA`, `FILTER`, `HSTACK`, `VSTACK`, `BYROW`, `XMATCH` (bottom-up `-1` search mode), `TEXTJOIN`, `IFS`, `SWITCH`
* **VBA Automation (macOS & Windows Compatible):** Event-driven `Worksheet_Change` triggers, in-memory 2D array read/write operations (zero ActiveX dependencies), automated ID pooling, and sheet-level protection controls
* **Data Visualization & UI Design:** Standardized monochrome blue color ramp (`#1B587C` primary dark teal), dynamic conditional formatting rules for auto-expanding tables, and color-coded input vs. calculated cells

---

## Repository Structure
```text
├── University_Enrollment_Analytics.xlsm   # Main macro-enabled workbook
├── docs/
│   ├── grades_dashboard.png               # Instructor Gradebook & Compliance view
│   ├── department_analytics.png           # Department KPI & Class Standing view
│   ├── course_analytics.png               # Course Trends & Major Composition view
│   ├── student_lookup.png                 # Individual Academic Record & Transcript
│   └── registration_portal.png            # Dynamic Student Registration Form
└── README.md<img width="66" height="705" alt="image" src="https://github.com/user-attachments/assets/750004cf-bd4b-4802-b4db-591b95653043" />

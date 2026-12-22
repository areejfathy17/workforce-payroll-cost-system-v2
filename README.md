# Workforce Payroll & Project Cost System

An end-to-end **workforce payroll and project cost-allocation system** built on **Excel (VBA, Power Query, Power Pivot / DAX)** with a **Google Sheets + Apps Script** data-entry layer for site supervisors.

It replaces a chain of hand-typed spreadsheets (daily timesheets, payroll, a 300-column cost matrix) with one controlled workflow: **supervisors enter attendance → Excel validates and imports → payroll, project costs and payment files are calculated → dashboards update**.

> **All data in this repository is fictional sample data** (generated names, workers, projects and amounts). No real client, employee or company data is included.

![Home](docs/screenshots/dashboard/home.png)

---

## Table of contents
1. [The problem](#the-problem)
2. [The solution](#the-solution)
3. [How it works](#how-it-works)
4. [Key features](#key-features)
5. [Dashboards](#dashboards)
6. [Reports and outputs](#reports-and-outputs)
7. [Data entry: Excel forms and the supervisor web form](#data-entry-excel-forms-and-the-supervisor-web-form)
8. [Business rules](#business-rules)
9. [Data model and measures](#data-model-and-measures)
10. [Repository structure](#repository-structure)
11. [Setup](#setup)
12. [What changed from v1](#what-changed-from-v1)
13. [Roadmap and ideas](#roadmap-and-ideas)

---

## The problem
The original process (typical for a contracting company with 100+ site workers) had several recurring failures:

| Problem | Consequence |
|---|---|
| Supervisors sent timesheets in free-form spreadsheets | Typos in project names, workers on the wrong project, rework every month |
| Project identified by **name** in the timesheet but by **numeric cost center** in the cost file | Manual matching, errors, projects missing from summaries |
| Costs retyped by hand into a very wide (300-column) matrix | Slow, error-prone, no reconciliation to payroll |
| Loans/advances applied as one-shot deductions, rates read from the *current* salary | Past months changed when a salary changed |
| No validation, no protection, no audit trail | Anyone could overwrite a month that had already been paid |
| Payroll, payment lists, accrual and journal prepared separately | Totals did not always agree |

## The solution
One workbook that owns the master data and calculations, plus a lightweight web form for supervisors:

- **Controlled entry** - every table has a form with validation, protected storage and an audit log.
- **Single source of truth for projects and workers** - supervisors can only see their own workers and the active projects.
- **Calculation engine** - payroll, project cost allocation, accrual, journal entry and payment files all derive from the same daily log, so they reconcile by construction.
- **Reconciliation checks** - every output is compared against payroll with a visible ✓ / ✗.
- **Dashboards on a Power Pivot data model** - DAX measures, month filter, drill by department / project.

## How it works

```mermaid
flowchart LR
    S[Site supervisors<br/>web form on phone] -->|entries| GS[(Google Sheet<br/>central entries)]
    GS -->|Apps Script rebuilds<br/>monthly log| LOG[(Log export sheet)]
    LOG -->|Power Query import<br/>with validation| X[Excel workbook]
    X -->|Sync supervisors, workers,<br/>projects| GS
    X --> P[Payroll]
    X --> C[Project costs<br/>accrual + journal]
    X --> PAY[Payment files<br/>bank / wallet / cash]
    P --> M[(Power Pivot model<br/>DAX measures)]
    C --> M
    M --> D[Dashboards<br/>+ payroll review page]
```

1. **Excel is the master** for supervisors, workers (with a default project) and projects.
2. **Sync button** pushes that master data to the Apps Script web app, which creates a private link per supervisor.
3. Supervisors record **only exceptions** (overtime, absence, leave, project change). The script rebuilds the full month: Fridays and listed holidays are filled automatically and every other day defaults to *work on the worker's default project*.
4. Excel imports the generated log with **Power Query**, rejects invalid rows into a review sheet, then payroll and costs are calculated.

## Key features

**Data entry and control**
- 7+ Excel forms (workers, supervisors, projects/cost centers, daily log, loans, bonuses & penalties, payroll adjustments) driven by one dynamic form engine.
- Validation on every field, duplicate and "record in use" protection, two-click delete, full audit log.
- Sheet protection with macro-controlled writes; month close.
- Rejected-rows sheet for anything the import could not accept.

**Supervisor web form (Google Apps Script)**
- Private link per supervisor (secret key), mobile-friendly, Arabic RTL.
- Shows only that supervisor's workers and the active projects.
- Server-side validation (date inside the month, not in the future, worker belongs to the supervisor, overtime limits, project allowed only for work days).
- Re-entering the same worker/day updates the existing record; last entries can be reviewed and deleted.

**Payroll**
- Paid days × daily rate + overtime hours × hourly rate + bonus − penalties − loan installments − deductions.
- Loans with installments, bonus/penalty and adjustment tables, resignation handling.
- Payslip and payroll register.

**Costs and accounting**
- Project cost allocation by department and cost center, accrual summary, and a balanced journal entry.
- Reconciliation between allocated cost and payroll cost with the difference shown.

**Payments**
- Split into bank transfer, mobile wallet and cash lists, with **cash note-denomination breakdown** (live formulas) and CSV exports.
- Review checks: payroll = payments, model = sheet, journal debit = credit.

**Analytics**
- Power Pivot data model with calendar, frozen monthly rates and 31 DAX measures.
- Management and Operations dashboards, trend over months, alerts panel, PDF export.

## Dashboards
| Management dashboard | Operations & projects dashboard |
|---|---|
| ![Management](docs/screenshots/dashboard/dashboard-management.png) | ![Operations](docs/screenshots/dashboard/dashboard-operations.png) |

- **Management:** labor cost, net pay, workers, overtime and absence rates (traffic-light thresholds editable in Settings), net-pay waterfall (earned → overtime → bonus → penalties → loans → net), cost by department, top projects, monthly trend, alerts (highest overtime, workers with zero/negative net, projects with high cost per work day, rejected rows).
- **Operations:** work days on projects, cost per work day, project overtime cost, top-10 projects by cost and by overtime, work days and cost per day by department.
- A gold month selector filters both dashboards at once.

![Payroll review](docs/screenshots/dashboard/payroll-review.png)

The **Payroll review** page is a pre-payment checklist for the accountant: payment split, cash denominations, loans and deductions, workers with zero/negative net, and 9 reconciliation checks.

## Reports and outputs

**Project cost allocation:** labor cost per department and project
![Project cost allocation](docs/screenshots/reports/03-project-cost-allocation.png)

**Accrual matrix:** projects against departments, reconciled to payroll
![Accrual matrix](docs/screenshots/reports/04-accrual-matrix.png)

**Payslip:** printable slip for any worker and month
![Payslip](docs/screenshots/reports/02-payslip.png)

| Report | What it answers |
|---|---|
| [Payroll register](docs/screenshots/reports/01-payroll-register.png) | Days, overtime, bonus, penalties, loans and net pay per worker |
| [Payslip](docs/screenshots/reports/02-payslip.png) | Printable slip for any worker and month |
| [Project cost allocation](docs/screenshots/reports/03-project-cost-allocation.png) | Labor cost per department and project |
| [Accrual matrix](docs/screenshots/reports/04-accrual-matrix.png) | Projects against departments, reconciled to payroll |
| [Journal entry](docs/screenshots/reports/05-journal-entry.png) | Balanced debit and credit lines per cost center |
| [Payment summary](docs/screenshots/reports/06-payment-summary.png) | Bank, wallet and cash totals against net pay |
| [Bank transfer file](docs/screenshots/reports/07-bank-transfer-file.png) | Transfer list, exported to CSV (generic, not a bank-specific format) |
| [Wallet file](docs/screenshots/reports/08-wallet-file.png) | Mobile wallet list, exported to CSV |
| [Cash sheet](docs/screenshots/reports/09-cash-denominations.png) | Notes needed per worker and in total |
| [Audit log](docs/screenshots/reports/10-audit-log.png) | Who changed what, and when |

Dashboards export to PDF, one page each. Sample CSV and PDF files are in [`sample-data/exports/`](sample-data/exports).

### Results on the sample data

| Month | Workers | Net pay | Project cost | Overtime hours |
|---|---:|---:|---:|---:|
| 2026-02 | 120 | 256,042.48 | 260,550.81 | 448 |
| 2026-03 | 120 | 257,266.61 | 260,324.99 | 417 |
| 2026-04 | 118 | 254,821.24 | 256,504.61 | 704 |

All nine reconciliation checks pass in all three months. The data is fictional.

## Data entry: Excel forms and the supervisor web form

### Web form for supervisors

| Saved entry | Rejected entry |
|---|---|
| ![Saved entry](docs/screenshots/forms/web-01-attendance.png) | ![Rejected entry](docs/screenshots/forms/web-02-validation.png) |

### Excel forms for the office

| | |
|---|---|
| ![Worker](docs/screenshots/forms/excel-01-worker.png) Worker | ![Daily attendance](docs/screenshots/forms/excel-02-daily-attendance.png) Daily attendance |
| ![Project](docs/screenshots/forms/excel-03-project.png) Project / cost center | ![Supervisor](docs/screenshots/forms/excel-04-supervisor.png) Supervisor |
| ![Loan](docs/screenshots/forms/excel-05-loan.png) Loan with installments | ![Bonus and penalty](docs/screenshots/forms/excel-06-bonus-penalty.png) Bonus, penalty, deduction |

All six are **one UserForm**. It reads its fields, lists and validation types from a table (`tbl_FormSpec`), so adding a field means adding a row.

| Layer | Used by | Technology |
|---|---|---|
| Excel forms | Back-office / HR | VBA UserForms, ListObjects, protected sheets |
| Supervisor web form | Site supervisors | Google Apps Script web app + Google Sheets |
| Import and validation | System | Power Query + VBA |
| Sync (Excel → web form) | System | VBA posting to the Apps Script web app |

## Business rules
- Month = **30 days**; daily rate = total salary / 30; hourly rate = basic / 30 / 8.
- Paid days = work days + Fridays + official holidays + sick leave. Annual leave, absence and days after resignation are unpaid.
- Overtime = overtime hours × hourly rate.
- Net = earned + overtime + bonus − penalties − loan installments − deductions.

## Data model and measures
Power Pivot tables: payroll (`tM_Pay`), cost allocation (`tM_Cost`), daily attendance (`tM_Daily`), departments (`tM_Dept`) and a month calendar (`tM_Cal`), related on month.
Measures include: Net Pay, Earned Wages, OT Hours / OT Value, Bonus, Penalties, Loan Deductions, Paid Days, Workers, Avg Net per Worker, OT Share, Absence Rate, Project Cost, Project OT Cost, Project Work Days, Cost per Work Day, previous month / MoM % / YTD.

![Power Pivot data model](docs/screenshots/data-model.png)

## Repository structure
```
.
├── README.md
├── workbook/                  Workforce_Payroll_System.xlsm (sample data only)
├── vba/                       exported VBA modules and forms
├── ui-text/                   Arabic UI text tables (UTF-8)
├── apps-script/               web app (Code.gs, Direct.gs, Page.html)
├── sample-data/               generated sample data and exports
├── tests/                     Apps Script tests (run: node --test)
└── docs/
    ├── screenshots/           dashboard/, forms/, reports/ and data-model.png
    └── user-guide.md
```

## Setup
1. Open `workbook/Workforce_Payroll_System.xlsm`, enable macros (and *Trust access to the VBA project object model* if re-importing modules).
2. Create a Google Sheet for central entry, add the Apps Script files from `apps-script/`, run `setup()` once, and deploy as a **Web app** (execute as you, access: anyone with the link).
3. In Excel press **Sync with form** and enter the web app URL and your sync password (stored as hidden names in your own copy only).
4. Send each supervisor their private link; press **Update month** after imports to refresh payroll, costs, payments, the data model and dashboards.

See `docs/user-guide.md` for the full guide.

## What changed from v1
The earlier version of this project (separate repository) covered master data, daily work, transactions and a Power Pivot model with three dashboards. This version adds:

| Area | v1 | This version |
|---|---|---|
| Data entry | Manual tables | Validated forms + supervisor web form |
| Excel ↔ Google | None | Power Query import + Apps Script web app + sync |
| Payroll | Model-level only | Full payroll register, loans with installments, payslips |
| Costs | Model measures | Allocation, accrual, journal, reconciliation |
| Payments | None | Bank / wallet / cash files with denominations |
| Data model | No calendar, current-salary lookups | Calendar, frozen monthly rates, 31 measures |
| Dashboards | 3 static pages | Management + Operations dashboards, alerts, month filter, PDF export |
| Controls | None | Protection, audit log, validation, reconciliation checks |

## Roadmap and ideas
- One-click **month close** with immutable snapshot and re-open with reason.
- **Budget vs actual** labor cost per project with over-budget alerts.
- **Approvals**: supervisor submits, project manager approves before import.
- **Employee turnover and absence analysis** by trade and nationality for HR.
- Bank-specific payment file formats (e.g. WPS/SIF) as plug-in exporters.
- Scheduled monthly PDF pack for management.
- Multi-company / multi-currency support.

---
**Author:** Areej Fathy - requirements, system design, testing and delivery.

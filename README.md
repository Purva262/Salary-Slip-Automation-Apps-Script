# Salary Slip Automation (Google Sheets + Apps Script)

Monthly payroll slips, generated and emailed from a Google Sheet. Built for an HR/MIS workflow where the salary register is the single source of truth.

> **Demo data only.** All names, IDs, bank details and emails in this project are dummy values.

## What it does

- Reads the monthly **salary register** (separate tabs for PF/ESIC and non-PF/ESIC employees, formula-driven calculation of Basic, DA, HRA, PF, ESIC, PT, MLWF)
- Pulls **balance leave** for each employee from a separate **Leave Record** sheet
- Fills a **Word slip template** (`{{placeholders}}`) and exports a **PDF salary slip** per employee
- **Emails** each slip, only to employees who have an email address on file
- Saves the PDF link back into the register
- **Regenerates only corrected slips** by Employee ID (old slip is replaced, not everything re-run)
- **Archives** each month into a new Google Sheet and starts a clean new month (tab names, slip month and the "Salary Register for the Month of ..." heading update automatically)
- Handles new joiners and extra subtotal rows

## How it works

1. HR updates attendance and manual inputs (present days, overtime, extra allowance, advance) in the register.
2. Menu **Salary Automation** → generate slips → email slips.
3. Menu → archive month → start new month → clear monthly columns.

## Files

| File | Purpose |
| --- | --- |
| `Code.gs` | Apps Script: menu, slip generation, email, regenerate by Employee ID, archive, new month |
| `ICARE_Salary_Slip_Template.docx` | Word slip template with placeholders |
| `README.md` | This file |

## Template placeholders

`{{PayMonth}}`, `{{EmployeeName}}`, `{{EmployeeID}}`, `{{JoinDate}}`, `{{Designation}}`, `{{LeaveBalance}}`, `{{SalaryDays}}`, `{{PresentDays}}`, `{{PFUAN}}`, `{{PAN}}`, `{{ESICNumber}}`, `{{Basic}}`, `{{Conveyance}}`, `{{ExtraAllowance}}`, `{{Overtime}}`, `{{Leave}}`, `{{LessAdvance}}`, `{{PF}}`, `{{ESIC}}`, `{{PT}}`, `{{MLWF}}`, `{{TotalEarnings}}`, `{{TotalDeductionAdd}}`, `{{TotalPayment}}`

## Tech

Google Sheets · Google Apps Script · Google Docs/Drive (PDF export) · Gmail

## Author

Purva Surve · [GitHub](https://github.com/Purva262) · [LinkedIn](https://www.linkedin.com/in/purva-surve-10350531a)

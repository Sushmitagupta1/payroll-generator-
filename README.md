# Payroll Automation System

Single-file Excel payroll workbook with per-outlet per-month sheets.

## Structure

- **Instructions** - How to use
- **Outlets** - List of outlets
- **Master** - Employee database
- **{Outlet} {Month}** - 12 sheets per outlet (e.g. `RTC Vastrapur Jan`)
- **Summary** - Yearly consolidation

## Each Month Sheet (14 columns)

| Column | Field | Type |
|--------|-------|------|
| A | S.No | Auto |
| B | ID No | Pre-filled |
| C | Name | Pre-filled |
| D | Department | Pre-filled |
| E | Designation | Pre-filled |
| F | Gross Salary | Pre-filled |
| G | Present Days | Manual entry |
| H | Woff | Manual entry |
| I | Total Days | = G + H (auto) |
| J | Extra Amount | Manual entry |
| K | Days | Month days ref (auto) |
| L | Total Payable | Formula (auto) |
| M | Net Payment | ROUND(L) (auto) |
| N | Signature | Manual entry |

## How to Use

1. Open `payroll.xlsx` in Excel 2013+
2. Click the sheet tab for the outlet & month (e.g. `RTC Vastrapur Jan`)
3. Fill Present Days, Woff, Extra Amount, Signature
4. Total Days, Total Payable, Net Payment auto-calculate
5. Each month's data stays saved — switch freely between months
6. Check **Summary** for yearly totals

## Adding Employees

Edit `generate_payroll.py` — update the `EMPLOYEES` list, then run:

```
python generate_payroll.py
```

Requirements: Python 3.12+, openpyxl 3.1.5

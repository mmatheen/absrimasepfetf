# ABS Group Payroll

Payroll, EPF/ETF and department billing for Athambawa & Sons (ABS Construction), Pearl and the other companies in the group. Labour is supplied to government irrigation projects across districts and provinces; each department sends its own Excel salary sheet.

## What it does
- **Companies** in the group, each with its own EPF/ETF registration.
- **Projects / sites** with province, district, daily rate, profit factor per day and VAT %.
- **Employees**: one profile per person (matched by NIC) with documents (NIC copy, photo, passbook…), several bank accounts, and an EPF number per company. A person can work at several sites and for several companies in the same month.
- **Import Excel**: open any department sheet; the app finds the right sheet and header row, guesses what each column means, and lets you correct and save the mapping as a reusable format. It recalculates everything and flags rows where the department's EPF, net pay, VAT or total differ from the standard calculation.
- **Monthly payroll**: days × rate, allowances, OT, bonus, deductions/adjustments, EPF 8% deducted, EPF 12% + ETF 3% employer, profit factor, VAT 18% and the amount due from the department. Warns when someone's days across all sites exceed the days in the month.
- **Reports**: department billing per site, EPF and ETF returns per company, bank deposit lists per bank, payslips, employee earnings by site.

## Calculation (from the April 2026 department sheets)
```
basic        = days × daily rate   (or the basic amount from the sheet)
gross        = basic + allowances + OT + bonus + other earnings
EPF 8%       = 8% of EPF earnings (basic + allowances by default; editable in Settings)
net pay      = gross − EPF 8% − advances − other deductions
EPF 12%, ETF 3% = employer contributions on the same earnings
profit       = days × profit factor per day (Rs 50 by default, Rs 91.30 at Tissamaharama) or the sheet's figure
due from department = (gross + EPF 12% + ETF 3% + profit) × (1 + VAT 18%)
```

## Running it
- Front end: React + Vite + Tailwind CSS v4 + shadcn/ui components (`src/components/ui`).
- `npm run dev` starts a local dev server; add `?local` to the URL for browser-only demo mode.
- `npm ci && npm run build` builds the static site into `dist/` (deployed on Vercel).
- User guide with screenshots: [docs/USER_GUIDE.md](docs/USER_GUIDE.md) (also as a PDF in `docs/`).
- `npm test -- path/to/sheet.xlsx …` checks the importer against department sheets.
- Open `/?local` to try the app with demo data stored only in the browser.

## Backend
Supabase project `nmzxcuslnnddgacxxrvv` (schema in `supabase/migrations`). Row-level security: only approved users can read; admins and staff can write; viewers read only. The owner's account is admin; other staff sign up and are approved by the admin in **Settings & users**. Employee documents are in the private `employee-docs` storage bucket.

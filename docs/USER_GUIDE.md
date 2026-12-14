# ABS Group Payroll: user guide

ABS Group Payroll keeps payroll, EPF/ETF, department billing and salary bank lists for every company in the group (Athambawa & Sons / ABS Construction, Pearl Company and any company you add) in one place. One person has one profile, matched by NIC. That holds even when they work at several sites or for several companies in the same month.

The screenshots use the five April 2026 department sheets (Kuda Oya, DPD office, Ali Kottawa, Tissamaharama and KSTC), imported into the app.

**Contents**

1. Signing in
2. The screen layout
3. Dashboard
4. Companies
5. Projects / sites
6. Employees and the employee profile
7. Importing a department's Excel sheet
8. Monthly payroll
9. Department billing
10. EPF / ETF
11. Bank deposits
12. Payslips
13. Settings and users
14. How the numbers are calculated
15. On a phone

---

## 1. Signing in

![Sign in](screenshots/01-sign-in.png)

- Sign in with the email and password the admin gave you. Nobody can create their own account.
- If you forget your password, ask the admin to set a new one in **Settings & users**.
- Once you are in, change your password under **Settings & users → My password**.

There are three roles:

| Role | Can do |
|---|---|
| Admin | Everything, including adding users, restoring backups and deleting all payroll lines |
| Staff | Add and edit companies, sites, employees and payroll |
| Viewer | Look at everything; cannot change anything |

## 2. The screen layout

- The **green sidebar** on the left holds the menu.
- The **company filter** at the top of the sidebar ("All companies in group") narrows every page to one company.
- The box at the bottom of the sidebar shows whether your changes are saved. Changes save automatically within a second. If it says **Not saved. Retry**, click it to save again.

## 3. Dashboard

![Dashboard](screenshots/02-dashboard.png)

The dashboard shows the latest month that has payroll. It gives:

- the total net pay;
- the EPF due (8% employee + 12% employer) and the ETF due (3%);
- the amount due from the departments;
- the same figures for each company;
- how many projects are in each province.

## 4. Companies

![Companies](screenshots/03-companies.png)

Each company in the group has its own EPF and ETF registration numbers and its own employees and sites. Use **Add company** to add a company, and **Edit** to fill in the registration numbers and address. A company cannot be deleted while it still has employees or projects.

![Add company](screenshots/04-company-form.png)

## 5. Projects / sites

![Projects](screenshots/05-projects.png)

A project is a site where labour is supplied, such as Kuda Oya or the DPD office. For each project, set:

- the company, the client or department, the province and district, and the town;
- the default **daily rate**, for example Rs 1,730 for unskilled labour (Tissamaharama uses Rs 1,833.70);
- the **profit factor per day**, which is Rs 50 by default (Tissamaharama Rs 91.30), and the **VAT %** (18%) used when billing the department;
- whether EPF/ETF applies to that site's labour.

Use the province list at the top right to show the sites in one province.

## 6. Employees and the employee profile

![Employees](screenshots/06-employees.png)

- Search by name, NIC, EPF number or code. You can also filter by site and status.
- **Companies** shows every company the person has worked for. **Sites worked** shows every site they have pay lines at.
- **Export to Excel** downloads the list, including the salary bank details.

Click a person to open their profile. The first tab, **Earnings by site**, answers the question "what was paid for this person, where, and by whom":

![Earnings by site](screenshots/07-employee-earnings.png)

For each company and site, and for each month, it shows:

- days, rate and basic salary;
- other earnings, EPF 8% deducted and other deductions;
- the **net paid** to the employee;
- the **EPF 12%** and **ETF 3%** paid by the company;
- the profit factor, VAT and the total **received from the department**.

The cards at the top add up all sites and companies.

**Profile tab:** name, NIC, code, home company and default site. There is a separate **EPF member number for each company**, because the same person can be registered at ABS and at Pearl. This tab also holds the pay type and rate, status and contact details. If two profiles have the same NIC, the app warns you.

![Profile](screenshots/08a-employee-profile.png)

**Bank accounts tab:** a person can have several accounts. Mark the one that receives salary with **Salary goes here**. Enter the bank code (7010 BOC, 7135 People's Bank) and the branch code. Bank lists need them.

![Bank accounts](screenshots/08b-employee-banks.png)

**Documents tab:** upload NIC copies, photos, passbooks, appointment letters and so on. The limit is 10 MB a file. Click a file name to view or download it. Files are kept in private cloud storage.

![Documents](screenshots/08c-employee-documents.png)

Press **Save employee** after changing anything.

## 7. Importing a department's Excel sheet

Every department sends its sheet in a different layout. The importer reads each layout and turns it into pay lines.

**Step 1: choose the file.** Drop the Excel file on the box or click it to browse.

![Import](screenshots/09-import-empty.png)

The app then sets most things up for you:

- it picks the sheet that looks like the salary sheet and finds the header row;
- it guesses the company, project and pay month from the file name.

Check that the **Company**, **Project** and **Pay month** are right.

![File chosen](screenshots/10-import-columns.png)

**Step 2: match the columns.** Each column in the sheet is matched to its meaning: name, NIC, EPF number, days, rate, basic, allowances, deductions, bank, account number, bank and branch codes, and the sheet's own EPF/ETF/net/VAT totals.

- Columns the app can't place are set to *Ignore*. Change any match with the list on the right.
- Several allowance columns can all be matched to Allowance. They are added together.
- Type a name such as "KSTC monthly" and click **Save format**. The next sheet with the same columns maps itself.

![Mapping](screenshots/11-import-mapping.png)

**Step 3: check and import.** The preview shows every row:

- whether the person is already in the system (matched by NIC, then the company's EPF number, then code, then name) or is **New**;
- the app's own calculation of gross, EPF 8%/12%, ETF, net and the amount due from the department.

![Check](screenshots/12-import-check.png)

When the sheet's own EPF, ETF, net, VAT or total differs from the app's calculation by more than Rs 1, the row is shaded and the difference is written in the **Notes** column. For example, the KSTC sheet works out net as gross × 0.99 rather than gross − 8%:

![Rows that need a look](screenshots/13-import-flags.png)

The three options under the preview control what the import does:

| Option | What it does |
|---|---|
| Create new employees | Makes a profile for each person who is not in the system yet |
| Add bank accounts | Takes bank accounts from the sheet when the person doesn't already have that account |
| Replace existing lines | Replaces this month's lines at this project for these people. Re-importing a corrected sheet does not pay anyone twice |

People who are on the sheet with no days that month get a profile but no pay line. Click **Import … pay lines** to finish.

## 8. Monthly payroll

![Monthly payroll](screenshots/14-payroll.png)

- Choose the month, and optionally a project. You can also search by name or NIC.
- You can type straight into these cells: days, rate, basic, allowances, OT, bonus, other earnings, advance, other deductions and profit. If you leave **Basic** blank it is days × rate.
- **Add everyone posted to these sites** adds a line for each active employee whose default site is one of these sites.
- **Add one person** adds a line for someone at any site, including a second site or a second company in the same month.

![Add one person](screenshots/15-add-one-person.png)

Two notes help with people who work at more than one site:

- A blue note shows when a person works at more than one site that month, with their total days.
- A shaded row with a warning means their days across all sites are more than the days in the month.

Use **Export payroll to Excel** to download the payroll. **Delete these lines** removes the lines shown.

## 9. Department billing

![Department billing](screenshots/16-billing.png)

This page shows what each department owes for the labour supplied, site by site. **Export billing** downloads a summary sheet plus one sheet per site, with each worker. The amount due is built up like this:

| Item | What it is |
|---|---|
| Gross wages | Days × rate, plus earnings |
| EPF 12% | Employer's EPF |
| ETF 3% | Employer's ETF |
| Profit factor | Rs per day worked |
| Total before VAT | The sum of the four items above |
| VAT 18% | On the total before VAT |
| Total due | Total before VAT + VAT |

## 10. EPF / ETF

![EPF and ETF](screenshots/17-epf-etf.png)

This report is separate from the bank deposits. For each company it shows:

- every member, with their EPF number at **that** company, their earnings, 8%, 12%, total EPF and ETF 3%;
- the EPF payable and ETF payable totals;
- a warning for people without an EPF number at that company. Add the number in their profile.

**Export EPF & ETF sheets** downloads both returns for the company, with the registration number and period.

## 11. Bank deposits

![Bank deposits](screenshots/18-bank-deposits.png)

The salary each person receives is their net pay. There is one deposit per person per company, even if they worked at several of that company's sites.

- Click a bank button, such as **People's Bank**, to show only that bank's list. **Export People's Bank** then downloads that bank's deposit list.
- "No bank account" lists people who still need an account in their profile.

![People's Bank list](screenshots/19-bank-peoples.png)

The export has the company, code, name, NIC, bank, bank code, branch, branch code, account number, account name, days, sites and amount. The exact upload file layouts for People's Bank, BOC and other banks will be added once those formats are supplied.

## 12. Payslips

![Payslips](screenshots/20-payslips.png)

Choose the month and site, then click **Print payslips**. Two payslips fit on each A4 page, and you can choose "Save as PDF" in the print window. Each payslip shows:

- the earnings and deductions;
- the employer EPF and ETF;
- the net pay and the bank account it is paid to.

## 13. Settings and users

![Settings](screenshots/21-settings.png)

**Rates:** the EPF 8%/12% and ETF 3% rates, and the default daily rate, profit factor and VAT. Each project can override the daily rate, profit factor and VAT.

**Which earnings count for EPF/ETF:** by default this is basic salary + allowances. Please confirm this with your accountant.

**Saved Excel formats:** the formats saved from the Import page. Delete any that are wrong.

**Backup:** download a complete copy of the data as a file. Admins can also restore from a backup.

**Users (admin only, online version):**

1. Enter the name, email, a password of 8 or more characters, and the role.
2. Click **Add user**.
3. Tell the person their password.

You can change a user's role, remove their access or set a new password at any time.

**My password:** change your own password.

## 14. How the numbers are calculated

These are the formulas from the department sheets:

| Item | Formula |
|---|---|
| Basic | Days × daily rate, unless a basic amount is typed |
| Gross | Basic + allowances + OT + bonus + other earnings |
| EPF employee | 8% of (basic + allowances), deducted from the worker |
| Net pay | Gross − EPF 8% − advance − other deductions |
| EPF employer | 12% of (basic + allowances) |
| ETF | 3% of (basic + allowances) |
| Profit factor | Days × profit per day (Rs 50; Tissamaharama Rs 91.30) |
| Total before VAT | Gross + EPF 12% + ETF 3% + profit |
| VAT | 18% of total before VAT |
| Due from department | Total before VAT + VAT |

## 15. On a phone

![Phone](screenshots/22-mobile.png)

The app works on a phone. The menu moves to the top, and lists turn into cards that are easy to read.

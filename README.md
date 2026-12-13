# eFleet Portal

eFleet is the DPWH Bureau of Equipment (BOE) portal for monthly heavy equipment reports. District and Regional Offices file their ESPMUR and EDAUR here instead of in Excel, and BOE sees every office in one place.

- Live app: https://script.google.com/macros/s/AKfycbxjgJlp7erILvbLyE2xMnPnEIgkTn1WArYm6yMc1Y868_LgmOxSnjiLxDdH4omQVksodg/exec
- Same app on GitHub Pages: https://tenrenti01.github.io/eFleetPortal/

## What it does

- **Sign-in by e-mail code.** Anyone whose e-mail is in the Philippine Geographic Database (PGD) or the eFleet Users list gets a 6-digit code. No Google account needed.
- **Monthly report (ESPMUR Form 1 + EDAUR).** Each office sees its own units, already filled in from its last report. Staff type only this month's days, reading, fuel and repairs. eFleet works out the A days and EDAUR Forms 1 and 2. Only the demand days per equipment type are new input.
- **Approval trail (DO 134 s2016).** Draft → Prepared (Engineer II) → Reviewed (DME or Chief, EOS) → Approved (DE or RD) → Validated (Chief, EMD, district reports only) → Received (BOE). Any step can return the report with a note.
- **All offices board.** Who has filed for the month, by region.
- **Equipment registry.** Search 23,000+ units and open a unit's register, property records and monthly history chart.
- **Team.** Heads of office and BOE add preparers, reviewers and validators.

## Files

| File | What it is |
|---|---|
| `Code.gs` | Apps Script server code: sign-in, reading and saving reports, approvals |
| `App.html` | The app's screen (HTML, CSS and JavaScript) served by Apps Script |
| `index.html` | GitHub Pages page that opens the live app full screen |

## Data

- **Database:** the "eFleet Database" Google Sheet (tabs Reports, UnitMonth, UnitOps, TypeMonth, Equipment, PropertyRecords, Users, Codes, Settings, AuditLog and others). It holds the Excel history from 2017 to September 2026.
- **Offices and officials:** read live from the PGD tab "DPWH Offices and Officers". eFleet keeps no copy of its own.

## Set up or update

1. In Apps Script, keep two files: `Code.gs` and an HTML file named `App` (paste `App.html` into it).
2. Run `setup` once and allow the permissions it asks for.
3. **Deploy → New deployment → Web app**, Execute as **Me**, Who has access **Anyone**.
4. After any change: **Deploy → Manage deployments → Edit → Version: New version → Deploy**, so the same link keeps working.

Optional Settings keys in the sheet: `Admin Emails` (comma list) and `Holidays` (dates as YYYY-MM-DD, skipped when counting the working-day deadlines).

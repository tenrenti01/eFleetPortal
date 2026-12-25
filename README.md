# eFleet Portal

eFleet is the DPWH Bureau of Equipment (BOE) portal for monthly heavy equipment reports. District and Regional Offices file their ESPMUR and EDAUR here instead of in Excel, and BOE sees every office in one place.

- Live app: https://script.google.com/macros/s/AKfycbxjgJlp7erILvbLyE2xMnPnEIgkTn1WArYm6yMc1Y868_LgmOxSnjiLxDdH4omQVksodg/exec
- Same app on GitHub Pages: https://tenrenti01.github.io/eFleetPortal/

## What it does

- **Sign in by region and office.** Like the OKB Portal: pick a region (NCR to XIII, or CO), pick the office, pick who is signing in, then enter the 6-digit code sent to that person's DPWH e-mail. No Google account needed. BOE staff can also sign in by e-mail.
- **The map beside the sign-in card.** On wide screens a map of the Philippines follows the card: a region is picked and the map glides to it, an office is picked and its own area takes colour with the names of its cities and municipalities. Regions and offices can also be picked on the map. Phones and narrow windows show the card alone.
- **Signing in is one movement.** The dots of the page lift off, the map breaks into dots that join them, and together they circle the eFleet logo while the figures are fetched. Then the progress line opens into Home's first card, the logo glides to the header and the dots settle back on the page. Signing out turns that card into the sign-in card. Where the device asks for reduced motion, it is a plain fade.
- **Register office.** An office without an account registers in four steps: office, official @dpwh.gov.ph e-mail (confirmed by code), focal person, and a signed memorandum to the BOE Director (PDF or photo, template provided). BOE approves or returns it on the Registrations screen, and the office is e-mailed either way. Central Office lists only the Bureau of Equipment.
- **Monthly report (ESPMUR Form 1 + EDAUR).** Each office sees its own units, already filled in from its last report. Staff type only this month's days, reading, fuel and repairs. eFleet works out the A days and EDAUR Forms 1 and 2. Only the demand days per equipment type are new input.
- **Approval trail (DO 134 s2016).** Draft → Prepared (Engineer II) → Reviewed (DME or Chief, EOS) → Approved (DE or RD) → Validated (Chief, EMD, district reports only) → Received (BOE). Any step can return the report with a note.
- **All offices board.** Who has filed for the month, by region.
- **Equipment registry.** Search 23,000+ units and open a unit's register, property records and monthly history chart.
- **Team.** The office account, heads of office and BOE add preparers, reviewers and validators.
- **DO 134 forms.** ESPMUR Forms 1 to 3 and EDAUR Forms 1 to 3, printable (long bond) and downloadable as Excel.

## Files

| File | What it is |
|---|---|
| `Code.gs` | Apps Script server code: sign-in, reading and saving reports, approvals |
| `App.html` | The app's screen (HTML, CSS and JavaScript) served by Apps Script |
| `Inspect.html` | The separate screen for inspectors (units, location, status, photos), served by Apps Script |
| `index.html` | GitHub Pages page: plays the opening, then shows the live app full screen |
| `inspect.html` | GitHub Pages page that opens the inspectors' screen |
| `ph-deo-map.json` | The shapes for the sign-in map, made from the PGD tab "DPWH DEOs Borders" (same file as in the OKB Portal). When a border changes in the PGD, make this file again; do not edit it by hand |

## Data

- **Database:** the "eFleet Database" Google Sheet (tabs Reports, UnitMonth, UnitOps, TypeMonth, Equipment, PropertyRecords, Users, Codes, Settings, AuditLog and others). It holds the Excel history from 2017 to September 2026.
- **Offices and officials:** read live from the PGD tab "DPWH Offices and Officers". eFleet keeps no copy of its own.
- **Registrations:** the Registrations tab of the eFleet Database; signed memos are saved in the Drive folder "eFleet Registration Memos".

## Set up or update

1. In Apps Script, keep three files: `Code.gs`, an HTML file named `App` (paste `App.html` into it) and an HTML file named `Inspect` (paste `Inspect.html` into it).
2. Run `setup` once and allow the permissions it asks for.
3. **Deploy → New deployment → Web app**, Execute as **Me**, Who has access **Anyone**.
4. After any change: **Deploy → Manage deployments → Edit → Version: New version → Deploy**, so the same link keeps working.

Optional Settings keys in the sheet: `Admin Emails` (comma list) and `Holidays` (dates as YYYY-MM-DD, skipped when counting the working-day deadlines).

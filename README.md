# eFleet Portal

eFleet is the DPWH Bureau of Equipment (BOE) portal for monthly heavy equipment reports. District and Regional Offices file their ESPMUR and EDAUR here instead of in Excel, and BOE sees every office in one place.

- Live app: https://script.google.com/macros/s/AKfycbxjgJlp7erILvbLyE2xMnPnEIgkTn1WArYm6yMc1Y868_LgmOxSnjiLxDdH4omQVksodg/exec
- Same app on GitHub Pages: https://tenrenti01.github.io/eFleetPortal/

## What it does

- **Sign in by typing the office.** The sign-in page opens with the cursor already in the search box. Whatever is typed lists every office that matches under the box and colours all of them on the map at once ("oriental" gives eight). A region works too ("region 10", "caraga"), and when no office has the name, the cities and towns are searched ("pasay" gives the South Manila DEO). An office can also be picked from the region buttons or on the map. Then pick who is signing in and enter the 6-digit code sent to that person's DPWH e-mail. No Google account needed. BOE staff can also sign in by e-mail. Sign out holds: the page stays on the sign-in card however often it is loaded again. The Google account that owns eFleet comes in by itself until it signs out, and goes back in with "Continue as".
- **The map beside the sign-in card.** On wide screens a map of the Philippines follows the card: a region is picked, the map glides to it and every office in it takes its own colour (the same colour is on its row in the list), an office is picked and its own area lifts off in colour with the names of its cities and municipalities (a Regional Office shows its provinces). Regions and offices can also be picked on the map. Phones and narrow windows show the card alone.
- **Signing in is one movement.** The dots of the page lift off, the map breaks into dots that join them, and together they circle the eFleet logo while the figures are fetched. Then the progress line opens into Home's first card, the logo glides to the header and the dots settle back on the page. Signing out turns that card into the sign-in card. The opening ends the same way: some of the sparks of its two seas of light become the logo, all the others the ring round it, and when the dark opens from the middle that same ring settles as the dots of the first page. Where the device asks for reduced motion, it is a plain fade.
- **Account verification.** A notice on the sign-in card. An office submits its signed letter once, in four steps: office, official @dpwh.gov.ph e-mail (confirmed by code), focal person, and a signed memorandum to the BOE Director (PDF or photo, template provided). BOE approves or returns it on the Account verification screen, and the office is e-mailed either way. An office can sign in once its letter is approved. Central Office lists only the Bureau of Equipment.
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
| `index.html` | GitHub Pages page: plays the opening (8 seconds), then shows the live app full screen. Shortly before its end it sends its ring of sparks to the app (messages `ring`, `lit`, `lift`), which goes on with it: `FLOW.wake` and `FLOW.lift` in `App.html`. While the app is still loading, the ring goes on turning. Typing during the opening ends it and the letters go into the search box. The lines that draw the sparks (`efPen`) are the same in both files: change them together |
| `inspect.html` | GitHub Pages page that opens the inspectors' screen |
| `ph-deo-map.json` | The shapes, provinces, cities and towns for the sign-in map, made from the PGD tab "DPWH DEOs Borders" (same file as in the OKB Portal). When a border changes in the PGD, make this file again; do not edit it by hand |

## Data

- **Database:** the "eFleet Database" Google Sheet (tabs Reports, UnitMonth, UnitOps, TypeMonth, Equipment, PropertyRecords, Users, Codes, Settings, AuditLog and others). It holds the Excel history from 2017 to September 2026.
- **Offices and officials:** read live from the PGD tab "DPWH Offices and Officers". eFleet keeps no copy of its own.
- **Account verifications:** the tab "Registrations" of the eFleet Database (it keeps its first name); signed memos are saved in the Drive folder "eFleet Registration Memos".

## Set up or update

1. In Apps Script, keep three files: `Code.gs`, an HTML file named `App` (paste `App.html` into it) and an HTML file named `Inspect` (paste `Inspect.html` into it).
2. Run `setup` once and allow the permissions it asks for.
3. **Deploy → New deployment → Web app**, Execute as **Me**, Who has access **Anyone**.
4. After any change: **Deploy → Manage deployments → Edit → Version: New version → Deploy**, so the same link keeps working.

Optional Settings keys in the sheet: `Admin Emails` (comma list) and `Holidays` (dates as YYYY-MM-DD, skipped when counting the working-day deadlines).

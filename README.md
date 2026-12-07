# U-WIN Duelist PDF

100% Client-Side static web app (`HTML`, `CSS`, `JS`) for generating **NHM UIP / U-WIN Beneficiary Due List A4 PDF Reports** and **Field Calling & WhatsApp Lists** directly in the browser — ready for **GitHub Pages**.

## Features
- **Zero Backend / Privacy First:** Uploaded Excel files (`.xlsx`, `.xls`) are parsed locally inside your browser using SheetJS; no beneficiary data is sent to any server.
- **Dynamic Sheet Metadata:** Automatically reads `Due list period`, `State`, `District`, `Sub-district`, `Name of Health Facility` (also used for MOIC signature), `Vaccinator Name & Number`, and `Site Name` directly from the Excel sheet.
- **Crisp Devanagari A4 PDF:** Uses the browser's native print-to-PDF engine (`window.print()` with `@media print`) so Hindi text, tables, colors, and page breaks render cleanly.
- **New-Tab Preview:** Open the formatted A4 report in a new tab with a sticky header bar (`Download`, `Close`).
- **Calling & WhatsApp Helper:** Search and filter beneficiaries (`P1`–`P4`), click any mobile number to copy it, dial directly (`tel:`), send pre-filled Hindi reminders on WhatsApp, or copy the message.

## Website Files
- `index.html` — Main 420px static web application UI & SEO metadata
- `style.css` — 420px UI styles + full A4 `@media print` report stylesheet
- `app.js` — Client-side Excel parser (`SheetJS`), logistics/alert analytics, A4 report builder, Preview tab builder, and Calling/WhatsApp helper
- `.nojekyll` — Ensures GitHub Pages serves static files directly

# Site Milestone Register (TowerCo "Signal – Qatar")

Single-file HTML app (`src/index.html`, ~1.4 MB: markup, CSS, JS, embedded data). It was built as a claude.ai artifact, so it expects the artifact runtime (`window.claude.use(...)`).

## Run locally in VS Code
    node dev/serve.js        # then open http://localhost:8080
`dev/claude-shim.js` is a stand-in runtime injected at serve time (src/index.html is not modified):
- `db`: localStorage-backed (`sites` collection, doc id = Site ID; update deep-merges objects, replaces arrays; docs are frozen/read-only like the real runtime)
- `downloads`, `user`: simple browser equivalents
- `assets`, `mcp`, `desktop`: return null (the page falls back gracefully; Google Sheets sync is unavailable locally)
- Console helpers: `__smrDb.export()`, `__smrDb.import(obj)`, `__smrDb.clear()`
Start with an empty register and load data through the page's Import. The importer accepts `.xlsx` files; it does not read `.xlsb` directly. Use the app's blank template for the current format. The legacy `Equipment` sheet remains supported.

Spreadsheet imports show a per-site before/after preview. Sites are selected by default; uncheck any site to skip it before confirming the import. Blank cells leave existing values unchanged. The current equipment layout uses separate `Ooredoo Qatar`, `Vodafone Qatar`, `MOI`, and `Kahramaa` tabs. A populated tenant/site row replaces that tenant's equipment only; empty or missing rows leave it unchanged. Slots are capped at 24 antennas, 25 RRUs, and 60 MW dishes; exports stop rather than silently truncate overflow. Antenna and RRU slots include azimuth and height; MW slots include diameter/model-size and height only. The older `Equipment` sheet replaces the entire equipment list for each site it includes.

The site/power import also supports source structure types, manufacturer/model and exposure (C/D), two generator slots/count/install date, and OPzV batteries (capacity is treated as a direct total Ah value). Milestones are never imported: existing milestone values stay untouched, and new sites start with empty milestones.

To map the OQ Tech Database workbook locally, run:

    powershell -ExecutionPolicy Bypass -File import\map_oq.ps1

The mapper requires desktop Microsoft Excel (for `.xlsb` reading), uses the source workbook read-only, and creates `import\OQ_Tech_Database_Mapped_Import.xlsx`. It creates `Sites` and the four tenant equipment sheets, plus a `Mapping Issues` sheet for unmapped or conflicting source values. It stops without creating the workbook if equipment exceeds the app's supported slot limits. Review the mapped workbook and its notes before importing it into the standalone register.

To replace a previously generated workbook, add `-Force`.

The **Renewals** view lists leases ending within the next three calendar months. Estimated annual rent starts from the entered current rent and applies the annual escalation percentage only for lease-start anniversaries after today and on/before lease end; missing rent, start date, or escalation is shown as unavailable. Each renewal can track a free-text owner, status (Review, Negotiation, Approval, Renewed, Closed), and next action/date. Open statuses require both a next action and date. Tracker fields are app-only and are not included in spreadsheet import/export.

## Standalone HTML
Open `Site_Milestone_Register_Standalone.html` directly in a modern browser. It embeds the local runtime and does not require Node.js or a web server. Data is stored in that browser's local storage under a standalone-specific key; it is not synchronized or shared with other devices or browser profiles. Use the app's export options for backups. Browser privacy settings may limit storage for `file://` pages.

## Layout
- `src/index.html`  current source of truth (latest published version)
- `backups/index.prev.html`  previous build
- `import/`  legacy Excel import template, `mk.py` (openpyxl generator) and `spec.json` (column spec: [key, header, type, required, options, note])
- `tests/`  Playwright scripts used during development. They load a mocked `claude.use` with deep-frozen docs; some paths and fixtures are old and may need adjusting. `srv.js` belongs to an abandoned RISA experiment.
- `dev/`  local server and runtime shim

## Notes for continuing development
- Site doc keys: `hlname, hlrent, hlfreq, hlstart, hlend, hlesc, hlnote` (head lease); `pw.encl` (enclosure types) with parallel `pw.ed` array of `{m,l,w}`; `bill.*` (billing inputs); `ms` (milestone dates `{p,a,n}`).
- Never mutate objects returned by `d.data()`; copy first.
- In the artifact, writes go through `enqueue()`; capabilities declared on publish: assets, db, desktop, downloads, mcp (Google Sheets), user.
- If you later split the file into modules, keep the embedded dataset sections intact; they are large.

## RISA Tower structural analysis
On the Civil Works tabs (6 for ground-based towers, 7 for rooftop) the register shows a **Structural analysis (RISA Tower)** card. It sends the site's tower model and installed antennas, RRUs and MW dishes (model, height, azimuth) to a local RISA API and shows the utilization ratios and a link to the RISA report.

- Works only in the installed Claude desktop app with full access allowed (the page manifest requests `full-access`). In a normal browser the card shows a note instead.
- Set the RISA tower model (.eri) and the RISA API folder on the card. Items missing a model, height or azimuth are skipped and listed as warnings.
- A ratio at or below 1.00 is not a design sign-off: review the full RISA results.
- Code: the RISA block inside the module script at the end of `index.html`, and the `window.risaCard` call in `structPanel`.

## Export All
The Export menu has **Export All: one row per site, every tab (.xlsx)**. It writes `Export_All.xlsx` with one sheet and one row per site. Columns follow the register's tab order and each header starts with the tab name. Milestone tabs give Planned date, Actual date, Status, Notes and Documents per milestone; Search Ring adds up to eight candidates; Tenant Equipment gives counts, EPA and one equipment-list cell per tenant.

## Billing export
The Export menu has **Billing export: charges for a chosen month (.xlsx)**. Pick a billing month and it writes `Billing_<month>.xlsx` with four sheets: **Invoice lines** (one row per site and charge, with the calculation), **Site summary** (one row per site with every charge, the billing inputs and warnings), **Totals** (grand totals and totals by site category and region) and **Rates** (the rate table used). Charges come from the same calculation as each site's Billing tab; sites with missing billing inputs are flagged in the Warnings column.

## Ooredoo EPA export
The Export menu has **Ooredoo EPA export: equipment EPA per site, missing antennas in red (.xlsx)**. It writes `Ooredoo_EPA.xlsx` with three sheets: **EPA by item** (one row per Ooredoo equipment line per site: model, units, mounting height, azimuth, dimensions, EPA and normalized EPA), **Site summary** (one row per site with totals) and **Not in antenna database** (each missing antenna model with units and sites). Antenna entries whose model is not in the antenna database are highlighted in red.

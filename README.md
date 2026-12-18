# CellPing — alerts & daily digest for Google Sheets™

Get an email or a Telegram message when a row in your sheet matches a rule:
low stock, an invoice past due, an empty "owner" cell, a status that turns to "Done".

- **Rules without formulas**: pick sheet, column and condition (`>`, `<`, `=`, contains, empty, not empty, date due within N days).
- **No spam**: a row alerts once; it alerts again only if it stops matching and later matches again.
- **Daily digest** at 8:00 instead of one message per change (Pro).
- **Telegram** delivery with your own bot (Pro). Email goes to your Google account.
- Number parsing works with EU (`1.250,50`) and US (`1,250.50`) formats.

## How it works
| File | Role |
|---|---|
| `src/Rules.js` | Pure rules engine (evaluate, de-duplicate, validate, build message). No Google services, fully unit-tested. |
| `src/Code.js` | Apps Script glue: menu, sidebar API, settings in UserProperties, hourly + daily triggers, MailApp and Telegram. |
| `src/Sidebar.html` | Sidebar UI (no inline handlers, text set with `textContent`). |
| `src/appsscript.json` | Manifest with the scopes listed below. |

Settings are stored per spreadsheet in the user's own properties, because add-on time triggers run without an active document. Add-on time triggers run at most once an hour, so "instant" means "checked hourly".

## Tests
```
node --test test/*.test.js   # 12 tests: rules engine + end-to-end run with fake Apps Script services
```

## Install as your own copy (no Marketplace)
1. Open a Google Sheet → Extensions → Apps Script.
2. Create files `Rules`, `Code` and an HTML file `Sidebar`, paste the contents of `src/`, and replace `appsscript.json` (Project settings → show manifest).
3. Reload the sheet → Extensions → CellPing → Open CellPing.

## Scopes and why
- `spreadsheets`: read the watched sheets from the hourly trigger (`openById`).
- `script.container.ui`: menu and sidebar.
- `script.scriptapp`: create the hourly and daily triggers.
- `script.send_mail`: send the alert email to you.
- `script.external_request`: Telegram API only (`urlFetchWhitelist`).
- `userinfo.email`: know where to send the email.

## License
MIT

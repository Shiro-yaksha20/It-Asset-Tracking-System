# IT Asset Tracking System

A self-contained Google Apps Script system for tracking company IT hardware —
laptops, desktops, and printers — using Google Forms as the data-entry layer
and a single Google Sheet as the database.

No external hosting, no database server, no monthly cost. It runs entirely
inside your Google Workspace.

---

## How it works

The script generates **7 Google Forms**, all writing into **one spreadsheet**.
A single trigger listens for form submissions, figures out which form was
used, and routes the data into the right place automatically.

| Form | Purpose |
|---|---|
| 1. Asset Registration | Register a brand-new device (IT use only) |
| 2. Asset Update | Reassign a device to a new user / department |
| 3. Repair Log | Log a repair or service event |
| 4. Location / Department Change | Move a device without changing its user |
| 5. Monthly Verification | Routine check-in — confirms device is present & working |
| 6. Employee Exit | Process a device return when someone leaves |
| 7. Hardware Specs | Record CPU/RAM/storage/OS details for an asset |

The spreadsheet also gets 4 master tabs, maintained automatically:

- **Assets** — the live master list of every device
- **Users** — optional manual roster of staff
- **Change History** — full audit trail of every update (who, what, when)
- **Repair History** — consolidated log of all repairs

There's also a **Bulk Import** tab/flow for onboarding your existing device
inventory in one batch, instead of submitting the registration form
one device at a time.

---

## Setup

### 1. Configure

Open `src/Config.gs` and edit the `CONFIG` object:

```javascript
var CONFIG = {
  ORG_NAME: "Your Company Name",
  IT_EMAIL: "your-it-email@company.com",
  DEPARTMENTS: [ /* your departments */ ],
  LOCATIONS:   [ /* your offices/sites */ ],
  BRANDS:      [ /* device brands you want in the dropdown */ ]
};
```

This is the **only file you need to edit**. Nothing else in the project
should need changes for a standard deployment.

### 2. Deploy to Google Apps Script

**Option A — copy/paste (no tooling required):**

1. Go to [script.google.com](https://script.google.com) → New project
2. Delete the default `Code.gs` content
3. Create one script file per file in `src/` (matching names) and paste in
   the contents
4. Save

**Option B — [clasp](https://github.com/google/clasp) (recommended for git):**

```bash
npm install -g @google/clasp
clasp login
clasp create --title "IT Asset Tracking" --type standalone
clasp push
```

This generates a `.clasp.json` with your real script ID. It's gitignored on
purpose — see `.clasp.json.example` for the expected shape if you're setting
it up manually. `.claspignore` is already configured so `clasp push` only
sends the `.gs` files and manifest, not the README/license/sample data.

### 3. Run the setup functions, in order

From the Apps Script editor, select the function from the dropdown and
click **Run**. Approve the permissions prompt the first time.

1. `createAllForms` — creates the 7 forms + master spreadsheet, and remembers
   which spreadsheet it made. Check the execution log for the links.
   The log also shows a **link for QR labels**, see below.
2. `setupTriggers` — activates automatic routing for form submissions, and a
   monthly mail to IT with the devices nobody has checked yet.
3. `setupBulkImportTab` — (optional) creates the Bulk Import tab if you
   want to onboard existing inventory in bulk.

### 4. (Optional) Bulk import existing inventory

1. Run `setupBulkImportTab`
2. Paste your existing device list into the Bulk Import tab (columns A–I).
   See [`sample-data/sample-bulk-import.csv`](sample-data/sample-bulk-import.csv)
   for the expected column layout and format (fake example data, safe to
   open/paste directly into the tab as a test run before using real data).
3. Fill in the **Status** column (usually `Active`)
4. Run `processBulkImport` — this assigns Asset IDs and pushes everything
   into the Assets tab. Rows with a mistake turn red and say what is wrong in
   column N. Fix them and run it again, finished rows are not added twice.
5. Run `clearBulkImportTab` before the next batch. Rows that are not imported
   yet stay.

### 5. (Optional) QR labels

The log of `createAllForms` shows a link that ends in `{id}`. Paste it into the
[Asset Label Generator](https://github.com/Shiro-yaksha20/Asset-Label-Generator)
as the QR code link, and give it your Assets tab as a file. Scanning a label
then opens the monthly check with the Asset ID filled in.

---

## When something does not match

Every form asks for the Asset ID and the serial number. If they do not belong
together, or the Asset ID does not exist, nothing changes in the Assets tab.
The response turns red, column **IT Status** says why, and IT gets a mail.

A monthly check never moves a device. If the user, department or location on the
form differ from the Assets tab, the response turns red and shows the difference.

---

## Updating from an older version

Replace the script files and run `setupTriggers` once more. Do not run
`createAllForms` again: your forms and your spreadsheet stay as they are.

---

## Project structure

```
appsscript.json         Apps Script manifest
.clasp.json.example     Template for clasp config (real one is gitignored)
.claspignore             Limits `clasp push` to script files only
src/
  Config.gs               ← customize this for your org
  Setup.gs                 Creates the spreadsheet, forms, and master tabs
  Forms.gs                  Builds all 7 form definitions
  Triggers.gs                Form-submit router + per-form handlers
  Helpers.gs                  Shared utility functions
  BulkImport.gs                Bulk import tab + processing logic
sample-data/
  sample-bulk-import.csv        Example rows for the Bulk Import tab
tests/
  fake-google.js                Stand-in for Google Sheets and Forms
  handlers.test.js              The form handlers
  setup.test.js                 Setup, forms and bulk import
```

Run the tests with Node 22, nothing to install:

```
node --test tests/*.test.js
```


## Asset ID scheme

Assets are auto-numbered by device type:

- Laptops → `LT001`, `LT002`, ...
- Desktops → `DT001`, `DT002`, ...
- Printers → `PR001`, `PR002`, ...

IDs are generated by scanning the highest existing number in the Assets
tab, so it's safe to mix form submissions and bulk imports. Submissions are
handled one at a time, so two people registering at once get different IDs.

---

## Notes

- All forms use `setCollectEmail(true)`, so submitters must be signed in to
  a Google account in your Workspace domain (or the form owner's domain,
  depending on your Forms sharing settings).
- The Apps Script trigger runs as the user who ran `setupTriggers` — make
  sure that account has edit access to the spreadsheet long-term.
- Timezone defaults to UTC in `appsscript.json` — change it to your org's
  timezone if timestamps matter for your reporting.

## License

MIT — see [LICENSE](LICENSE).

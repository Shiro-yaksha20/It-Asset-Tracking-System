// Runs the real form handlers against a tiny in-memory sheet.
// node --test
const test = require("node:test");
const assert = require("node:assert");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

class Sheet {
  constructor(name, rows = []) { this.name = name; this.rows = rows; }
  getName() { return this.name; }
  getLastColumn() { return Math.max(0, ...this.rows.map((r) => r.length)); }
  getDataRange() { return { getValues: () => this.rows.map((r) => [...r]) }; }
  appendRow(row) { this.rows.push(row); }
  getRange(row, col, height = 1, width = 1) {
    const cell = {
      getValues: () => [Array.from({ length: width }, (_, i) => this.rows[row - 1][col - 1 + i] ?? "")],
      setValue: (v) => { (this.rows[row - 1] ??= [])[col - 1] = v; return cell; },
      setFontWeight: () => cell,
      setBackground: () => cell,
    };
    return cell;
  }
}

function load() {
  const app = {
    Logger: { log() {} },
    GmailApp: { sendEmail: (to, subject, body) => { app.mail.push(subject + body); } },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => "saved-id" }) },
    // Standalone project: there is no active spreadsheet
    SpreadsheetApp: { getActiveSpreadsheet: () => null, openById: () => ({ getSheetByName: (n) => app.sheets[n] }) },
    mail: [],
    sheets: {},
  };
  vm.createContext(app);
  for (const file of ["Config", "Helpers", "Triggers"]) {
    vm.runInContext(fs.readFileSync(path.join(__dirname, `../src/${file}.gs`), "utf8"), app);
  }
  for (const name of Object.values(app.TABS)) app.sheets[name] = new Sheet(name, [["Header"]]);
  return app;
}

function submit(app, tab, answers) {
  const sheet = app.sheets[tab];
  sheet.rows.push(["answer"]);
  const row = sheet.rows.length;
  const namedValues = Object.fromEntries(Object.entries(answers).map(([k, v]) => [k, [v]]));
  app.onAnyFormSubmit({ range: { getSheet: () => sheet, getRow: () => row }, namedValues });
  assert.deepEqual(app.mail.filter((m) => m.includes("Script Error")), []);
}

const register = (app, serial) => submit(app, app.TABS.FORM1, {
  "Email Address": "it@example.com", "Device type": "Laptop", "Serial number": serial,
  "Brand / manufacturer": "Dell", "Model name (if known)": "", "Assigned user (full name)": "Asha",
  "Department": "IT", "Location": "Office", "Device status": "Active", "Notes": "",
});

test("registrations get their own IDs and reuse one Asset ID column", () => {
  const app = load();
  register(app, "sn1");
  register(app, "sn2");
  assert.deepEqual(app.sheets[app.TABS.ASSETS].rows.slice(1).map((r) => r[0]), ["LT001", "LT002"]);
  assert.deepEqual(app.sheets[app.TABS.FORM1].rows[0], ["Header", "Asset ID"]);
});

test("a serial that exists already is refused", () => {
  const app = load();
  register(app, "sn1");
  register(app, "SN1 ");
  assert.equal(app.sheets[app.TABS.ASSETS].rows.length, 2);
  assert.match(app.mail[0], /Duplicate Serial/);
});

test("an update records who made it and why", () => {
  const app = load();
  register(app, "sn1");
  submit(app, app.TABS.FORM2, {
    "Email Address": "hr@example.com", "Asset ID": "lt001", "Serial number": "sn1",
    "New user (full name)": "Ravi", "New department": "Finance", "New location": "Office", "New status": "Active",
    "Reason for change": "New joiner",
  });
  const asset = app.sheets[app.TABS.ASSETS].rows[1];
  assert.deepEqual([asset[5], asset[6], asset[7], asset[8]], ["Ravi", "Finance", "Office", "Active"]);
  const log = app.sheets[app.TABS.CHANGE_HISTORY].rows.at(-1);
  assert.equal(log[6], "hr@example.com");
  assert.match(log[5], /Reason: New joiner/);
});

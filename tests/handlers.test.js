// Runs the real scripts against tests/fake-google.js: node --test
const test = require("node:test");
const assert = require("node:assert/strict");
const load = require("./fake-google.js");

const COLUMN = { id: 0, type: 1, serial: 2, brand: 3, model: 4, user: 5, dept: 6, location: 7, status: 8, printer: 9, registered: 10, updated: 11, notes: 12, verified: 13 };
const asset = (app, row = 1) => { const r = app.tab("ASSETS").rows[row] || []; return Object.fromEntries(Object.entries(COLUMN).map(([k, i]) => [k, r[i] ?? ""])); };
const history = (app) => app.tab("CHANGE_HISTORY").rows.slice(1);
const subjects = (app) => app.mail.map((m) => m.subject);
const register = (app, serial, extra = {}) => app.submit("FORM1", {
  "Email Address": "it@example.com", "Device type": "Laptop", "Serial number": serial, "Brand / manufacturer": "Dell", "Model name (if known)": "",
  "Assigned user (full name)": "Asha", "Department": "IT", "Location": "Office", "Device status": "Active", "Notes": "", ...extra,
});
const update = (app, extra = {}) => app.submit("FORM2", {
  "Email Address": "hr@example.com", "Asset ID": "LT001", "Serial number": "SN1", "New user (full name)": "Ravi", "New department": "Finance",
  "New location": "Branch", "New status": "Active", "Reason for change": "New joiner", ...extra,
});
const verify = (app, extra = {}) => app.submit("FORM5", {
  "Email Address": "asha@example.com", "Asset ID": "LT001", "Serial number": "SN1", "Current user (full name)": "Asha", "Current department": "IT", "Current location": "Office",
  "Is the device working properly?": "Yes — no issues", "Is the device physically present at this location?": "Yes — device is here", ...extra,
});
const leave = (app, condition, extra = {}) => app.submit("FORM6", {
  "Email Address": "it@example.com", "Asset ID": "LT001", "Serial number": "SN1", "Employee name (leaving)": "Asha", "Device condition at return": condition, ...extra,
});

test("registrations get their own IDs and reuse one Asset ID column", () => {
  const app = load();
  assert.equal(register(app, "sn1")["Asset ID"], "LT001");
  assert.equal(register(app, "sn2")["Asset ID"], "LT002");
  assert.equal(register(app, "sn3", { "Device type": "Printer", "Printer type": "A4 Colour" })["Asset ID"], "PR001");
  assert.equal(app.tab("FORM1").rows[0].filter((h) => h === "Asset ID").length, 1);
  assert.deepEqual(app.mail, []);
});

test("everything is saved before the next submission may start", () => {
  const app = load();
  let savedWhileLocked = false;
  app.SpreadsheetApp.flush = () => { savedWhileLocked = app.locked; };
  register(app, "sn1");
  assert.equal(savedWhileLocked, true);
});

test("a serial that exists already is refused", () => {
  const app = load();
  register(app, "sn1");
  assert.match(register(app, "SN1 ")["IT Status"], /DUPLICATE/);
  assert.equal(app.tab("ASSETS").getLastRow(), 2);
  assert.match(subjects(app)[0], /Duplicate Serial/);
});

test("serial numbers and names are stored exactly as typed", () => {
  const app = load();
  for (const serial of ["0012345", "490154203237518", "5E10", "12-05"]) register(app, serial);
  assert.deepEqual([1, 2, 3, 4].map((r) => asset(app, r).serial), ["0012345", "490154203237518", "5E10", "12-05"]);
  assert.match(register(app, "0012345")["IT Status"], /DUPLICATE/);
});

test("a formula in an answer stays text", () => {
  const app = load();
  const formula = '=IMPORTXML("https://evil.example","//a")';
  register(app, "sn1", { "Assigned user (full name)": formula, "Notes": formula, "Model name (if known)": formula });
  update(app, { "New user (full name)": formula, "Reason for change": formula });
  leave(app, "Good — ready to reassign", { "Employee name (leaving)": formula });
  app.submit("FORM3", { "Asset ID": "LT001", "Serial number": "SN1", "Description of issue": formula, "Work done": formula, "Repaired by": formula, "Device status after repair": "Still in repair" });
  for (const name of ["ASSETS", "CHANGE_HISTORY", "REPAIR_HISTORY"]) {
    for (const cell of app.tab(name).rows.flat()) assert.ok(!cell?.formula, `${name}: ${JSON.stringify(cell)}`);
  }
  assert.equal(asset(app).notes, formula);
});

test("a laptop has no printer type, and questions Google leaves out do no harm", () => {
  const app = load();
  register(app, "sn1", { "Printer type": "A4 Colour" });
  assert.equal(asset(app).printer, "");
  const answer = app.submit("FORM1", { "Device type": "Desktop", "Serial number": "sn2" });
  assert.equal(answer["Asset ID"], "DT001");
  assert.equal(asset(app, 2).status, "Active");
});

test("an update records who made it and why", () => {
  const app = load();
  register(app, "sn1");
  update(app, { "Asset ID": " lt001 ", "Serial number": "sn1" });
  const { user, dept, location, status } = asset(app);
  assert.deepEqual([user, dept, location, status], ["Ravi", "Finance", "Branch", "Active"]);
  assert.equal(history(app).at(-1)[6], "hr@example.com");
  assert.match(history(app).at(-1)[5], /Reason: New joiner/);
});

test("SPARE as a user means nobody has the device", () => {
  const app = load();
  register(app, "sn1", { "Assigned user (full name)": "spare" });
  assert.equal(asset(app).user, "");
  update(app, { "New user (full name)": "Ravi" });
  update(app, { "New user (full name)": "SPARE", "New status": "Spare" });
  assert.equal(asset(app).user, "");
});

test("a wrong Asset ID or serial number is never dropped in silence", () => {
  const forms = {
    FORM2: { "New user (full name)": "Ravi", "New status": "Active" },
    FORM3: { "Device status after repair": "Cannot be fixed — scrapped", "Work done": "x" },
    FORM4: { "New location": "Branch", "New department": "Finance" },
    FORM5: { "Is the device working properly?": "Not working — needs immediate attention", "Is the device physically present at this location?": "No — device is missing/lost" },
    FORM6: { "Device condition at return": "Good — ready to reassign" },
    FORM7: { "Processor (CPU)": "Intel Core i5" },
  };
  for (const [form, answers] of Object.entries(forms)) {
    for (const [id, serial, reason] of [["LT999", "SN1", /LT999/], ["LT001", "OTHER", /serial/i]]) {
      const app = load();
      register(app, "sn1");
      const before = asset(app);
      const answer = app.submit(form, { "Asset ID": id, "Serial number": serial, ...answers });
      assert.match(answer["IT Status"], reason, `${form} ${id}`);
      assert.equal(app.mail.length, 1, `${form} ${id} mails IT once`);
      assert.deepEqual(asset(app), before, `${form} ${id} leaves the asset alone`);
      if (form === "FORM3") assert.equal(app.tab("REPAIR_HISTORY").getLastRow(), 2, "the repair itself is still logged");
    }
  }
});

test("a repair changes the status and shows up in the history", () => {
  for (const [outcome, status] of [["Fixed — returned to user", "Active"], ["Fixed — marked Spare", "Spare"], ["Still in repair", "In Repair"], ["Cannot be fixed — scrapped", "Scrapped"]]) {
    const app = load();
    register(app, "sn1", { "Device status": "Lost" });
    app.submit("FORM3", { "Email Address": "it@example.com", "Asset ID": "LT001", "Serial number": "SN1", "Device status after repair": outcome });
    assert.equal(asset(app).status, status);
    assert.equal(asset(app).user, status === "Spare" ? "" : "Asha");
    assert.match(history(app).at(-1).join("|"), new RegExp(`Lost.*${status}.*it@example.com.*Form 3`));
  }
});

test("a monthly check is stamped, and what it finds is recorded", () => {
  const app = load();
  register(app, "sn1");
  assert.equal(verify(app)["IT Status"] ?? "", "");
  assert.ok(asset(app).verified.getTime());
  assert.equal(app.tab("ASSETS").rows[0][COLUMN.verified], "Last Verified");
  assert.equal(history(app).length, 1, "nothing changed, nothing to log");

  assert.match(verify(app, { "Current user (full name)": "Ravi", "Current location": "Branch" })["IT Status"], /user.*Asha.*Ravi.*location.*Office.*Branch/i);
  assert.equal(asset(app).user, "Asha", "a check only reports, it does not reassign");

  verify(app, { "Is the device physically present at this location?": "No — device is missing/lost" });
  assert.equal(asset(app).status, "Lost");
  assert.match(subjects(app).at(-1), /MISSING/);
  assert.match(history(app).at(-1).join("|"), /Active.*Lost.*Form 5/);

  verify(app);
  assert.equal(asset(app).status, "Active", "a lost device that is back is no longer lost");
  verify(app, { "Is the device working properly?": "Not working — needs immediate attention" });
  assert.equal(asset(app).status, "In Repair");
});

test("a device that was not returned keeps its last user", () => {
  const app = load();
  register(app, "sn1");
  leave(app, "Missing / not returned");
  assert.deepEqual([asset(app).user, asset(app).status], ["Asha", "Lost"]);
  assert.doesNotMatch(history(app).at(-1)[5], /SPARE/);
  assert.match(subjects(app).at(-1), /MISSING/);
});

test("a returned device is free again", () => {
  for (const [condition, status] of [["Good — ready to reassign", "Spare"], ["Needs repair before reassigning", "In Repair"], ["Damaged — needs assessment", "In Repair"]]) {
    const app = load();
    register(app, "sn1");
    leave(app, condition);
    assert.deepEqual([asset(app).user, asset(app).status], ["", status]);
  }
});

test("an error is mailed with the form and row, and marked there", () => {
  const app = load();
  app.tab("ASSETS").name = "renamed by accident";
  const answer = register(app, "sn1");
  assert.match(answer["IT Status"], /ERROR/);
  assert.match(app.mail[0].body, /Form 1, row 2/);
});

test("the monthly report lists devices nobody checked this month", () => {
  const app = load();
  register(app, "sn1");
  register(app, "sn2", { "Assigned user (full name)": "Ravi" });
  register(app, "sn3", { "Device status": "Scrapped" });
  verify(app);
  app.sendVerificationReport();
  assert.match(app.mail.at(-1).body, /LT002.*Ravi/);
  assert.doesNotMatch(app.mail.at(-1).body, /LT001|LT003/);
  verify(app, { "Asset ID": "LT002", "Serial number": "SN2", "Current user (full name)": "Ravi" });
  app.sendVerificationReport();
  assert.match(app.mail.at(-1).subject, /all/i);
});

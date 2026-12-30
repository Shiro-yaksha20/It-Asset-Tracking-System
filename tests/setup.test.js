const test = require("node:test");
const assert = require("node:assert/strict");
const load = require("./fake-google.js");

const ROW = ["", "Asha", "IT", "Office", "Laptop", "", "SN1", "Dell", "", "Active", ""];
const paste = (app, rows) => app.tab("BULK_IMPORT").put(2, 1, rows);
const importing = () => { const app = load(); app.setupBulkImportTab(); return app; };
const serials = (app) => app.tab("ASSETS").rows.slice(1).map((r) => r[2]);

test("all tabs get their names in any language", () => {
  for (const language of [undefined, { first: "Tabellenblatt1", responses: "Formularantworten" }]) {
    const app = load({ language });
    assert.deepEqual(app.book.getSheets().map((s) => s.name).sort(), ["Assets", "Change History", "Form 1", "Form 2", "Form 3", "Form 4", "Form 5", "Form 6", "Form 7", "Repair History", "Users"]);
  }
});

test("running the setup twice does not replace the spreadsheet in use", () => {
  const app = load();
  assert.throws(() => app.createAllForms(), /already/i);
  assert.equal(Object.keys(app.books).length, 1);
  assert.equal(app.forms.length, 7);
});

test("every question a handler reads is on its form", () => {
  const app = load();
  const source = require("node:fs").readFileSync(require("node:path").join(__dirname, "../src/Triggers.gs"), "utf8");
  const titles = new Set(app.forms.flatMap((f) => f.items.map((i) => i.title)));
  const read = [...source.matchAll(/answer\(response, "([^"]+)"\)/g)].map((m) => m[1]);
  assert.ok(read.length > 20);
  for (const title of read) assert.ok(titles.has(title), title);
});

test("laptops and desktops skip the printer page", () => {
  const item = load().forms[0].items.find((i) => i.title === "Device type");
  assert.deepEqual([...item.choices], ["Laptop", "Desktop", "Printer"]);
  assert.deepEqual([...item.pages], ["Device details", "Device details", "Printer details"]);
});

test("the setup prints a link for QR labels", () => {
  const app = load();
  assert.ok(app.log.some((line) => /https:\/\/forms\/\S+entry\.1=\{id\}/.test(line)));
});

test("triggers are not doubled, and other triggers stay", () => {
  const app = load();
  app.ScriptApp.newTrigger("somethingElse").create();
  app.setupTriggers();
  app.setupTriggers();
  assert.deepEqual(app.triggers.map((t) => t.name).sort(), ["onAnyFormSubmit", "sendVerificationReport", "somethingElse"]);
});

test("a bulk import fills Assets, history and the marks", () => {
  const app = importing();
  paste(app, [ROW, [...ROW.with(4, "PRINTER").with(6, "0099").with(9, "active").with(5, "A4 Colour")], ROW.with(6, "sn1 "), ROW.with(6, ""), ROW.with(6, "SN5").with(4, "Tablet"), ROW.with(6, "SN6").with(9, "Broken")]);
  app.processBulkImport();
  const assets = app.tab("ASSETS").rows.slice(1);
  assert.deepEqual(assets.map((r) => [r[0], r[1], r[2], r[8]]), [["LT001", "Laptop", "SN1", "Active"], ["PR001", "Printer", "0099", "Active"]]);
  assert.ok(assets[0][10].getTime());
  assert.equal(app.tab("CHANGE_HISTORY").getLastRow(), 3);
  const marks = app.tab("BULK_IMPORT").rows.slice(1).map((r) => r[13]);
  assert.deepEqual(marks.slice(0, 2), ["YES", "YES"]);
  assert.match(marks[2], /DUPLICATE.*LT001/);
  for (const mark of marks.slice(3)) assert.match(mark, /ERROR/);
  assert.match(app.log.at(-1), /Imported: 2/);
  app.processBulkImport();
  assert.equal(app.tab("ASSETS").getLastRow(), 3, "running it again adds nothing");
});

test("no device is lost when a bulk import is stopped halfway", () => {
  for (let stop = 1; stop < 40; stop += 1) {
    const app = importing();
    paste(app, Array.from({ length: 8 }, (_, i) => ROW.with(6, `SN${i}`)));
    const start = app.calls;
    app.onCall = (n) => { if (n === start + stop) throw new Error("Exceeded maximum execution time"); };
    let stopped = false;
    try { app.processBulkImport(); } catch { stopped = true; }
    app.onCall = null;
    app.processBulkImport();
    assert.deepEqual(serials(app).sort(), Array.from({ length: 8 }, (_, i) => `SN${i}`), `stopped at call ${stop}`);
    if (!stopped) return assert.ok(stop > 3);
  }
});

test("a bulk import needs few calls, however long the list is", () => {
  const app = importing();
  paste(app, Array.from({ length: 400 }, (_, i) => ROW.with(6, `SN${i}`)));
  const before = app.calls;
  app.processBulkImport();
  assert.equal(app.tab("ASSETS").getLastRow(), 401);
  assert.ok(app.calls - before < 30, `${app.calls - before} calls`);
});

test("a bulk import takes its turn like the forms do", () => {
  const app = importing();
  paste(app, [ROW]);
  let locked;
  app.onCall = () => { locked = app.locked; };
  app.processBulkImport();
  assert.equal(locked, true);
  assert.equal(app.locked, false);
});

test("clearing the import tab keeps rows that are not imported, and the dropdowns", () => {
  const app = importing();
  paste(app, [ROW, ROW.with(6, "")]);
  app.processBulkImport();
  app.clearBulkImportTab();
  const rows = app.tab("BULK_IMPORT").rows.slice(1).filter((r) => r.some(Boolean));
  assert.equal(rows.length, 1);
  assert.match(rows[0][13], /ERROR/);
});

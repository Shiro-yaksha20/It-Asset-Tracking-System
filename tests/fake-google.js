// A small stand-in for the Google services the scripts use, kept in memory.
// It copies the parts of Google Sheets that matter here: a text that looks like a number, a date or a
// formula is changed when it is written, unless it starts with an apostrophe or the cell holds plain text.
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

function store(value, plainText) {
  if (typeof value !== "string" || plainText) return value;
  if (value.startsWith("'")) return value.slice(1);
  if (value.startsWith("=")) return { formula: value };
  if (/^[+-]?\d+(\.\d+)?(e[+-]?\d+)?$/i.test(value)) return Number(value);
  if (/^\d{1,2}[/-]\d{1,2}([/-]\d{2,4})?$/.test(value)) return new Date(2026, 0, 1);
  return value;
}

class Sheet {
  constructor(name, book) {
    Object.assign(this, { name, book, id: ++book.app.ids, rows: [], formats: {}, backgrounds: [], validations: 0, maxRows: 1000, frozen: 0 });
  }
  getName() { return this.name; }
  setName(name) { this.name = name; return this; }
  getSheetId() { return this.id; }
  getParent() { return this.book; }
  getLastColumn() { return Math.max(0, ...this.rows.map((r) => (r || []).findLastIndex((v) => v !== "" && v !== undefined) + 1)); }
  getLastRow() { return this.rows.findLastIndex((r) => (r || []).some((v) => v !== "" && v !== undefined)) + 1; }
  getMaxRows() { return this.maxRows; }
  getDataRange() { return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
  appendRow(row) { this.book.app.call(); this.put(this.getLastRow() + 1, 1, [row]); return this; }
  setFrozenRows(n) { this.frozen = n; }
  setColumnWidth() {}
  put(row, col, values) {
    values.forEach((line, y) => line.forEach((value, x) => {
      const plain = this.formats[col + x] === "@";
      (this.rows[row - 1 + y] ??= [])[col - 1 + x] = store(value, plain);
    }));
  }
  getRange(row, col, height = 1, width = 1) {
    if (typeof row === "string") { col = row.charCodeAt(0) - 64; row = Number(row.slice(1)); }
    if (height < 1 || width < 1) throw new Error("The number of rows in the range must be at least 1.");
    const at = (y, x) => this.rows[row - 1 + y]?.[col - 1 + x] ?? "";
    const grid = (read) => Array.from({ length: height }, (_, y) => Array.from({ length: width }, (_, x) => read(y, x)));
    const range = {
      getRow: () => row,
      getSheet: () => this,
      getValues: () => { this.book.app.call(); return grid(at); },
      getValue: () => at(0, 0),
      setValue: (v) => { this.book.app.call(); this.put(row, col, grid(() => v)); return range; },
      setValues: (v) => {
        this.book.app.call();
        if (v.length !== height || v.some((line) => line.length !== width)) throw new Error("The data does not match the range.");
        this.put(row, col, v);
        return range;
      },
      setBackground: (c) => { this.book.app.call(); grid((y, x) => { (this.backgrounds[row - 1 + y] ??= [])[col - 1 + x] = c; }); return range; },
      setBackgrounds: (v) => { this.book.app.call(); v.forEach((line, y) => line.forEach((c, x) => { (this.backgrounds[row - 1 + y] ??= [])[col - 1 + x] = c; })); return range; },
      setNumberFormat: (f) => { for (let x = 0; x < width; x += 1) this.formats[col + x] = f; return range; },
      setDataValidation: () => { this.validations += 1; return range; },
      setFontWeight: () => range,
      setFontColor: () => range,
      setNote: () => range,
      clearContent: () => { this.put(row, col, grid(() => "")); return range; },
    };
    return range;
  }
}

class Book {
  constructor(app, name, firstTab) { Object.assign(this, { app, name, id: `book-${++app.ids}`, sheets: [] }); this.sheets.push(new Sheet(firstTab, this)); }
  getId() { return this.id; }
  getUrl() { return `https://sheets/${this.id}`; }
  getSheets() { return [...this.sheets]; }
  getSheetByName(name) { return this.sheets.find((s) => s.name === name) || null; }
  insertSheet(name) { const sheet = new Sheet(name, this); this.sheets.push(sheet); return sheet; }
  deleteSheet(sheet) { this.sheets = this.sheets.filter((s) => s !== sheet); }
}

// language: what Google calls the tabs it makes. onCall: runs before each call that changes or reads cells.
module.exports = function load({ language = { first: "Sheet1", responses: "Form Responses" } } = {}) {
  const properties = {};
  const books = {};
  const forms = [];
  const app = {
    ids: 0, calls: 0, onCall: null, mail: [], log: [], triggers: [], forms, books, properties, flushed: 0, locked: false,
    call() { app.calls += 1; app.onCall?.(app.calls); },
    Logger: { log: (text) => app.log.push(String(text)) },
    GmailApp: { sendEmail: (to, subject, body) => { app.mail.push({ to, subject, body }); } },
    Utilities: { sleep() {}, formatDate: (d) => d.toISOString().slice(0, 7) },
    Session: { getScriptTimeZone: () => "Etc/UTC" },
    LockService: { getScriptLock: () => ({ waitLock() { app.locked = true; }, releaseLock() { app.locked = false; } }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => properties[k] ?? null, setProperty: (k, v) => { properties[k] = v; }, deleteProperty: (k) => { delete properties[k]; } }) },
    SpreadsheetApp: {
      create: (name) => { const book = new Book(app, name, language.first); books[book.id] = book; return book; },
      openById: (id) => { if (!books[id]) throw new Error("not found"); return books[id]; },
      getActiveSpreadsheet: () => null, // a standalone project has none
      getUi: () => { throw new Error("no window"); },
      flush: () => { app.flushed += 1; },
      newDataValidation: () => { const b = { requireValueInList: () => b, setAllowInvalid: () => b, build: () => b }; return b; },
    },
    ScriptApp: {
      getProjectTriggers: () => [...app.triggers],
      deleteTrigger: (t) => { app.triggers = app.triggers.filter((x) => x !== t); },
      newTrigger: (name) => { const t = { name, getHandlerFunction: () => name }; const b = new Proxy({}, { get: (_, key) => (...args) => { if (key === "create") { app.triggers.push(t); return t; } t[key] = args[0]; return b; } }); return b; },
    },
    FormApp: {
      DestinationType: { SPREADSHEET: "SPREADSHEET" },
      create: (title) => {
        const form = { title, items: [] };
        const id = `form-${++app.ids}`;
        const add = (kind) => () => {
          const item = { kind, title: "", required: false, choices: [] };
          const chain = {
            item,
            setTitle: (t) => { item.title = t; return chain; }, getTitle: () => item.title, setHelpText: () => chain,
            setRequired: (r) => { item.required = r; return chain; },
            setChoiceValues: (c) => { item.choices = c; return chain; },
            createChoice: (value, page) => ({ value, page }),
            setChoices: (c) => { item.choices = c.map((x) => x.value); item.pages = c.map((x) => x.page?.item?.title); return chain; },
            createResponse: (answer) => ({ title: item.title, answer }),
          };
          form.items.push(item);
          return chain;
        };
        const api = {
          setDescription() {}, setCollectEmail() {}, setAllowResponseEdits() {}, setConfirmationMessage() {},
          addListItem: add("list"), addTextItem: add("text"), addParagraphTextItem: add("paragraph"), addMultipleChoiceItem: add("choice"), addPageBreakItem: add("page"),
          setDestination: (_, bookId) => { books[bookId].sheets.unshift(new Sheet(`${language.responses} ${forms.length}`, books[bookId])); },
          getPublishedUrl: () => `https://forms/${id}`, getEditUrl: () => `https://forms/${id}/edit`, getId: () => id,
          createResponse: () => { const r = { withItemResponse: (x) => { r.x = x; return r; }, toPrefilledUrl: () => `https://forms/${id}/viewform?usp=pp_url&entry.1=${encodeURIComponent(r.x.answer)}` }; return r; },
        };
        forms.push(form);
        return api;
      },
    },
  };
  vm.createContext(app);
  for (const file of ["Config", "Helpers", "Forms", "Setup", "Triggers", "BulkImport"]) {
    vm.runInContext(fs.readFileSync(path.join(__dirname, `../src/${file}.gs`), "utf8"), app, { filename: `${file}.gs` });
  }
  app.createAllForms();
  app.book = books[properties.MASTER_SHEET_ID];
  app.tab = (name) => app.book.getSheetByName(app.TABS[name]);
  // Fills in a form the way Google hands it over: every answer is a list, empty questions are left out or empty.
  app.submit = (name, answers) => {
    const sheet = app.tab(name);
    const titles = Object.keys(answers);
    if (!sheet.rows.length) sheet.rows.push(titles);
    sheet.rows.push(titles.map((t) => answers[t]));
    const range = sheet.getRange(sheet.rows.length, 1, 1, titles.length);
    app.onAnyFormSubmit({ range, namedValues: Object.fromEntries(titles.map((t) => [t, [answers[t]]])) });
    const row = sheet.rows[range.getRow() - 1];
    return Object.fromEntries(sheet.rows[0].map((h, i) => [h, row[i] ?? ""]));
  };
  return app;
};

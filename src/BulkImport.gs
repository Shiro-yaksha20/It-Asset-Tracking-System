// ════════════════════════════════════════════════════════════
//
//  PART 5: BULK IMPORT (existing inventory → Assets)
//
//  Use this to onboard devices you already own into the system
//  in one batch, instead of submitting the registration form
//  one device at a time.
//
// ════════════════════════════════════════════════════════════


// Column index map for Bulk Import tab (0-based)
var BULK_COL = {
  EMAIL: 0,
  NAME: 1,
  DEPT: 2,
  LOCATION: 3,
  DEVICE_TYPE: 4,
  PRINTER_TYPE: 5,
  SERIAL: 6,
  BRAND: 7,
  MODEL: 8,
  STATUS: 9,
  NOTES: 10,
  SPACER: 11,
  ASSET_ID: 12,
  PROCESSED: 13
};


// ── Run this to create the Bulk Import tab ──────────────────

function setupBulkImportTab() {
  var ss = getMasterSpreadsheet();

  if (ss.getSheetByName(TABS.BULK_IMPORT)) {
    notify(
      "Bulk Import tab already exists. Delete it first if you want to start fresh."
    );
    return;
  }

  var sheet = ss.insertSheet(TABS.BULK_IMPORT);

  var headers = [
    "Email Address",       // A
    "Full Name",           // B
    "Department",          // C
    "Location",            // D
    "Device Type",         // E
    "Printer Type",        // F
    "Serial Number",       // G
    "Brand",               // H
    "Model",               // I
    "Status",              // J — FILL IN
    "Notes",               // K — optional
    "",                    // L — spacer
    "Asset ID",            // M — AUTO
    "Processed"            // N — AUTO
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  // Format headers
  sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setFontColor("#ffffff");
  sheet.getRange(1, 1, 1, 9).setBackground("#4a86c8");    // Blue = paste zone
  sheet.getRange(1, 10, 1, 2).setBackground("#e67e22");    // Orange = fill in
  sheet.getRange(1, 12).setBackground("#cccccc");           // Grey = spacer
  sheet.getRange(1, 13, 1, 2).setBackground("#d9534f");    // Red = auto, don't touch

  // Plain text, or 0012 loses its zeros and 12-05 turns into a date when pasted
  sheet.getRange(1, 1, sheet.getMaxRows(), 11).setNumberFormat("@");

  // Column widths
  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 180);
  sheet.setColumnWidth(3, 160);
  sheet.setColumnWidth(4, 160);
  sheet.setColumnWidth(5, 100);
  sheet.setColumnWidth(6, 140);
  sheet.setColumnWidth(7, 160);
  sheet.setColumnWidth(8, 100);
  sheet.setColumnWidth(9, 180);
  sheet.setColumnWidth(10, 100);
  sheet.setColumnWidth(11, 200);
  sheet.setColumnWidth(12, 20);
  sheet.setColumnWidth(13, 100);
  sheet.setColumnWidth(14, 100);

  // Data validation — Device Type
  sheet.getRange(2, 5, 500, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(["Laptop", "Desktop", "Printer"], true)
      .setAllowInvalid(false).build()
  );

  // Data validation — Status
  sheet.getRange(2, 10, 500, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(DEVICE_STATUS, true)
      .setAllowInvalid(false).build()
  );

  // Data validation — Printer Type
  sheet.getRange(2, 6, 500, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(PRINTER_TYPES, true)
      .setAllowInvalid(true).build()
  );

  sheet.setFrozenRows(1);

  sheet.getRange("A2").setNote(
    "HOW TO USE:\n\n" +
    "1. Open your existing device inventory (spreadsheet, export, etc.)\n" +
    "2. Arrange/paste the columns to match A-I here (Email to Model)\n" +
    "3. Fill column J (Status) for every row — usually 'Active'\n" +
    "4. Run: processBulkImport\n\n" +
    "COLOUR CODE:\n" +
    "  Blue headers (A-I) = paste your existing data\n" +
    "  Orange headers (J-K) = you fill in\n" +
    "  Red headers (M-N) = auto-filled by script, DO NOT TYPE"
  );

  notify(
    "Bulk Import tab created!\n\n" +
    "1. Paste your existing device data into columns A-I\n" +
    "2. Fill column J (Status) — usually 'Active'\n" +
    "3. Run 'processBulkImport'"
  );
}


// ── Run this after pasting your existing inventory data ─────

function processBulkImport() {
  var bulkSheet = getMasterSpreadsheet().getSheetByName(TABS.BULK_IMPORT);
  if (!bulkSheet) {
    notify("Bulk Import tab not found. Run setupBulkImportTab first.");
    return;
  }

  // Take turns with the form handlers, or both could give out the same Asset ID
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var summary;
  try {
    summary = importRows(bulkSheet, getMasterTab(TABS.ASSETS), getMasterTab(TABS.CHANGE_HISTORY));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  notify(summary);
}

function importRows(bulkSheet, assetsSheet, changeSheet) {
  var data = bulkSheet.getDataRange().getValues();
  if (data.length <= 1) return "No data found. Paste your data first.";

  var assets = assetsSheet.getDataRange().getValues();
  var prefixes = { Laptop: "LT", Desktop: "DT", Printer: "PR" };
  var highest = {};
  var known = Object.create(null); // serial → Asset ID
  DEVICE_TYPES.forEach(function (type) { highest[type] = highestAssetNumber(assets, prefixes[type]); });
  assets.slice(1).forEach(function (row) {
    if (tidyCode(row[2])) known[tidyCode(row[2])] = row[0];
  });

  var newAssets = [], newHistory = [], marks = [], colours = [], errors = [];
  var skipped = 0, duplicates = 0;
  var now = new Date();

  for (var i = 1; i < data.length; i++) {
    var cells = data[i].map(function (cell) { return String(cell).trim(); });
    var serial = (cells[BULK_COL.SERIAL] || "").toUpperCase();
    var fullName = userName(cells[BULK_COL.NAME] || "");
    var mark = [cells[BULK_COL.ASSET_ID] || "", cells[BULK_COL.PROCESSED] || ""];
    var colour = null;

    if (!serial && !cells[BULK_COL.NAME] && !cells[BULK_COL.DEVICE_TYPE]) {
      // empty row
    } else if (mark[1] === "YES") {
      skipped++;
      colour = "#D4EDDA";
    } else {
      var type = findInList(DEVICE_TYPES, cells[BULK_COL.DEVICE_TYPE]);
      var status = findInList(DEVICE_STATUS, cells[BULK_COL.STATUS] || "Active");
      var problem = !serial ? "no serial"
        : !cells[BULK_COL.DEVICE_TYPE] ? "no device type"
        : !type ? "bad device type '" + cells[BULK_COL.DEVICE_TYPE] + "'"
        : !status ? "bad status '" + cells[BULK_COL.STATUS] + "'" : "";

      if (problem) {
        errors.push("Row " + (i + 1) + ": " + problem + (fullName ? " (" + fullName + ")" : ""));
        mark = ["", "ERROR — " + problem];
        colour = "#FFD2D2";
      } else if (known[tidyCode(serial)]) {
        duplicates++;
        mark = ["", "DUPLICATE — " + known[tidyCode(serial)]];
        colour = "#FFD2D2";
      } else {
        highest[type]++;
        var assetId = prefixes[type] + padNumber(highest[type]);
        known[tidyCode(serial)] = assetId;
        mark = [assetId, "YES"];
        colour = "#D4EDDA";

        newAssets.push([
          assetId, type, asText(serial),
          asText(cells[BULK_COL.BRAND]), asText(cells[BULK_COL.MODEL]),
          asText(fullName), asText(cells[BULK_COL.DEPT]), asText(cells[BULK_COL.LOCATION]), status,
          type === "Printer" ? asText(cells[BULK_COL.PRINTER_TYPE]) : "",
          now, now, asText(cells[BULK_COL.NOTES])
        ]);
        newHistory.push([
          now, assetId, asText(serial), "Bulk Import — Initial Registration", "",
          asText("Registered to " + (fullName || "SPARE")),
          asText(cells[BULK_COL.EMAIL] || "Bulk Import Script"), "Bulk Import"
        ]);
      }
    }
    marks.push(mark);
    colours.push(data[0].map(function () { return colour; }));
  }

  // Assets first and the marks last: if Google stops the script in between,
  // running it again finds the devices in Assets instead of losing them.
  appendRows(assetsSheet, newAssets);
  appendRows(changeSheet, newHistory);
  bulkSheet.getRange(2, BULK_COL.ASSET_ID + 1, marks.length, 2).setValues(marks);
  bulkSheet.getRange(2, 1, colours.length, data[0].length).setBackgrounds(colours);

  var perType = DEVICE_TYPES.map(function (type) {
    return "  " + type + "s: " + newAssets.filter(function (row) { return row[1] === type; }).length;
  });
  return "BULK IMPORT COMPLETE\n\n" +
    "Imported: " + newAssets.length + " devices\n" + perType.join("\n") + "\n\n" +
    "Skipped (already done): " + skipped + "\n" +
    "Duplicates: " + duplicates + "\n" +
    "Errors: " + errors.length + "\n" +
    (errors.length ? "\nERRORS:\n" + errors.join("\n") : "") +
    "\n\nGreen = imported | Red = look at column N, fix the row and run again";
}

function appendRows(sheet, rows) {
  if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}


// ── Empty the Bulk Import tab for reuse ─────────────────────
// Rows that are not imported yet stay.

function clearBulkImportTab() {
  var sheet = getMasterSpreadsheet().getSheetByName(TABS.BULK_IMPORT);
  if (!sheet) {
    notify("Bulk Import tab not found.");
    return;
  }
  var rows = sheet.getDataRange().getValues().slice(1);
  if (!rows.length) {
    notify("The Bulk Import tab is empty already.");
    return;
  }
  var width = rows[0].length;
  var kept = rows.filter(function (row) {
    return row[BULK_COL.PROCESSED] !== "YES" && row.some(function (cell) { return cell !== ""; });
  });
  var count = kept.length;
  while (kept.length < rows.length) kept.push(new Array(width).fill(""));

  // Written over in one go. Deleting the rows would take the dropdowns with them.
  sheet.getRange(2, 1, rows.length, width).setBackground(null).setValues(kept);
  notify("Bulk Import tab cleared." + (count ? " Kept " + count + " rows that are not imported yet." : ""));
}

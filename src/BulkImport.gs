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
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  if (ss.getSheetByName(TABS.BULK_IMPORT)) {
    SpreadsheetApp.getUi().alert(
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

  SpreadsheetApp.getUi().alert(
    "Bulk Import tab created!\n\n" +
    "1. Paste your existing device data into columns A-I\n" +
    "2. Fill column J (Status) — usually 'Active'\n" +
    "3. Run 'processBulkImport'"
  );
}


// ── Run this after pasting your existing inventory data ─────

function processBulkImport() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var bulkSheet = ss.getSheetByName(TABS.BULK_IMPORT);
  var assetsSheet = ss.getSheetByName(TABS.ASSETS);
  var changeSheet = ss.getSheetByName(TABS.CHANGE_HISTORY);

  if (!bulkSheet) {
    SpreadsheetApp.getUi().alert("Bulk Import tab not found. Run setupBulkImportTab first.");
    return;
  }
  if (!assetsSheet) {
    SpreadsheetApp.getUi().alert("Assets tab not found.");
    return;
  }

  var data = bulkSheet.getDataRange().getValues();
  if (data.length <= 1) {
    SpreadsheetApp.getUi().alert("No data found. Paste your data first.");
    return;
  }

  // Find highest existing Asset IDs
  var existingData = assetsSheet.getDataRange().getValues();
  var maxLT = 0, maxDT = 0, maxPR = 0;
  var existingSerials = {};

  for (var i = 1; i < existingData.length; i++) {
    var aid = existingData[i][0].toString().toUpperCase();
    var ser = existingData[i][2].toString().trim().toUpperCase();
    if (ser) existingSerials[ser] = aid;

    if (aid.indexOf("LT") === 0) {
      var n = parseInt(aid.replace("LT", ""), 10);
      if (n > maxLT) maxLT = n;
    } else if (aid.indexOf("DT") === 0) {
      var n = parseInt(aid.replace("DT", ""), 10);
      if (n > maxDT) maxDT = n;
    } else if (aid.indexOf("PR") === 0) {
      var n = parseInt(aid.replace("PR", ""), 10);
      if (n > maxPR) maxPR = n;
    }
  }

  // Process each row
  var newRows = [];
  var skipped = 0;
  var duplicates = 0;
  var errors = [];
  var now = new Date();
  var timestamp = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var email       = row[BULK_COL.EMAIL].toString().trim();
    var fullName    = row[BULK_COL.NAME].toString().trim();
    var department  = row[BULK_COL.DEPT].toString().trim();
    var location    = row[BULK_COL.LOCATION].toString().trim();
    var deviceType  = row[BULK_COL.DEVICE_TYPE].toString().trim();
    var printerType = row[BULK_COL.PRINTER_TYPE].toString().trim();
    var serial      = row[BULK_COL.SERIAL].toString().trim().toUpperCase();
    var brand       = row[BULK_COL.BRAND].toString().trim();
    var model       = row[BULK_COL.MODEL].toString().trim();
    var status      = row[BULK_COL.STATUS].toString().trim();
    var notes       = row[BULK_COL.NOTES].toString().trim();
    var processed   = row[BULK_COL.PROCESSED] ? row[BULK_COL.PROCESSED].toString().trim() : "";

    // Skip empty rows
    if (!serial && !fullName && !deviceType) continue;

    // Skip already processed
    if (processed === "YES") { skipped++; continue; }

    // Validate
    if (!serial) {
      errors.push("Row " + (i + 1) + ": No serial (" + fullName + ")");
      bulkSheet.getRange(i + 1, BULK_COL.PROCESSED + 1).setValue("ERROR — no serial");
      continue;
    }
    if (!deviceType) {
      errors.push("Row " + (i + 1) + ": No device type (" + fullName + ")");
      bulkSheet.getRange(i + 1, BULK_COL.PROCESSED + 1).setValue("ERROR — no device type");
      continue;
    }
    if (!status) status = "Active";

    // Duplicate check — existing Assets
    if (existingSerials[serial]) {
      duplicates++;
      bulkSheet.getRange(i + 1, BULK_COL.PROCESSED + 1).setValue("DUPLICATE — " + existingSerials[serial]);
      bulkSheet.getRange(i + 1, 1, 1, 14).setBackground("#FFD2D2");
      continue;
    }

    // Duplicate check — within this import batch
    if (existingSerials[serial + "_BULK"]) {
      duplicates++;
      bulkSheet.getRange(i + 1, BULK_COL.PROCESSED + 1).setValue("DUPLICATE in import");
      bulkSheet.getRange(i + 1, 1, 1, 14).setBackground("#FFD2D2");
      continue;
    }

    // Assign Asset ID
    var assetId = "";
    var devUpper = deviceType.charAt(0).toUpperCase() + deviceType.slice(1).toLowerCase();

    if (devUpper === "Laptop") {
      maxLT++;
      assetId = "LT" + padNumber(maxLT);
    } else if (devUpper === "Desktop") {
      maxDT++;
      assetId = "DT" + padNumber(maxDT);
    } else if (devUpper === "Printer") {
      maxPR++;
      assetId = "PR" + padNumber(maxPR);
    } else {
      errors.push("Row " + (i + 1) + ": Bad device type '" + deviceType + "'");
      bulkSheet.getRange(i + 1, BULK_COL.PROCESSED + 1).setValue("ERROR — bad device type");
      continue;
    }

    // Mark processed
    bulkSheet.getRange(i + 1, BULK_COL.ASSET_ID + 1).setValue(assetId);
    bulkSheet.getRange(i + 1, BULK_COL.PROCESSED + 1).setValue("YES");
    bulkSheet.getRange(i + 1, 1, 1, 14).setBackground("#D4EDDA");

    existingSerials[serial] = assetId;
    existingSerials[serial + "_BULK"] = true;

    // Build Assets row
    newRows.push([
      assetId, devUpper, serial, brand, model,
      fullName, department, location, status,
      printerType, timestamp, timestamp, notes
    ]);

    // Log to Change History
    if (changeSheet) {
      changeSheet.appendRow([
        timestamp, assetId, serial,
        "Bulk Import — Initial Registration",
        "",
        "Registered to " + (fullName || "SPARE"),
        email || "Bulk Import Script",
        "Bulk Import"
      ]);
    }
  }

  // Write all rows to Assets at once
  if (newRows.length > 0) {
    var lastRow = assetsSheet.getLastRow();
    assetsSheet.getRange(lastRow + 1, 1, newRows.length, 13).setValues(newRows);
  }

  // Summary
  var summary =
    "BULK IMPORT COMPLETE\n\n" +
    "Imported: " + newRows.length + " devices\n" +
    "  Laptops:  LT001–LT" + padNumber(maxLT) + " (" + maxLT + ")\n" +
    "  Desktops: DT001–DT" + padNumber(maxDT) + " (" + maxDT + ")\n" +
    "  Printers: PR001–PR" + padNumber(maxPR) + " (" + maxPR + ")\n\n" +
    "Skipped (already done): " + skipped + "\n" +
    "Duplicates: " + duplicates + "\n" +
    "Errors: " + errors.length + "\n";

  if (errors.length > 0) {
    summary += "\nERRORS:\n" + errors.join("\n");
  }

  summary += "\n\nGreen = imported | Red = duplicate | ERROR in col N = fix and re-run";

  SpreadsheetApp.getUi().alert(summary);
  Logger.log(summary);
}


// ── Clear Bulk Import tab for reuse ─────────────────────────

function clearBulkImportTab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(TABS.BULK_IMPORT);
  if (!sheet) {
    SpreadsheetApp.getUi().alert("Bulk Import tab not found.");
    return;
  }
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.deleteRows(2, lastRow - 1);
  SpreadsheetApp.getUi().alert("Bulk Import tab cleared.");
}

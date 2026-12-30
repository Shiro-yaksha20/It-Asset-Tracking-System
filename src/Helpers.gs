// ════════════════════════════════════════════════════════════
//
//  PART 4: HELPER FUNCTIONS
//
// ════════════════════════════════════════════════════════════


// Highest number in use for a prefix: LT007 is 7
function highestAssetNumber(data, prefix) {
  var highest = 0;
  for (var i = 1; i < data.length; i++) {
    var id = tidyCode(data[i][0]);
    if (id.indexOf(prefix) === 0) {
      highest = Math.max(highest, parseInt(id.slice(prefix.length), 10) || 0);
    }
  }
  return highest;
}

// Generate next Asset ID (LT001, DT002, PR003 etc.)
function generateNextAssetId(assetsSheet, prefix) {
  return prefix + padNumber(highestAssetNumber(assetsSheet.getDataRange().getValues(), prefix) + 1);
}

// Asset IDs and serial numbers are compared without spaces and in capitals
function tidyCode(value) {
  return String(value).replace(/\s+/g, "").toUpperCase();
}

// Check if serial already exists in Assets
function isDuplicateSerial(assetsSheet, serial) {
  return assetsSheet.getDataRange().getValues().slice(1).some(function (row) {
    return tidyCode(row[2]) === tidyCode(serial);
  });
}

// Sheets turns 0012 into 12, 12-05 into a date, and runs anything that starts
// with = as a formula. An apostrophe in front keeps the text as it was typed.
function asText(value) {
  return typeof value === "string" && value !== "" ? "'" + value : value;
}

// Answer to a question on the form, or "" if it was left empty
function answer(response, title) {
  return String((response[title] || [""])[0] || "").trim();
}

// SPARE is how the forms say that nobody has the device
function userName(name) {
  return name.toUpperCase() === "SPARE" ? "" : name;
}

// The entry of a list that matches, whatever its capitals
function findInList(list, value) {
  for (var i = 0; i < list.length; i++) {
    if (list[i].toLowerCase() === value.toLowerCase()) return list[i];
  }
  return "";
}

function getMasterTab(name) {
  var sheet = getMasterSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error("The tab '" + name + "' is missing. Was it renamed or deleted?");
  return sheet;
}

// Pad number to 3 digits: 1→001, 10→010, 100→100
function padNumber(num) {
  if (num < 10) return "00" + num;
  if (num < 100) return "0" + num;
  return "" + num;
}

// The master spreadsheet. A standalone project has no "active" spreadsheet,
// so createAllForms saves the ID and everything else looks it up here.
function getMasterSpreadsheet() {
  var id = PropertiesService.getScriptProperties().getProperty("MASTER_SHEET_ID");
  var ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("No master spreadsheet yet. Run createAllForms first.");
  return ss;
}

// Pop-up when run from the sheet, execution log when run from the editor
function notify(message) {
  Logger.log(message);
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (err) { /* no sheet window is open; the log has it */ }
}

// Email of the person who submitted the form, when the form collects it
function submittedBy(response) {
  return (response["Email Address"] || [""])[0] || "Not recorded";
}

// Number of the column with this header, added at the end if it is not there yet
function columnFor(sheet, header) {
  var headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
  var col = headers.indexOf(header) + 1;
  if (!col) {
    col = sheet.getLastColumn() + 1;
    sheet.getRange(1, col).setValue(header).setFontWeight("bold");
  }
  return col;
}

// Write a value next to a form response
function writeResponseNote(e, header, value) {
  var sheet = e.range.getSheet();
  sheet.getRange(e.range.getRow(), columnFor(sheet, header)).setValue(value);
}

// Mark a response that needs a person to look at it
function flagResponse(e, message) {
  writeResponseNote(e, "IT Status", message);
  var sheet = e.range.getSheet();
  sheet.getRange(e.range.getRow(), 1, 1, sheet.getLastColumn()).setBackground("#FFD2D2");
}

function alertIT(subject, body) {
  try {
    GmailApp.sendEmail(CONFIG.IT_EMAIL, subject, body + "\nTime: " + new Date().toString());
  } catch (err) { Logger.log("Email failed: " + err.message); }
}

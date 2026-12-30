// ════════════════════════════════════════════════════════════
//
//  PART 1: CREATE ALL FORMS + SPREADSHEET
//
//  RUN THIS FIRST. See Config.gs to customize before running.
//
// ════════════════════════════════════════════════════════════


function createAllForms() {
  Logger.log("============================================");
  Logger.log("IT ASSET TRACKING SYSTEM — " + CONFIG.ORG_NAME);
  Logger.log("============================================\n");

  // A second run would leave the spreadsheet in use without its forms
  if (PropertiesService.getScriptProperties().getProperty("MASTER_SHEET_ID")) {
    throw new Error("The forms already exist: " + getMasterSpreadsheet().getUrl() +
      " To start over with an empty system, delete MASTER_SHEET_ID in Project Settings > Script Properties.");
  }

  // Step 1: Create the ONE master spreadsheet
  var ss = SpreadsheetApp.create("IT Asset Tracking — " + CONFIG.ORG_NAME);
  var ssId = ss.getId();
  var firstSheet = ss.getSheets()[0];
  Logger.log("MASTER SPREADSHEET CREATED");
  Logger.log("Sheet: https://docs.google.com/spreadsheets/d/" + ssId);
  Logger.log("");

  // Step 2: Create all 7 forms, each linked to the same spreadsheet
  var formBuilders = [
    { tabName: TABS.FORM1, builder: buildAssetRegistration },
    { tabName: TABS.FORM2, builder: buildAssetUpdate },
    { tabName: TABS.FORM3, builder: buildRepairLog },
    { tabName: TABS.FORM4, builder: buildLocationChange },
    { tabName: TABS.FORM5, builder: buildMonthlyVerification },
    { tabName: TABS.FORM6, builder: buildEmployeeExit },
    { tabName: TABS.FORM7, builder: buildHardwareSpecs }
  ];

  for (var i = 0; i < formBuilders.length; i++) {
    var fb = formBuilders[i];

    // Build the form
    var form = fb.builder();

    // Link form to the master spreadsheet, and rename the tab Google adds for it.
    // Its first name depends on the language, so look for the tab that was not there before.
    var known = getSheetIds(ssId);
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ssId);
    var responseSheet = null;
    for (var attempt = 0; attempt < 15 && !responseSheet; attempt++) {
      Utilities.sleep(2000);
      responseSheet = SpreadsheetApp.openById(ssId).getSheets().filter(function (sheet) {
        return known.indexOf(sheet.getSheetId()) === -1;
      })[0];
    }
    if (!responseSheet) throw new Error("Google did not add a response tab for " + fb.tabName + ". Please run createAllForms again.");
    responseSheet.setName(fb.tabName);

    Logger.log("--- " + fb.tabName + " ---");
    Logger.log("Form (fill):  " + form.getPublishedUrl());
    Logger.log("Form (edit):  " + form.getEditUrl());
    Logger.log("");
  }

  // Step 3: Create master tabs
  var finalSS = SpreadsheetApp.openById(ssId);
  finalSS.insertSheet(TABS.ASSETS);
  finalSS.insertSheet(TABS.USERS);
  finalSS.insertSheet(TABS.CHANGE_HISTORY);
  finalSS.insertSheet(TABS.REPAIR_HISTORY);

  // Delete the empty tab every new spreadsheet starts with
  finalSS.deleteSheet(finalSS.getSheetByName(firstSheet.getName()));

  // Set up headers on master tabs
  setupAssetsTab(finalSS.getSheetByName(TABS.ASSETS));
  setupUsersTab(finalSS.getSheetByName(TABS.USERS));
  setupChangeHistoryTab(finalSS.getSheetByName(TABS.CHANGE_HISTORY));
  setupRepairHistoryTab(finalSS.getSheetByName(TABS.REPAIR_HISTORY));

  // Only now, so a run that was cut off can simply be started again
  PropertiesService.getScriptProperties().setProperty("MASTER_SHEET_ID", ssId);

  Logger.log("============================================");
  Logger.log("ALL 7 FORMS CREATED SUCCESSFULLY");
  Logger.log("");
  Logger.log("TAB LAYOUT:");
  Logger.log("  Form 1 — Asset Registration responses");
  Logger.log("  Form 2 — Asset Update responses");
  Logger.log("  Form 3 — Repair Log responses");
  Logger.log("  Form 4 — Location/Dept Change responses");
  Logger.log("  Form 5 — Monthly Verification responses");
  Logger.log("  Form 6 — Employee Exit responses");
  Logger.log("  Form 7 — Hardware Specs responses");
  Logger.log("  Assets — master asset list");
  Logger.log("  Users — master user list");
  Logger.log("  Change History — auto-logged changes");
  Logger.log("  Repair History — consolidated repairs");
  Logger.log("");
  Logger.log("NEXT STEP: Run 'setupTriggers'");
  Logger.log("Sheet: https://docs.google.com/spreadsheets/d/" + ssId);
  Logger.log("============================================");
}


function getSheetIds(ssId) {
  return SpreadsheetApp.openById(ssId).getSheets().map(function (sheet) { return sheet.getSheetId(); });
}


// ── MASTER TAB HEADERS ──────────────────────────────────────

function setupAssetsTab(sheet) {
  var headers = [
    "Asset ID","Device Type","Serial Number","Brand","Model",
    "Assigned User","Department","Location","Status",
    "Printer Type","Registration Date","Last Updated","Notes",
    "Last Verified"
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
  sheet.setFrozenRows(1);
}

function setupUsersTab(sheet) {
  var headers = [
    "Employee Code","Full Name","Designation","Department",
    "Location","Phone","Email","Devices Assigned","Status"
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
  sheet.setFrozenRows(1);
}

function setupChangeHistoryTab(sheet) {
  var headers = [
    "Timestamp","Asset ID","Serial Number","Change Type",
    "Previous Value","New Value","Changed By","Source Form"
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
  sheet.setFrozenRows(1);
}

function setupRepairHistoryTab(sheet) {
  var headers = [
    "Timestamp","Asset ID","Serial Number","Device Type",
    "Repair Type","Issue Description","Work Done",
    "Repaired By","Cost","Status After Repair","Location"
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
  sheet.setFrozenRows(1);
}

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

  // Step 1: Create the ONE master spreadsheet
  var ss = SpreadsheetApp.create("IT Asset Tracking — " + CONFIG.ORG_NAME);
  var ssId = ss.getId();
  PropertiesService.getScriptProperties().setProperty("MASTER_SHEET_ID", ssId);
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

    // Link form to the master spreadsheet
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ssId);

    // Wait for Google to create the response tab
    Utilities.sleep(5000);

    // Re-open spreadsheet fresh to see the new tab
    var freshSS = SpreadsheetApp.openById(ssId);
    var allSheets = freshSS.getSheets();

    // Find the tab Google just created — it's named "Form Responses N"
    // Previous ones are already renamed, so the first "Form Responses" we find
    // is always the new one
    for (var j = 0; j < allSheets.length; j++) {
      var sName = allSheets[j].getName();
      if (sName.indexOf("Form Responses") === 0) {
        allSheets[j].setName(fb.tabName);
        break;
      }
    }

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

  // Delete default "Sheet1"
  var defaultSheet = finalSS.getSheetByName("Sheet1");
  if (defaultSheet) finalSS.deleteSheet(defaultSheet);

  // Set up headers on master tabs
  setupAssetsTab(finalSS.getSheetByName(TABS.ASSETS));
  setupUsersTab(finalSS.getSheetByName(TABS.USERS));
  setupChangeHistoryTab(finalSS.getSheetByName(TABS.CHANGE_HISTORY));
  setupRepairHistoryTab(finalSS.getSheetByName(TABS.REPAIR_HISTORY));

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


// ── MASTER TAB HEADERS ──────────────────────────────────────

function setupAssetsTab(sheet) {
  var headers = [
    "Asset ID","Device Type","Serial Number","Brand","Model",
    "Assigned User","Department","Location","Status",
    "Printer Type","Registration Date","Last Updated","Notes"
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

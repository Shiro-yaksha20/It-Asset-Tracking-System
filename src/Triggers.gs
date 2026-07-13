// ════════════════════════════════════════════════════════════
//
//  PART 3: TRIGGERS + FORM SUBMIT HANDLERS
//
//  RUN setupTriggers ONCE after createAllForms.
//
// ════════════════════════════════════════════════════════════


function setupTriggers() {
  // Delete any existing triggers to avoid duplicates
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    ScriptApp.deleteTrigger(triggers[i]);
  }

  // One trigger for the entire spreadsheet — the router function
  // figures out which form submitted based on the tab name
  ScriptApp.newTrigger("onAnyFormSubmit")
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onFormSubmit()
    .create();

  Logger.log("Trigger set up successfully.");
  Logger.log("Every form submission will now be routed automatically.");
}


// ── ROUTER — detects which form submitted, calls the right handler ──

function onAnyFormSubmit(e) {
  try {
    var sheetName = e.range.getSheet().getName();

    if (sheetName === TABS.FORM1) handleAssetRegistration(e);
    if (sheetName === TABS.FORM2) handleAssetUpdate(e);
    if (sheetName === TABS.FORM3) handleRepairLog(e);
    if (sheetName === TABS.FORM4) handleLocationChange(e);
    if (sheetName === TABS.FORM5) handleMonthlyVerification(e);
    if (sheetName === TABS.FORM6) handleEmployeeExit(e);
    // Form 7 (Hardware Specs) is reference data — no routing needed

  } catch (err) {
    Logger.log("ERROR in onAnyFormSubmit: " + err.message);
    // Send error alert to IT
    try {
      GmailApp.sendEmail(
        CONFIG.IT_EMAIL,
        "[IT Asset System] Script Error",
        "An error occurred processing a form submission:\n\n" +
        "Error: " + err.message + "\n" +
        "Time: " + new Date().toString()
      );
    } catch (emailErr) {
      Logger.log("Could not send error email: " + emailErr.message);
    }
  }
}


// ── FORM 1 HANDLER: Asset Registration ──────────────────────
// Auto-generates Asset ID, writes to Assets tab

function handleAssetRegistration(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var assetsSheet = ss.getSheetByName(TABS.ASSETS);
  var historySheet = ss.getSheetByName(TABS.CHANGE_HISTORY);
  var response = e.namedValues;

  // Determine prefix based on device type
  var deviceType = response["Device type"][0];
  var prefix = deviceType === "Laptop" ? "LT" :
               deviceType === "Desktop" ? "DT" : "PR";

  // Auto-generate next Asset ID
  var assetId = generateNextAssetId(assetsSheet, prefix);

  // Check for duplicate serial
  var serial = response["Serial number"][0].trim().toUpperCase();
  if (isDuplicateSerial(assetsSheet, serial)) {
    // Flag duplicate in the form response tab
    var formSheet = e.range.getSheet();
    var lastCol = formSheet.getLastColumn();
    var statusCol = lastCol + 1;
    if (formSheet.getRange(1, statusCol).getValue() === "") {
      formSheet.getRange(1, statusCol).setValue("IT Status").setFontWeight("bold");
    }
    formSheet.getRange(e.range.getRow(), statusCol).setValue("DUPLICATE — " + serial);
    formSheet.getRange(e.range.getRow(), 1, 1, statusCol).setBackground("#FFD2D2");

    // Email alert
    try {
      GmailApp.sendEmail(CONFIG.IT_EMAIL,
        "[IT Asset] Duplicate Serial Blocked — " + serial,
        "A registration was blocked because serial " + serial +
        " already exists in the Assets tab.\n\n" +
        "Submitted by: " + (response["Assigned user (full name)"][0] || "unknown") +
        "\nDevice type: " + deviceType +
        "\nTime: " + new Date().toString()
      );
    } catch (err) { Logger.log("Email failed: " + err.message); }
    return;
  }

  // Build row for Assets tab
  var newRow = [
    assetId,
    deviceType,
    serial,
    response["Brand / manufacturer"][0] || "",
    response["Model name (if known)"][0] || "",
    response["Assigned user (full name)"][0] || "",
    response["Department"][0] || "",
    response["Location"][0] || "",
    response["Device status"][0] || "Active",
    response["Printer type"] ? (response["Printer type"][0] || "") : "",
    new Date(),
    new Date(),
    response["Notes"][0] || ""
  ];

  assetsSheet.appendRow(newRow);

  // Write Asset ID back to form response tab for reference
  var formSheet = e.range.getSheet();
  var lastCol = formSheet.getLastColumn();
  var idCol = lastCol + 1;
  if (formSheet.getRange(1, idCol).getValue() === "") {
    formSheet.getRange(1, idCol).setValue("Asset ID").setFontWeight("bold");
  }
  formSheet.getRange(e.range.getRow(), idCol).setValue(assetId);

  // Log to Change History
  if (historySheet) {
    historySheet.appendRow([
      new Date(), assetId, serial,
      "New Registration",
      "",
      "Registered to " + (response["Assigned user (full name)"][0] || "SPARE"),
      Session.getActiveUser().getEmail(),
      "Form 1"
    ]);
  }

  Logger.log("Registered: " + assetId + " — " + serial);
}


// ── FORM 2 HANDLER: Asset Update ────────────────────────────
// Updates existing row in Assets, logs old→new in Change History

function handleAssetUpdate(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var assetsSheet = ss.getSheetByName(TABS.ASSETS);
  var historySheet = ss.getSheetByName(TABS.CHANGE_HISTORY);
  var response = e.namedValues;

  var assetId = response["Asset ID"][0].trim().toUpperCase();
  var row = findAssetRow(assetsSheet, assetId);
  if (!row) {
    Logger.log("Asset Update: ID not found — " + assetId);
    return;
  }

  var data = assetsSheet.getDataRange().getValues();
  var oldUser     = data[row - 1][5];
  var oldDept     = data[row - 1][6];
  var oldLocation = data[row - 1][7];
  var oldStatus   = data[row - 1][8];

  var newUser     = response["New user (full name)"][0] || "";
  var newDept     = response["New department"][0] || "";
  var newLocation = response["New location"][0] || "";
  var newStatus   = response["New status"][0] || "";

  // Log to Change History BEFORE overwriting
  if (historySheet) {
    historySheet.appendRow([
      new Date(), assetId,
      response["Serial number"][0] || "",
      "Asset Update",
      "User: " + oldUser + " | Dept: " + oldDept + " | Loc: " + oldLocation + " | Status: " + oldStatus,
      "User: " + newUser + " | Dept: " + newDept + " | Loc: " + newLocation + " | Status: " + newStatus,
      response["Reason for change"][0] || "",
      "Form 2"
    ]);
  }

  // Update Assets tab
  assetsSheet.getRange(row, 6).setValue(newUser);     // Assigned User
  assetsSheet.getRange(row, 7).setValue(newDept);      // Department
  assetsSheet.getRange(row, 8).setValue(newLocation);  // Location
  assetsSheet.getRange(row, 9).setValue(newStatus);    // Status
  assetsSheet.getRange(row, 12).setValue(new Date());  // Last Updated

  Logger.log("Updated: " + assetId);
}


// ── FORM 3 HANDLER: Repair Log ──────────────────────────────
// Appends to Repair History, updates device status in Assets

function handleRepairLog(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var repairSheet = ss.getSheetByName(TABS.REPAIR_HISTORY);
  var assetsSheet = ss.getSheetByName(TABS.ASSETS);
  var response = e.namedValues;

  var assetId = response["Asset ID"][0].trim().toUpperCase();

  // Write to Repair History
  repairSheet.appendRow([
    new Date(),
    assetId,
    response["Serial number"][0] || "",
    response["Device type"][0] || "",
    response["Repair type"][0] || "",
    response["Description of issue"][0] || "",
    response["Work done"][0] || "",
    response["Repaired by"][0] || "",
    response["Repair cost"][0] || "",
    response["Device status after repair"][0] || "",
    response["Location"][0] || ""
  ]);

  // Update device status in Assets based on repair outcome
  var outcome = response["Device status after repair"][0] || "";
  var row = findAssetRow(assetsSheet, assetId);
  if (row) {
    if (outcome.indexOf("Fixed") === 0) {
      var newStatus = outcome.indexOf("Spare") > -1 ? "Spare" : "Active";
      assetsSheet.getRange(row, 9).setValue(newStatus);
    } else if (outcome.indexOf("Cannot be fixed") > -1) {
      assetsSheet.getRange(row, 9).setValue("Scrapped");
    } else if (outcome.indexOf("Still in repair") > -1) {
      assetsSheet.getRange(row, 9).setValue("In Repair");
    }
    assetsSheet.getRange(row, 12).setValue(new Date());
  }

  Logger.log("Repair logged: " + assetId);
}


// ── FORM 4 HANDLER: Location / Department Change ────────────
// Updates Assets, logs to Change History

function handleLocationChange(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var assetsSheet = ss.getSheetByName(TABS.ASSETS);
  var historySheet = ss.getSheetByName(TABS.CHANGE_HISTORY);
  var response = e.namedValues;

  var assetId = response["Asset ID"][0].trim().toUpperCase();
  var row = findAssetRow(assetsSheet, assetId);
  if (!row) {
    Logger.log("Location Change: ID not found — " + assetId);
    return;
  }

  var data = assetsSheet.getDataRange().getValues();
  var oldLocation = data[row - 1][7];
  var oldDept     = data[row - 1][6];

  var newLocation = response["New location"][0] || "";
  var newDept     = response["New department"][0] || "";

  // Log BEFORE overwriting
  if (historySheet) {
    historySheet.appendRow([
      new Date(), assetId,
      response["Serial number"][0] || "",
      "Location / Dept Change",
      "Loc: " + oldLocation + " | Dept: " + oldDept,
      "Loc: " + newLocation + " | Dept: " + newDept,
      response["Reason for move"][0] || "",
      "Form 4"
    ]);
  }

  assetsSheet.getRange(row, 7).setValue(newDept);
  assetsSheet.getRange(row, 8).setValue(newLocation);
  assetsSheet.getRange(row, 12).setValue(new Date());

  Logger.log("Location changed: " + assetId);
}


// ── FORM 5 HANDLER: Monthly Verification ────────────────────
// Updates Last Updated timestamp, flags broken devices

function handleMonthlyVerification(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var assetsSheet = ss.getSheetByName(TABS.ASSETS);
  var response = e.namedValues;

  var assetId = response["Asset ID"][0].trim().toUpperCase();
  var row = findAssetRow(assetsSheet, assetId);
  if (!row) {
    Logger.log("Verification: ID not found — " + assetId);
    return;
  }

  // Stamp last verified
  assetsSheet.getRange(row, 12).setValue(new Date());

  // If device is not working, change status
  var condition = response["Is the device working properly?"][0] || "";
  if (condition.indexOf("Not working") > -1) {
    assetsSheet.getRange(row, 9).setValue("In Repair");
  }

  // If device is missing
  var present = response["Is the device physically present at this location?"][0] || "";
  if (present.indexOf("missing") > -1 || present.indexOf("lost") > -1) {
    assetsSheet.getRange(row, 9).setValue("Lost");

    // Alert IT
    try {
      GmailApp.sendEmail(CONFIG.IT_EMAIL,
        "[IT Asset] DEVICE MISSING — " + assetId,
        "Monthly verification flagged a device as missing/lost.\n\n" +
        "Asset ID: " + assetId + "\n" +
        "User: " + (response["Current user (full name)"][0] || "unknown") + "\n" +
        "Location: " + (response["Current location"][0] || "unknown") + "\n" +
        "Time: " + new Date().toString()
      );
    } catch (err) { Logger.log("Email failed: " + err.message); }
  }

  Logger.log("Verified: " + assetId);
}


// ── FORM 6 HANDLER: Employee Exit ───────────────────────────
// Clears assigned user, marks Spare, logs to Change History

function handleEmployeeExit(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var assetsSheet = ss.getSheetByName(TABS.ASSETS);
  var historySheet = ss.getSheetByName(TABS.CHANGE_HISTORY);
  var response = e.namedValues;

  var assetId = response["Asset ID"][0].trim().toUpperCase();
  var row = findAssetRow(assetsSheet, assetId);
  if (!row) {
    Logger.log("Employee Exit: ID not found — " + assetId);
    return;
  }

  var data = assetsSheet.getDataRange().getValues();
  var oldUser = data[row - 1][5];

  // Log BEFORE clearing
  if (historySheet) {
    historySheet.appendRow([
      new Date(), assetId,
      response["Serial number"][0] || "",
      "Employee Exit — Device Return",
      "User: " + oldUser,
      "User: SPARE | Condition: " + (response["Device condition at return"][0] || ""),
      (response["Employee name (leaving)"][0] || "") + " left the company",
      "Form 6"
    ]);
  }

  // Update Assets
  assetsSheet.getRange(row, 6).setValue("");       // Clear user
  assetsSheet.getRange(row, 9).setValue("Spare");  // Mark Spare
  assetsSheet.getRange(row, 12).setValue(new Date());

  // If device condition is bad, mark In Repair instead
  var condition = response["Device condition at return"][0] || "";
  if (condition.indexOf("Needs repair") > -1 || condition.indexOf("Damaged") > -1) {
    assetsSheet.getRange(row, 9).setValue("In Repair");
  }
  if (condition.indexOf("Missing") > -1) {
    assetsSheet.getRange(row, 9).setValue("Lost");
  }

  Logger.log("Exit processed: " + assetId + " — " + (response["Employee name (leaving)"][0] || ""));
}

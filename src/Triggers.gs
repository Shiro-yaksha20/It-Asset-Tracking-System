// ════════════════════════════════════════════════════════════
//
//  PART 3: TRIGGERS + FORM SUBMIT HANDLERS
//
//  RUN setupTriggers ONCE after createAllForms.
//
// ════════════════════════════════════════════════════════════


function setupTriggers() {
  // Replace our own triggers if they exist, and leave any others alone
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (["onAnyFormSubmit", "sendVerificationReport"].indexOf(triggers[i].getHandlerFunction()) > -1) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  // One trigger for the entire spreadsheet — the router function
  // figures out which form submitted based on the tab name
  ScriptApp.newTrigger("onAnyFormSubmit")
    .forSpreadsheet(getMasterSpreadsheet())
    .onFormSubmit()
    .create();

  // On the 25th there is still time to check the devices that are left
  ScriptApp.newTrigger("sendVerificationReport").timeBased().onMonthDay(25).atHour(9).create();

  Logger.log("Trigger set up successfully.");
  Logger.log("Every form submission will now be routed automatically.");
  Logger.log("On the 25th of each month IT gets a list of devices nobody has checked yet.");
}


// ── ROUTER — detects which form submitted, calls the right handler ──

function onAnyFormSubmit(e) {
  // One submission at a time, so two registrations cannot get the same Asset ID
  var lock = LockService.getScriptLock();
  var sheetName = e.range.getSheet().getName();
  try {
    lock.waitLock(30000);

    if (sheetName === TABS.FORM1) handleAssetRegistration(e);
    if (sheetName === TABS.FORM2) handleAssetUpdate(e);
    if (sheetName === TABS.FORM3) handleRepairLog(e);
    if (sheetName === TABS.FORM4) handleLocationChange(e);
    if (sheetName === TABS.FORM5) handleMonthlyVerification(e);
    if (sheetName === TABS.FORM6) handleEmployeeExit(e);
    // Form 7 (Hardware Specs) is reference data: only check that the device exists
    if (sheetName === TABS.FORM7) findReportedAsset(e, getMasterTab(TABS.ASSETS));

  } catch (err) {
    Logger.log("ERROR in onAnyFormSubmit: " + err.message);
    alertIT("[IT Asset System] Script Error",
      "A form submission could not be processed. Please check it by hand.\n\n" +
      "Where: " + sheetName + ", row " + e.range.getRow() + "\n" +
      "Error: " + err.message);
    try { flagResponse(e, "ERROR — " + err.message); } catch (markErr) { Logger.log(markErr.message); }
  } finally {
    // Save everything first, or the next submission may still see the old Assets tab
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
}


// ── SHARED STEPS ────────────────────────────────────────────

// The device a form is about, or null if the Asset ID and serial number do not
// match one in Assets. Then IT is told, because the person who sent the form
// has already seen "recorded".
function findReportedAsset(e, assetsSheet) {
  var response = e.namedValues;
  var id = tidyCode(answer(response, "Asset ID"));
  var serial = answer(response, "Serial number");
  var data = assetsSheet.getDataRange().getValues();
  var problem = "NOT FOUND — there is no asset " + id;

  for (var i = 1; i < data.length; i++) {
    if (tidyCode(data[i][0]) !== id) continue;
    if (tidyCode(data[i][2]) === tidyCode(serial)) {
      return {
        row: i + 1, id: id, serial: data[i][2],
        user: data[i][5], department: data[i][6], location: data[i][7], status: data[i][8]
      };
    }
    problem = "WRONG SERIAL — " + id + " has another serial number than " + serial;
    break;
  }

  flagResponse(e, problem);
  var where = e.range.getSheet().getName() + ", row " + e.range.getRow();
  alertIT("[IT Asset] Form not applied — " + (id || "no Asset ID"),
    "A form was sent for a device that does not match the Assets tab, so nothing was changed there.\n\n" +
    "Problem: " + problem + "\n" +
    "Where: " + where + "\n" +
    "Submitted by: " + submittedBy(response));
  return null;
}

// Write the new values to Assets. The history comes first, so no change is without a record.
function changeAsset(assetsSheet, asset, changes) {
  var columns = { user: 6, department: 7, location: 8, status: 9 };
  for (var key in changes) {
    if (changes[key] !== asset[key]) {
      assetsSheet.getRange(asset.row, columns[key]).setValue(asText(changes[key]));
    }
  }
  assetsSheet.getRange(asset.row, 12).setValue(new Date());
}

function logChange(e, asset, type, before, after) {
  getMasterTab(TABS.CHANGE_HISTORY).appendRow([
    new Date(), asset.id, asText(String(asset.serial)), type,
    asText(before), asText(after),
    submittedBy(e.namedValues), e.range.getSheet().getName()
  ]);
}

function reportMissing(asset, source) {
  alertIT("[IT Asset] DEVICE MISSING — " + asset.id,
    source + "\n\n" +
    "Asset ID: " + asset.id + "\n" +
    "Serial number: " + asset.serial + "\n" +
    "User: " + (asset.user || "nobody") + "\n" +
    "Location: " + (asset.location || "unknown"));
}


// ── FORM 1 HANDLER: Asset Registration ──────────────────────
// Auto-generates Asset ID, writes to Assets tab

function handleAssetRegistration(e) {
  var assetsSheet = getMasterTab(TABS.ASSETS);
  var response = e.namedValues;
  var deviceType = answer(response, "Device type");
  var serial = answer(response, "Serial number").toUpperCase();

  if (isDuplicateSerial(assetsSheet, serial)) {
    flagResponse(e, "DUPLICATE — " + serial);
    alertIT("[IT Asset] Duplicate Serial Blocked — " + serial,
      "A registration was blocked because serial " + serial +
      " already exists in the Assets tab.\n\n" +
      "Submitted by: " + submittedBy(response) +
      "\nDevice type: " + deviceType);
    return;
  }

  var prefix = deviceType === "Laptop" ? "LT" :
               deviceType === "Desktop" ? "DT" : "PR";
  var assetId = generateNextAssetId(assetsSheet, prefix);
  var user = userName(answer(response, "Assigned user (full name)"));

  assetsSheet.appendRow([
    assetId,
    deviceType,
    asText(serial),
    asText(answer(response, "Brand / manufacturer")),
    asText(answer(response, "Model name (if known)")),
    asText(user),
    asText(answer(response, "Department")),
    asText(answer(response, "Location")),
    answer(response, "Device status") || "Active",
    deviceType === "Printer" ? answer(response, "Printer type") : "",
    new Date(),
    new Date(),
    asText(answer(response, "Notes"))
  ]);

  // Write Asset ID back to form response tab for reference
  writeResponseNote(e, "Asset ID", assetId);
  logChange(e, { id: assetId, serial: serial }, "New Registration", "", "Registered to " + (user || "SPARE"));

  Logger.log("Registered: " + assetId + " — " + serial);
}


// ── FORM 2 HANDLER: Asset Update ────────────────────────────
// Updates existing row in Assets, logs old→new in Change History

function handleAssetUpdate(e) {
  var assetsSheet = getMasterTab(TABS.ASSETS);
  var response = e.namedValues;
  var asset = findReportedAsset(e, assetsSheet);
  if (!asset) return;

  var changes = {
    user: userName(answer(response, "New user (full name)")),
    department: answer(response, "New department"),
    location: answer(response, "New location"),
    status: answer(response, "New status")
  };

  logChange(e, asset, "Asset Update",
    "User: " + asset.user + " | Dept: " + asset.department + " | Loc: " + asset.location + " | Status: " + asset.status,
    "User: " + changes.user + " | Dept: " + changes.department + " | Loc: " + changes.location + " | Status: " + changes.status +
      " | Reason: " + (answer(response, "Reason for change") || "not given"));
  changeAsset(assetsSheet, asset, changes);

  Logger.log("Updated: " + asset.id);
}


// ── FORM 3 HANDLER: Repair Log ──────────────────────────────
// Appends to Repair History, updates device status in Assets

function handleRepairLog(e) {
  var assetsSheet = getMasterTab(TABS.ASSETS);
  var response = e.namedValues;
  var outcome = answer(response, "Device status after repair");

  // The repair happened, so it is logged even if the Asset ID turns out to be wrong
  getMasterTab(TABS.REPAIR_HISTORY).appendRow([
    new Date(),
    asText(tidyCode(answer(response, "Asset ID"))),
    asText(answer(response, "Serial number")),
    answer(response, "Device type"),
    asText(answer(response, "Repair type")),
    asText(answer(response, "Description of issue")),
    asText(answer(response, "Work done")),
    asText(answer(response, "Repaired by")),
    asText(answer(response, "Repair cost")),
    asText(outcome),
    asText(answer(response, "Location"))
  ]);

  var asset = findReportedAsset(e, assetsSheet);
  if (!asset) return;

  var changes = {};
  if (outcome.indexOf("Spare") > -1) changes = { user: "", status: "Spare" };
  else if (outcome.indexOf("Fixed") === 0) changes = { status: "Active" };
  else if (outcome.indexOf("Cannot be fixed") > -1) changes = { status: "Scrapped" };
  else if (outcome.indexOf("Still in repair") > -1) changes = { status: "In Repair" };

  if (changes.status && changes.status !== asset.status) {
    logChange(e, asset, "Repair", "User: " + asset.user + " | Status: " + asset.status,
      "User: " + ("user" in changes ? "" : asset.user) + " | Status: " + changes.status);
  }
  changeAsset(assetsSheet, asset, changes);

  Logger.log("Repair logged: " + asset.id);
}


// ── FORM 4 HANDLER: Location / Department Change ────────────
// Updates Assets, logs to Change History

function handleLocationChange(e) {
  var assetsSheet = getMasterTab(TABS.ASSETS);
  var response = e.namedValues;
  var asset = findReportedAsset(e, assetsSheet);
  if (!asset) return;

  var changes = { department: answer(response, "New department"), location: answer(response, "New location") };
  logChange(e, asset, "Location / Dept Change",
    "Loc: " + asset.location + " | Dept: " + asset.department,
    "Loc: " + changes.location + " | Dept: " + changes.department +
      " | Reason: " + (answer(response, "Reason for move") || "not given"));
  changeAsset(assetsSheet, asset, changes);

  Logger.log("Location changed: " + asset.id);
}


// ── FORM 5 HANDLER: Monthly Verification ────────────────────
// Stamps the check, changes the status if needed, and points out
// answers that differ from the Assets tab

function handleMonthlyVerification(e) {
  var assetsSheet = getMasterTab(TABS.ASSETS);
  var response = e.namedValues;
  var asset = findReportedAsset(e, assetsSheet);
  if (!asset) return;

  var working = answer(response, "Is the device working properly?");
  var present = answer(response, "Is the device physically present at this location?");
  var missing = present.indexOf("missing") > -1;

  var status = asset.status;
  if (missing) status = "Lost";
  else if (working.indexOf("Not working") > -1) status = "In Repair";
  else if (status === "Lost") status = asset.user ? "Active" : "Spare"; // it is back

  if (status !== asset.status) {
    logChange(e, asset, "Monthly Verification", "Status: " + asset.status, "Status: " + status);
  }
  changeAsset(assetsSheet, asset, { status: status });
  assetsSheet.getRange(asset.row, columnFor(assetsSheet, "Last Verified")).setValue(new Date());
  if (missing && asset.status !== "Lost") {
    reportMissing(asset, "Monthly verification flagged a device as missing/lost.");
  }

  // A check does not move a device. It only shows where the Assets tab may be out of date.
  var differences = [
    ["user", asset.user, userName(answer(response, "Current user (full name)"))],
    ["department", asset.department, answer(response, "Current department")],
    ["location", asset.location, answer(response, "Current location")]
  ].filter(function (d) {
    return String(d[1]).trim().toLowerCase() !== d[2].toLowerCase();
  }).map(function (d) {
    return d[0] + " is " + (d[1] || "nobody") + " in Assets, " + (d[2] || "nobody") + " here";
  });
  if (differences.length) flagResponse(e, "CHECK — " + differences.join("; "));

  Logger.log("Verified: " + asset.id);
}


// ── FORM 6 HANDLER: Employee Exit ───────────────────────────
// Clears assigned user, marks Spare, logs to Change History

function handleEmployeeExit(e) {
  var assetsSheet = getMasterTab(TABS.ASSETS);
  var response = e.namedValues;
  var asset = findReportedAsset(e, assetsSheet);
  if (!asset) return;

  var condition = answer(response, "Device condition at return");
  var missing = condition.indexOf("Missing") > -1;
  var broken = condition.indexOf("Needs repair") > -1 || condition.indexOf("Damaged") > -1;
  // A device that was not returned keeps its last user: that is who to ask
  var changes = missing ? { status: "Lost" } : { user: "", status: broken ? "In Repair" : "Spare" };

  logChange(e, asset, "Employee Exit — Device Return",
    "User: " + asset.user + " | Status: " + asset.status,
    "User: " + (missing ? asset.user : "SPARE") + " | Status: " + changes.status + " | Condition: " + condition +
      " | " + (answer(response, "Employee name (leaving)") || "Employee") + " left the company");
  changeAsset(assetsSheet, asset, changes);
  if (missing) reportMissing(asset, "An employee left and the device was not returned.");

  Logger.log("Exit processed: " + asset.id);
}


// ── MONTHLY REPORT ──────────────────────────────────────────
// Runs by itself on the 25th. You can also run it by hand.

function sendVerificationReport() {
  var sheet = getMasterTab(TABS.ASSETS);
  var verifiedCol = columnFor(sheet, "Last Verified") - 1;
  var monthOf = function (date) { return Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM"); };
  var thisMonth = monthOf(new Date());

  var open = sheet.getDataRange().getValues().slice(1).filter(function (row) {
    if (!row[0] || row[8] === "Scrapped" || row[8] === "Lost") return false;
    return !(row[verifiedCol] && row[verifiedCol].getTime) || monthOf(row[verifiedCol]) !== thisMonth;
  });

  alertIT(
    open.length ? "[IT Asset] " + open.length + " not checked this month" : "[IT Asset] All devices are checked this month",
    open.map(function (row) {
      return row[0] + " | " + row[1] + " | " + (row[5] || "SPARE") + " | " + row[6] + " | " + row[7];
    }).join("\n") + "\n"
  );
}

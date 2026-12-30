// ════════════════════════════════════════════════════════════
//
//  PART 2: ALL 7 FORM BUILDERS
//
// ════════════════════════════════════════════════════════════


// ── FORM 1: ASSET REGISTRATION (IT only) ────────────────────

function buildAssetRegistration() {
  var form = FormApp.create("Asset Registration — " + CONFIG.ORG_NAME);
  form.setDescription(
    "IT USE ONLY — Register a new device into the asset tracking system.\n\n" +
    "Use this form when:\n" +
    "- A brand new device arrives (laptop, desktop, or printer)\n" +
    "- A Discovery form entry is being formally registered\n" +
    "- A spare device needs to be logged into inventory\n\n" +
    "Asset ID will be auto-assigned by the system after submission."
  );
  form.setCollectEmail(true);
  form.setAllowResponseEdits(false);
  form.setConfirmationMessage(
    "Device registered. Asset ID will be assigned automatically in the sheet."
  );

  var deviceType = form.addListItem()
    .setTitle("Device type")
    .setRequired(true);

  var printerPage = form.addPageBreakItem()
    .setTitle("Printer details");

  form.addMultipleChoiceItem()
    .setTitle("Printer type")
    .setRequired(true)
    .setChoiceValues(PRINTER_TYPES);

  var detailsPage = form.addPageBreakItem()
    .setTitle("Device details");

  // Only printers get the printer page
  deviceType.setChoices(DEVICE_TYPES.map(function (type) {
    return deviceType.createChoice(type, type === "Printer" ? printerPage : detailsPage);
  }));

  form.addTextItem()
    .setTitle("Serial number")
    .setHelpText(
      "Check the sticker on the device. For assembled PCs with no serial, " +
      "type ASSEMBLED followed by a unique identifier (e.g. ASSEMBLED-ADMIN-PC03)."
    )
    .setRequired(true);

  form.addMultipleChoiceItem()
    .setTitle("Brand / manufacturer")
    .setRequired(true)
    .setChoiceValues(CONFIG.BRANDS);

  form.addTextItem()
    .setTitle("Model name (if known)")
    .setHelpText("Example: HP ProBook 450 G8, Dell Latitude 5520. Leave blank if unsure.")
    .setRequired(false);

  form.addListItem()
    .setTitle("Department")
    .setRequired(true)
    .setChoiceValues(CONFIG.DEPARTMENTS);

  form.addListItem()
    .setTitle("Location")
    .setRequired(true)
    .setChoiceValues(CONFIG.LOCATIONS);

  form.addTextItem()
    .setTitle("Assigned user (full name)")
    .setHelpText("For laptops and desktops. Leave blank if device is Spare or unassigned.")
    .setRequired(false);

  form.addMultipleChoiceItem()
    .setTitle("Device status")
    .setRequired(true)
    .setChoiceValues(DEVICE_STATUS);

  form.addParagraphTextItem()
    .setTitle("Notes")
    .setHelpText("Any additional info — purchase date, PO number, condition, etc.")
    .setRequired(false);

  return form;
}


// ── FORM 2: ASSET UPDATE (user/department change) ───────────

function buildAssetUpdate() {
  var form = FormApp.create("Asset Update — " + CONFIG.ORG_NAME);
  form.setDescription(
    "Use this form when a device changes hands — new user, new department, " +
    "or status change (Active to Spare, etc.).\n\n" +
    "You must know the Asset ID (e.g. LT001, DT015). " +
    "Check the label on the device or the master sheet."
  );
  form.setCollectEmail(true);
  form.setAllowResponseEdits(false);
  form.setConfirmationMessage(
    "Update recorded. The master sheet will be updated automatically."
  );

  form.addTextItem()
    .setTitle("Asset ID")
    .setHelpText("e.g. LT001, DT015, PR003 — check the label on the device.")
    .setRequired(true);

  form.addTextItem()
    .setTitle("Serial number")
    .setHelpText("For verification — must match the existing record.")
    .setRequired(true);

  form.addListItem()
    .setTitle("Device type")
    .setRequired(true)
    .setChoiceValues(DEVICE_TYPES);

  form.addTextItem()
    .setTitle("Previous user (full name)")
    .setHelpText("Who had this device before? Type SPARE if it was unassigned.")
    .setRequired(true);

  form.addTextItem()
    .setTitle("New user (full name)")
    .setHelpText("Who is getting this device now? Type SPARE if returning to inventory.")
    .setRequired(true);

  form.addListItem()
    .setTitle("New department")
    .setRequired(true)
    .setChoiceValues(CONFIG.DEPARTMENTS);

  form.addListItem()
    .setTitle("New location")
    .setRequired(true)
    .setChoiceValues(CONFIG.LOCATIONS);

  form.addMultipleChoiceItem()
    .setTitle("New status")
    .setRequired(true)
    .setChoiceValues(DEVICE_STATUS);

  form.addTextItem()
    .setTitle("Reason for change")
    .setHelpText("e.g. Employee transfer, employee left, device upgrade, etc.")
    .setRequired(true);

  form.addParagraphTextItem()
    .setTitle("Notes")
    .setRequired(false);

  return form;
}


// ── FORM 3: REPAIR LOG ──────────────────────────────────────

function buildRepairLog() {
  var form = FormApp.create("Repair Log — " + CONFIG.ORG_NAME);
  form.setDescription(
    "Log any repair, service, or maintenance done on a device.\n\n" +
    "Fill this form every time a device is repaired — whether it's " +
    "a RAM upgrade, screen replacement, OS reinstall, or external service."
  );
  form.setCollectEmail(true);
  form.setAllowResponseEdits(false);
  form.setConfirmationMessage(
    "Repair logged. The device's repair history has been updated."
  );

  form.addTextItem()
    .setTitle("Asset ID")
    .setHelpText("e.g. LT001, DT015 — check the label on the device.")
    .setRequired(true);

  form.addTextItem()
    .setTitle("Serial number")
    .setHelpText("For verification.")
    .setRequired(true);

  form.addListItem()
    .setTitle("Device type")
    .setRequired(true)
    .setChoiceValues(DEVICE_TYPES);

  form.addTextItem()
    .setTitle("Current user (full name)")
    .setHelpText("Who is currently using this device? Type SPARE if unassigned.")
    .setRequired(true);

  form.addListItem()
    .setTitle("Location")
    .setRequired(true)
    .setChoiceValues(CONFIG.LOCATIONS);

  form.addMultipleChoiceItem()
    .setTitle("Repair type")
    .setRequired(true)
    .setChoiceValues([
      "Hardware — RAM upgrade/replacement",
      "Hardware — Storage (HDD/SSD) replacement",
      "Hardware — Screen replacement",
      "Hardware — Keyboard/trackpad",
      "Hardware — Battery replacement",
      "Hardware — Motherboard/power supply",
      "Hardware — Other component",
      "Software — OS reinstall/upgrade",
      "Software — Driver/application issue",
      "Software — Virus/malware cleanup",
      "Peripheral — charger/cable/adapter",
      "Printer — toner/cartridge replacement",
      "Printer — paper jam/roller fix",
      "Printer — head/nozzle maintenance",
      "External service (sent to vendor)",
      "Other"
    ]);

  form.addParagraphTextItem()
    .setTitle("Description of issue")
    .setHelpText("What was wrong with the device?")
    .setRequired(true);

  form.addParagraphTextItem()
    .setTitle("Work done")
    .setHelpText("What repair/service was performed?")
    .setRequired(true);

  form.addTextItem()
    .setTitle("Repaired by")
    .setHelpText("Name of IT person or external vendor who did the repair.")
    .setRequired(true);

  form.addMultipleChoiceItem()
    .setTitle("Repair cost")
    .setRequired(true)
    .setChoiceValues([
      "No cost (internal IT)",
      "Under warranty (vendor)",
      "Paid — under Rs 1,000",
      "Paid — Rs 1,000 to Rs 5,000",
      "Paid — Rs 5,000 to Rs 15,000",
      "Paid — above Rs 15,000"
    ]);

  form.addMultipleChoiceItem()
    .setTitle("Device status after repair")
    .setRequired(true)
    .setChoiceValues([
      "Fixed — returned to user",
      "Fixed — marked Spare",
      "Still in repair",
      "Cannot be fixed — scrapped"
    ]);

  return form;
}


// ── FORM 4: LOCATION / DEPARTMENT CHANGE ────────────────────

function buildLocationChange() {
  var form = FormApp.create("Location / Department Change — " + CONFIG.ORG_NAME);
  form.setDescription(
    "Use this form when a device physically moves to a different " +
    "office/site or is reassigned to a different department — " +
    "WITHOUT changing the user.\n\n" +
    "If the user is also changing, use the Asset Update form instead."
  );
  form.setCollectEmail(true);
  form.setAllowResponseEdits(false);
  form.setConfirmationMessage(
    "Location/department change recorded."
  );

  form.addTextItem()
    .setTitle("Asset ID")
    .setHelpText("e.g. LT001, DT015, PR003")
    .setRequired(true);

  form.addTextItem()
    .setTitle("Serial number")
    .setRequired(true);

  form.addListItem()
    .setTitle("Device type")
    .setRequired(true)
    .setChoiceValues(DEVICE_TYPES);

  form.addTextItem()
    .setTitle("Current user (full name)")
    .setHelpText("Type SPARE if device is unassigned.")
    .setRequired(true);

  form.addListItem()
    .setTitle("Previous location")
    .setRequired(true)
    .setChoiceValues(CONFIG.LOCATIONS);

  form.addListItem()
    .setTitle("New location")
    .setRequired(true)
    .setChoiceValues(CONFIG.LOCATIONS);

  form.addListItem()
    .setTitle("Previous department")
    .setRequired(true)
    .setChoiceValues(CONFIG.DEPARTMENTS);

  form.addListItem()
    .setTitle("New department")
    .setRequired(true)
    .setChoiceValues(CONFIG.DEPARTMENTS);

  form.addTextItem()
    .setTitle("Reason for move")
    .setHelpText("e.g. Office relocation, project transfer, site closure")
    .setRequired(true);

  return form;
}


// ── FORM 5: MONTHLY VERIFICATION ────────────────────────────

function buildMonthlyVerification() {
  var form = FormApp.create("Monthly Device Verification — " + CONFIG.ORG_NAME);
  form.setDescription(
    "Monthly check — confirm that the device is still with the " +
    "same user, at the same location, and in working condition.\n\n" +
    "Every device with an Asset ID label must be verified once per month. " +
    "Scan the QR code on the label or fill in the Asset ID manually."
  );
  form.setCollectEmail(true);
  form.setAllowResponseEdits(false);
  form.setConfirmationMessage(
    "Verification recorded for this month. Thank you!"
  );

  var assetId = form.addTextItem()
    .setTitle("Asset ID")
    .setHelpText("e.g. LT001, DT015 — from the label on the device.")
    .setRequired(true);

  // Put this link in the QR codes on the labels, and the form opens with the Asset ID filled in
  Logger.log("Link for QR labels: " + form.createResponse()
    .withItemResponse(assetId.createResponse("{id}"))
    .toPrefilledUrl().replace("%7Bid%7D", "{id}"));

  form.addTextItem()
    .setTitle("Serial number")
    .setHelpText("For verification — check the device sticker.")
    .setRequired(true);

  form.addListItem()
    .setTitle("Device type")
    .setRequired(true)
    .setChoiceValues(DEVICE_TYPES);

  form.addTextItem()
    .setTitle("Current user (full name)")
    .setHelpText("Who currently has this device? Type SPARE if unassigned.")
    .setRequired(true);

  form.addListItem()
    .setTitle("Current department")
    .setRequired(true)
    .setChoiceValues(CONFIG.DEPARTMENTS);

  form.addListItem()
    .setTitle("Current location")
    .setRequired(true)
    .setChoiceValues(CONFIG.LOCATIONS);

  form.addMultipleChoiceItem()
    .setTitle("Is the device working properly?")
    .setRequired(true)
    .setChoiceValues([
      "Yes — no issues",
      "Minor issue — still usable",
      "Major issue — needs repair soon",
      "Not working — needs immediate attention"
    ]);

  form.addMultipleChoiceItem()
    .setTitle("Is the device physically present at this location?")
    .setRequired(true)
    .setChoiceValues([
      "Yes — device is here",
      "No — device has been moved (fill Location Change form)",
      "No — device is missing/lost"
    ]);

  form.addParagraphTextItem()
    .setTitle("Notes")
    .setHelpText("Any issues, observations, or changes to report?")
    .setRequired(false);

  return form;
}


// ── FORM 6: EMPLOYEE EXIT (device return) ───────────────────

function buildEmployeeExit() {
  var form = FormApp.create("Employee Exit — Device Return — " + CONFIG.ORG_NAME);
  form.setDescription(
    "Use this form when an employee is leaving the company.\n\n" +
    "The device must be returned, checked, and marked as Spare. " +
    "Fill one form per device — if the employee had multiple devices, " +
    "submit once for each.\n\n" +
    "IT USE ONLY."
  );
  form.setCollectEmail(true);
  form.setAllowResponseEdits(false);
  form.setConfirmationMessage(
    "Device return recorded. Device status updated to Spare."
  );

  form.addTextItem()
    .setTitle("Asset ID")
    .setHelpText("e.g. LT001, DT015")
    .setRequired(true);

  form.addTextItem()
    .setTitle("Serial number")
    .setRequired(true);

  form.addListItem()
    .setTitle("Device type")
    .setRequired(true)
    .setChoiceValues(DEVICE_TYPES);

  form.addTextItem()
    .setTitle("Employee name (leaving)")
    .setRequired(true);

  form.addTextItem()
    .setTitle("Employee ID (if known)")
    .setHelpText("Leave blank if unknown.")
    .setRequired(false);

  form.addListItem()
    .setTitle("Department")
    .setRequired(true)
    .setChoiceValues(CONFIG.DEPARTMENTS);

  form.addListItem()
    .setTitle("Location")
    .setRequired(true)
    .setChoiceValues(CONFIG.LOCATIONS);

  form.addMultipleChoiceItem()
    .setTitle("Device condition at return")
    .setRequired(true)
    .setChoiceValues([
      "Good — ready to reassign",
      "Minor issues — usable after cleanup",
      "Needs repair before reassigning",
      "Damaged — needs assessment",
      "Missing / not returned"
    ]);

  form.addMultipleChoiceItem()
    .setTitle("Charger / power cable returned?")
    .setRequired(true)
    .setChoiceValues(["Yes","No","Not applicable (desktop)"]);

  form.addMultipleChoiceItem()
    .setTitle("Laptop bag returned?")
    .setRequired(false)
    .setChoiceValues(["Yes","No","Not applicable"]);

  form.addMultipleChoiceItem()
    .setTitle("Data wiped?")
    .setRequired(true)
    .setChoiceValues([
      "Yes — full wipe done",
      "No — pending wipe",
      "No — data needs to be backed up first"
    ]);

  form.addParagraphTextItem()
    .setTitle("Notes")
    .setHelpText("Any observations — missing parts, damage details, handover remarks.")
    .setRequired(false);

  return form;
}


// ── FORM 7: HARDWARE SPECS (IT manual entry) ────────────────

function buildHardwareSpecs() {
  var form = FormApp.create("Hardware Specs Entry — " + CONFIG.ORG_NAME);
  form.setDescription(
    "IT USE ONLY — Manually enter hardware specifications for a device.\n\n" +
    "Use this during physical audits or when setting up a new device. " +
    "The Asset ID must already exist in the system (register the device first)."
  );
  form.setCollectEmail(true);
  form.setAllowResponseEdits(false);
  form.setConfirmationMessage(
    "Hardware specs recorded for this device."
  );

  form.addTextItem()
    .setTitle("Asset ID")
    .setHelpText("e.g. LT001, DT015 — device must already be registered.")
    .setRequired(true);

  form.addTextItem()
    .setTitle("Serial number")
    .setHelpText("For verification.")
    .setRequired(true);

  form.addListItem()
    .setTitle("Device type")
    .setRequired(true)
    .setChoiceValues(["Laptop","Desktop"]);

  form.addMultipleChoiceItem()
    .setTitle("Processor (CPU)")
    .setRequired(true)
    .setChoiceValues([
      "Intel Core i3","Intel Core i5","Intel Core i7","Intel Core i9",
      "Intel Pentium / Celeron",
      "AMD Ryzen 3","AMD Ryzen 5","AMD Ryzen 7","AMD Ryzen 9",
      "AMD Athlon","Apple M1/M2/M3","Other / Unknown"
    ]);

  form.addTextItem()
    .setTitle("Processor model (if known)")
    .setHelpText("e.g. i5-1235U, Ryzen 5 5600H. Leave blank if unsure.")
    .setRequired(false);

  form.addMultipleChoiceItem()
    .setTitle("RAM (installed)")
    .setRequired(true)
    .setChoiceValues([
      "2 GB","4 GB","8 GB","16 GB","32 GB","64 GB","Other / Unknown"
    ]);

  form.addMultipleChoiceItem()
    .setTitle("Storage type")
    .setRequired(true)
    .setChoiceValues([
      "HDD (Hard Disk Drive)","SSD (Solid State Drive)","NVMe SSD",
      "HDD + SSD (both installed)","Unknown"
    ]);

  form.addMultipleChoiceItem()
    .setTitle("Storage capacity")
    .setRequired(true)
    .setChoiceValues([
      "128 GB","256 GB","500 GB / 512 GB","1 TB","2 TB","Other / Unknown"
    ]);

  form.addMultipleChoiceItem()
    .setTitle("Operating system")
    .setRequired(true)
    .setChoiceValues([
      "Windows 10","Windows 11","Windows 7 or older",
      "macOS","Linux / Ubuntu","No OS installed","Other / Unknown"
    ]);

  form.addTextItem()
    .setTitle("OS version / build (if known)")
    .setHelpText("e.g. Windows 11 23H2, macOS Sonoma 14.5. Leave blank if unsure.")
    .setRequired(false);

  form.addMultipleChoiceItem()
    .setTitle("Screen size (laptops only)")
    .setRequired(false)
    .setChoiceValues([
      "13 inch","14 inch","15.6 inch","17 inch",
      "Not applicable (desktop)","Other / Unknown"
    ]);

  form.addParagraphTextItem()
    .setTitle("Additional notes")
    .setHelpText("Anything else — graphics card, touchscreen, upgraded parts, etc.")
    .setRequired(false);

  return form;
}

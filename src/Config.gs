// ════════════════════════════════════════════════════════════
// CONFIG — Customize everything in this file for your org
// ════════════════════════════════════════════════════════════
//
// This is the ONLY file you need to edit before deploying.
// Nothing elsewhere in the project should need changes.
//
// ════════════════════════════════════════════════════════════

var CONFIG = {

  // Your organization's name — shown in form titles/descriptions
  // and in the generated spreadsheet's name.
  ORG_NAME: "Your Company Name",

  // Where error alerts and "device missing" alerts get sent.
  IT_EMAIL: "your-it-email@company.com",

  // Department list shown as a dropdown on every form.
  // Replace with your own org's departments.
  DEPARTMENTS: [
    "Accounts",
    "Administration",
    "Engineering",
    "Finance",
    "Human Resources",
    "IT",
    "Operations",
    "Procurement",
    "Sales & Marketing",
    "Warehouse / Stores"
  ],

  // Physical locations / sites shown as a dropdown on every form.
  // Replace with your own org's offices, plants, or sites.
  LOCATIONS: [
    "Head Office",
    "Branch Office 1",
    "Branch Office 2",
    "Warehouse",
    "Remote / Work From Home"
  ],

  // Device brands available in the dropdown. Add/remove as needed.
  BRANDS: [
    "HP", "Dell", "Lenovo", "Apple", "Acer", "Asus",
    "Samsung", "Microsoft (Surface)", "Toshiba", "Sony",
    "LG", "Fujitsu", "Huawei", "MSI", "Canon", "Epson",
    "Brother", "Zebranics", "Assembled", "Other"
  ]

};


// ── Fixed enums ──────────────────────────────────────────────
// These are generic categories that rarely need customization.
// Edit only if your workflow genuinely needs different options.

var DEVICE_TYPES = ["Laptop", "Desktop", "Printer"];

var PRINTER_TYPES = [
  "A4 Black & White",
  "A3 Black & White",
  "A4 Colour",
  "A3 Colour",
  "Photo / Picture Printer"
];

var DEVICE_STATUS = [
  "Active",
  "Spare",
  "In Repair",
  "Scrapped",
  "Lost"
];

// Tab names — forms use simple names, master tabs are descriptive
var TABS = {
  FORM1: "Form 1",
  FORM2: "Form 2",
  FORM3: "Form 3",
  FORM4: "Form 4",
  FORM5: "Form 5",
  FORM6: "Form 6",
  FORM7: "Form 7",
  ASSETS: "Assets",
  USERS: "Users",
  CHANGE_HISTORY: "Change History",
  REPAIR_HISTORY: "Repair History",
  BULK_IMPORT: "Bulk Import"
};

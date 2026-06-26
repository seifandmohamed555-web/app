// ═══════════════════════════════════════════════════════════════
//  Remote Operations Specialist — Google Sheets Integration
//  Paste this entire file into Google Apps Script, then deploy
//  as a Web App (Anyone can access).
// ═══════════════════════════════════════════════════════════════

var SHEET_NAME = "Applications"; // Name of the sheet tab

// ── Column headers (auto-created on first run) ─────────────────
var HEADERS = [
  "Timestamp",
  "Full Name",
  "Email",
  "WhatsApp",
  "Status",
  "CEFR Level",
  "IP / Source"
];

// ── doGet: receives form data via URL parameters ───────────────
function doGet(e) {
  try {
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = getOrCreateSheet(ss);

    var p = e.parameter;

    sheet.appendRow([
      new Date(),                          // Timestamp
      p.name        || "",                 // Full Name
      p.email       || "",                 // Email
      p.whatsapp    || "",                 // WhatsApp
      p.status      || "",                 // Status
      p.cefrLevel   || "Not evaluated",    // CEFR Level
      p.source      || "web-form"          // Source
    ]);

    // ── Format last row ──────────────────────────────────────
    formatLastRow(sheet);

    return ContentService
      .createTextOutput(JSON.stringify({ success: true, message: "Data saved successfully." }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── Helper: get or create the sheet ────────────────────────────
function getOrCreateSheet(ss) {
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  // Write headers if the sheet is empty
  if (sheet.getLastRow() === 0) {
    var headerRow = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRow.setValues([HEADERS]);

    // Style the header row
    headerRow.setBackground("#1a56db");
    headerRow.setFontColor("#ffffff");
    headerRow.setFontWeight("bold");
    headerRow.setFontSize(11);

    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 160); // Timestamp
    sheet.setColumnWidth(2, 180); // Full Name
    sheet.setColumnWidth(3, 210); // Email
    sheet.setColumnWidth(4, 140); // WhatsApp
    sheet.setColumnWidth(5, 130); // Status
    sheet.setColumnWidth(6, 110); // CEFR Level
    sheet.setColumnWidth(7, 100); // Source
  }

  return sheet;
}

// ── Helper: colour-code CEFR cell ──────────────────────────────
function formatLastRow(sheet) {
  var lastRow  = sheet.getLastRow();
  var cefrCol  = 6; // Column F = CEFR Level
  var cefrCell = sheet.getRange(lastRow, cefrCol);
  var level    = cefrCell.getValue();

  var colors = {
    "A1": { bg: "#fee2e2", fg: "#991b1b" },
    "A2": { bg: "#ffedd5", fg: "#9a3412" },
    "B1": { bg: "#fef9c3", fg: "#854d0e" },
    "B2": { bg: "#d1fae5", fg: "#065f46" },
    "C1": { bg: "#dbeafe", fg: "#1e40af" },
    "C2": { bg: "#ede9fe", fg: "#5b21b6" }
  };

  if (colors[level]) {
    cefrCell.setBackground(colors[level].bg);
    cefrCell.setFontColor(colors[level].fg);
    cefrCell.setFontWeight("bold");
  }

  // Alternate row shading
  var rowRange = sheet.getRange(lastRow, 1, 1, HEADERS.length);
  if (lastRow % 2 === 0) {
    rowRange.setBackground("#f8faff");
  } else {
    rowRange.setBackground("#ffffff");
  }
}

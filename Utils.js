/**
 * Ensures a sheet exists with the specified headers.
 * Creates the sheet if missing, or updates headers if mismatch is detected.
 * @param {Spreadsheet} ss - The active spreadsheet
 * @param {string} name - Sheet name to ensure
 * @param {Array<string>} headers - Array of header values for row 1
 * @returns {Sheet} The ensured sheet
 */
function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);

  if (sh.getLastRow() < 1) sh.appendRow(headers);

  const existing = sh.getRange(1, 1, 1, headers.length).getValues()[0];
  const needsHeaders = existing.join("|").trim() !== headers.join("|").trim();
  if (needsHeaders) sh.getRange(1, 1, 1, headers.length).setValues([headers]);

  return sh;
}

/**
 * Ensures the USERS sheet exists with proper headers.
 * @param {Spreadsheet} ss - The active spreadsheet
 * @returns {void}
 */
function ensureUsersSheet_(ss) {
  let sh = ss.getSheetByName(USERS_SHEET);
  if (!sh) sh = ss.insertSheet(USERS_SHEET);

  const headers = ["Name","Language","Email","Slack ID"];
  if (sh.getLastRow() < 1) sh.appendRow(headers);

  const existing = sh.getRange(1, 1, 1, 4).getValues()[0];
  if (existing.join("|").trim() !== headers.join("|").trim()) {
    sh.getRange(1, 1, 1, 4).setValues([headers]);
  }
}

/**
 * Applies formatting and data validations to the USERS sheet.
 * Freezes header row, makes language dropdown (EN/ES/ZH), and applies styling.
 * @param {Sheet} sh - The USERS sheet
 * @returns {void}
 */
function formatUsersSheet_(sh) {
  if (!sh) return;
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, USERS_SHEET_COLS).setFontWeight("bold");

  // Language dropdown in USERS!B2:B1000
  const langRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(["EN","ES","ZH"], true)
    .setAllowInvalid(false)
    .build();
  sh.getRange("B2:B1000").setDataValidation(langRule);
}

/**
 * Checks if an owner name exists in the USERS sheet (case-insensitive).
 * Uses cached user list for better performance.
 * @param {Spreadsheet} ss - The active spreadsheet
 * @param {string} ownerName - Owner name to check
 * @returns {boolean} True if owner exists, false otherwise
 */
function ownerExists_(ss, ownerName) {
  const cachedUsers = getUsersCached_(ss);
  const lowerName = ownerName.trim().toLowerCase();
  return cachedUsers.some(u => u.name.toLowerCase() === lowerName);
}

/**
 * Applies data validations (dropdowns) to a language sheet.
 * Validates Owner (against USERS sheet), Due date, Priority, and Status columns.
 * @param {Sheet} sheet - The language sheet (EN/ES/ZH)
 * @param {string} name - Language code ("EN", "ES", or "ZH")
 * @returns {void}
 */
function applyValidations_(sheet, name) {
  const cfg = CONFIG[name];
  const ss = SpreadsheetApp.getActive();

  const priorityList = Object.keys(cfg.priorityToCode);
  const statusList = Object.keys(cfg.statusToCode);

  const priorityRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(priorityList, true)
    .setAllowInvalid(false)
    .build();

  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(statusList, true)
    .setAllowInvalid(false)
    .build();

  const dateRule = SpreadsheetApp.newDataValidation()
    .requireDate()
    .setAllowInvalid(false)
    .build();

  const usersSheet = ss.getSheetByName(USERS_SHEET);
  const namesRange = usersSheet.getRange("A2:A1000");
  const ownerRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(namesRange, true)
    .setAllowInvalid(false)
    .build();

  sheet.getRange(2, COL_OWNER, 1999).setDataValidation(ownerRule);     // Owner (Col B)
  sheet.getRange(2, COL_DUE_DATE, 1999).setDataValidation(dateRule);   // Due date (Col C)
  sheet.getRange(2, COL_PRIORITY, 1999).setDataValidation(priorityRule); // Priority (Col D)
  sheet.getRange(2, COL_STATUS, 1999).setDataValidation(statusRule);   // Status (Col E)
  // Project (Col F) - no validation needed, free text
}
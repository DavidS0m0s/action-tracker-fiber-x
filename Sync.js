/**
 * Handles a single row edit by syncing it to the DATA sheet and other language sheets.
 * Converts user-readable values to internal codes and triggers translation.
 * @param {Spreadsheet} ss - The active spreadsheet
 * @param {Sheet} sheet - The sheet being edited
 * @param {string} sheetName - Language sheet name ("EN", "ES", or "ZH")
 * @param {number} row - Row number being edited
 * @returns {void}
 */
function handleRowEdit(ss, sheet, sheetName, row) {
  const cfg = CONFIG[sheetName];
  const dataSheet = ss.getSheetByName(DATA_SHEET);

  const values = sheet.getRange(row, 1, 1, LANG_SHEET_COLS).getValues()[0];

  // Ensure Action ID
  let id = (values[COL_ID - 1] || "").toString().trim();
  if (!id) {
    id = "AT-" + Utilities.getUuid();
    sheet.getRange(row, COL_ID).setValue(id);
  }
  const dataRow = findOrAppendByIdCached_(dataSheet, id);

  const owner = (values[COL_OWNER - 1] || "").toString().trim();
  const due = values[COL_DUE_DATE - 1] || "";
  const priorityText = (values[COL_PRIORITY - 1] || "").toString().trim();
  const statusText = (values[COL_STATUS - 1] || "").toString().trim();
  const project = (values[COL_PROJECT - 1] || "").toString().trim();
  const task = (values[COL_TASK - 1] || "").toString().trim();
  const comments = (values[COL_COMMENTS - 1] || "").toString().trim();

  // Convert to codes
  const priorityCode = cfg.priorityToCode[priorityText] || PRIORITY_MEDIUM;
  const statusCode = cfg.statusToCode[statusText] || STATUS_NOT_STARTED;

  // Translate task and comments
  const taskTri = translateTri(task, cfg.lang);
  const comTri = translateTri(comments, cfg.lang);

  const now = new Date();
  const who = Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || "System";

  // Update DATA sheet
  dataSheet.getRange(dataRow, 1, 1, DATA_SHEET_COLS).setValues([[
    id,
    owner,
    due,
    priorityCode,
    statusCode,
    project,
    taskTri.en, taskTri.es, taskTri.zh,
    comTri.en, comTri.es, comTri.zh,
    now,
    who
  ]]);

  // Sync to all language sheets
  syncFromDataRow(ss, dataRow);
}
/**
 * Syncs a row from the DATA sheet to all language sheets (EN, ES, ZH).
 * Converts internal codes back to user-readable values for each language.
 * Batches all sheet updates together for better performance.
 * @param {Spreadsheet} ss - The active spreadsheet
 * @param {number} dataRow - Row number in DATA sheet to sync
 * @returns {void}
 */
function syncFromDataRow(ss, dataRow) {
  const dataSheet = ss.getSheetByName(DATA_SHEET);
  const row = dataSheet.getRange(dataRow, 1, 1, DATA_SHEET_COLS).getValues()[0];

  const id = row[DATA_COL_ID - 1];
  const owner = row[DATA_COL_OWNER - 1];
  const due = row[DATA_COL_DUE_DATE - 1];
  const priorityCode = row[DATA_COL_PRIORITY_CODE - 1];
  const statusCode = row[DATA_COL_STATUS_CODE - 1];
  const project = row[DATA_COL_PROJECT - 1] || "";

  const taskEN = row[DATA_COL_TASK_EN - 1] || "";
  const taskES = row[DATA_COL_TASK_ES - 1] || "";
  const taskZH = row[DATA_COL_TASK_ZH - 1] || "";

  const comEN = row[DATA_COL_COMMENT_EN - 1] || "";
  const comES = row[DATA_COL_COMMENT_ES - 1] || "";
  const comZH = row[DATA_COL_COMMENT_ZH - 1] || "";

  const lastUpdated = row[DATA_COL_LAST_UPDATED - 1] || "";
  const updatedBy = row[DATA_COL_UPDATED_BY - 1] || "";

  const payloadBySheet = {
    EN: [id, owner, due, CONFIG.EN.codeToPriority[priorityCode] || "", CONFIG.EN.codeToStatus[statusCode] || "", project, taskEN, comEN, lastUpdated, updatedBy],
    ES: [id, owner, due, CONFIG.ES.codeToPriority[priorityCode] || "", CONFIG.ES.codeToStatus[statusCode] || "", project, taskES, comES, lastUpdated, updatedBy],
    ZH: [id, owner, due, CONFIG.ZH.codeToPriority[priorityCode] || "", CONFIG.ZH.codeToStatus[statusCode] || "", project, taskZH, comZH, lastUpdated, updatedBy]
  };

  // Batch updates to all sheets instead of doing them individually
  const sheetUpdates = [];
  Object.keys(CONFIG).forEach(name => {
    const sh = ss.getSheetByName(name);
    const targetRow = findOrAppendByIdCached_(sh, id);
    sheetUpdates.push({ sheet: sh, row: targetRow, data: payloadBySheet[name] });
  });

  // Execute all batch updates
  sheetUpdates.forEach(update => {
    update.sheet.getRange(update.row, 1, 1, LANG_SHEET_COLS).setValues([update.data]);
  });
}
/**
 * Translates text to all three languages (EN, ES, ZH).
 * If text is already in the source language, copies it without translation.
 * For texts over 4000 characters, skips translation to avoid API limits.
 * @param {string} text - Text to translate
 * @param {string} sourceLang - Source language code ("en", "es", or "zh-CN")
 * @returns {Object} Object with keys en, es, zh containing translated text
 */
function translateTri(text, sourceLang) {
  const clean = (text || "").toString();
  if (!clean.trim()) return { en: "", es: "", zh: "" };

  if (clean.length > 4000) {
    const out = { en: "", es: "", zh: "" };
    if (sourceLang === "en") out.en = clean;
    if (sourceLang === "es") out.es = clean;
    if (sourceLang === "zh-CN") out.zh = clean;
    return out;
  }

  const out = { en: "", es: "", zh: "" };
  try {
    out.en = (sourceLang === "en") ? clean : LanguageApp.translate(clean, sourceLang, "en");
    out.es = (sourceLang === "es") ? clean : LanguageApp.translate(clean, sourceLang, "es");
    out.zh = (sourceLang === "zh-CN") ? clean : LanguageApp.translate(clean, sourceLang, "zh-CN");
  } catch (err) {
    if (sourceLang === "en") out.en = clean;
    if (sourceLang === "es") out.es = clean;
    if (sourceLang === "zh-CN") out.zh = clean;
  }
  return out;
}
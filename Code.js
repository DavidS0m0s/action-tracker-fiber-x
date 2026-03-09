/**
 * Trilingual Action Tracker (EN / ES / ZH) with bidirectional sync + translation.
 * Source of truth: DATA sheet (hidden).
 *
 * PERFORMANCE OPTIMIZATIONS:
 * - Aggressive caching: Task IDs (6h), Users (12h), Projects (12h)
 * - Batch operations: Multiple sheet updates grouped together
 * - Cache warming on initialization for instant data access
 * - Cache invalidation on manual updates
 *
 * Language sheet columns (EN/ES/ZH):
 * A Action ID | B Owner | C Due date | D Priority | E Status | F Project | G Task | H Comments | I Last updated | J Updated by
 *
 * DATA sheet columns:
 * A Action ID | B Owner | C Due date | D Priority_Code | E Status_Code | F Project
 * G Task_EN | H Task_ES | I Task_ZH
 * J Comment_EN | K Comment_ES | L Comment_ZH
 * M Last updated | N Updated by
 *
 * USERS sheet columns:
 * A Name | B Language | C Email | D Slack ID
 */

const DATA_SHEET = "DATA";
const USERS_SHEET = "USERS";

// Column indices for language sheets (EN/ES/ZH): 1-based
const COL_ID = 1;
const COL_OWNER = 2;
const COL_DUE_DATE = 3;
const COL_PRIORITY = 4;
const COL_STATUS = 5;
const COL_PROJECT = 6;
const COL_TASK = 7;
const COL_COMMENTS = 8;
const COL_LAST_UPDATED = 9;
const COL_UPDATED_BY = 10;
const LANG_SHEET_COLS = 10;

// Column indices for DATA sheet: 1-based
const DATA_COL_ID = 1;
const DATA_COL_OWNER = 2;
const DATA_COL_DUE_DATE = 3;
const DATA_COL_PRIORITY_CODE = 4;
const DATA_COL_STATUS_CODE = 5;
const DATA_COL_PROJECT = 6;
const DATA_COL_TASK_EN = 7;
const DATA_COL_TASK_ES = 8;
const DATA_COL_TASK_ZH = 9;
const DATA_COL_COMMENT_EN = 10;
const DATA_COL_COMMENT_ES = 11;
const DATA_COL_COMMENT_ZH = 12;
const DATA_COL_LAST_UPDATED = 13;
const DATA_COL_UPDATED_BY = 14;
const DATA_SHEET_COLS = 14;

// Column indices for USERS sheet
const USERS_COL_NAME = 1;
const USERS_COL_LANGUAGE = 2;
const USERS_COL_EMAIL = 3;
const USERS_COL_SLACK_ID = 4;
const USERS_SHEET_COLS = 4;

// UI constants
const TOAST_CACHE_WARMED = "Cache warmed for faster performance";
const TOAST_INIT_COMPLETE = "Initialization Complete";
const TOAST_SYNC_QUEUED = "⚠️ Your edit is queued. Another user is syncing data. Please wait a moment and verify your change saved.";
const TOAST_SYNC_QUEUED_TITLE = "Sync in Progress";
const TOAST_SYNC_ERROR = "❌ Sync error: ";
const TOAST_SYNC_ERROR_TITLE = "Error";
const TOAST_ARCHIVE_COMPLETE = "Auto-archive trigger set up (runs daily at 2 AM)";
const LOCK_TIMEOUT = 30000;

// Status codes
const STATUS_NOT_STARTED = "NOT_STARTED";
const STATUS_IN_PROGRESS = "IN_PROGRESS";
const STATUS_BLOCKED = "BLOCKED";
const STATUS_DONE = "DONE";
const STATUS_ARCHIVED = "ARCHIVED";

// Priority codes
const PRIORITY_LOW = "LOW";
const PRIORITY_MEDIUM = "MEDIUM";
const PRIORITY_HIGH = "HIGH";

/**
 * Handles spreadsheet open event and creates the Action Tracker menu.
 * @returns {void}
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Action Tracker")
    .addItem("Initialize / Repair", "initializeActionTracker")
    .addSeparator()
    .addItem("New Task…", "showNewTaskSidebar")
    .addItem("Archive Old Tasks Now", "autoArchiveTasks")  // NEW
    .addItem("Setup Auto-Archive (Daily)", "setupAutoArchiveTrigger")  // NEW
    .addSeparator()
    .addItem("Delete Task…", "deleteTaskPrompt")  // For Feature 3
    .addItem("Show Dashboard", "showDashboard")  // For Feature 4
    .addToUi();
}

const CONFIG = {
  EN: {
    lang: "en",
    priorityToCode: { "Low": PRIORITY_LOW, "Medium": PRIORITY_MEDIUM, "High": PRIORITY_HIGH },
    codeToPriority: { [PRIORITY_LOW]: "Low", [PRIORITY_MEDIUM]: "Medium", [PRIORITY_HIGH]: "High" },
    statusToCode: {
      "Not started": STATUS_NOT_STARTED,
      "In progress": STATUS_IN_PROGRESS,
      "Blocked": STATUS_BLOCKED,
      "Done": STATUS_DONE,
      "Archived": STATUS_ARCHIVED
    },
    codeToStatus: {
      [STATUS_NOT_STARTED]: "Not started",
      [STATUS_IN_PROGRESS]: "In progress",
      [STATUS_BLOCKED]: "Blocked",
      [STATUS_DONE]: "Done",
      [STATUS_ARCHIVED]: "Archived"
    },
    headers: ["Action ID","Owner (name)","Due date","Priority","Status","Project","Task (English)","Comments (English)","Last updated","Updated by"]
  },
  ES: {
    lang: "es",
    priorityToCode: { "Baja": PRIORITY_LOW, "Media": PRIORITY_MEDIUM, "Alta": PRIORITY_HIGH },
    codeToPriority: { [PRIORITY_LOW]: "Baja", [PRIORITY_MEDIUM]: "Media", [PRIORITY_HIGH]: "Alta" },
    statusToCode: {
      "No iniciado": STATUS_NOT_STARTED,
      "En progreso": STATUS_IN_PROGRESS,
      "Bloqueado": STATUS_BLOCKED,
      "Hecho": STATUS_DONE,
      "Archivado": STATUS_ARCHIVED
    },
    codeToStatus: {
      [STATUS_NOT_STARTED]: "No iniciado",
      [STATUS_IN_PROGRESS]: "En progreso",
      [STATUS_BLOCKED]: "Bloqueado",
      [STATUS_DONE]: "Hecho",
      [STATUS_ARCHIVED]: "Archivado"
    },
    headers: ["Action ID","Owner (name)","Due date","Priority","Status","Project","Task (Español)","Comments (Español)","Last updated","Updated by"]
  },
  ZH: {
    lang: "zh-CN",
    priorityToCode: { "低": PRIORITY_LOW, "中": PRIORITY_MEDIUM, "高": PRIORITY_HIGH },
    codeToPriority: { [PRIORITY_LOW]: "低", [PRIORITY_MEDIUM]: "中", [PRIORITY_HIGH]: "高" },
    statusToCode: {
      "未开始": STATUS_NOT_STARTED,
      "进行中": STATUS_IN_PROGRESS,
      "受阻": STATUS_BLOCKED,
      "完成": STATUS_DONE,
      "已归档": STATUS_ARCHIVED
    },
    codeToStatus: {
      [STATUS_NOT_STARTED]: "未开始",
      [STATUS_IN_PROGRESS]: "进行中",
      [STATUS_BLOCKED]: "受阻",
      [STATUS_DONE]: "完成",
      [STATUS_ARCHIVED]: "已归档"
    },
    headers: ["Action ID","Owner (name)","Due date","Priority","Status","Project","Task (中文)","Comments (中文)","Last updated","Updated by"]
  }
};




/**
 * Creates/repairs sheets + formatting + validations.
 */
function initializeActionTracker() {
  const ss = SpreadsheetApp.getActive();

  // Ensure EN/ES/ZH exist
  Object.keys(CONFIG).forEach(name => ensureSheet_(ss, name, CONFIG[name].headers));

  // Ensure USERS exists
  ensureUsersSheet_(ss);

  // Ensure DATA exists
  ensureSheet_(ss, DATA_SHEET, [
    "Action ID","Owner","Due date","Priority_Code","Status_Code",
    "Project",
    "Task_EN","Task_ES","Task_ZH",
    "Comment_EN","Comment_ES","Comment_ZH",
    "Last updated","Updated by"
  ]);

  // Hide DATA
  ss.getSheetByName(DATA_SHEET).hideSheet();

  // Format + validations for language sheets
  Object.keys(CONFIG).forEach(name => {
    const sh = ss.getSheetByName(name);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, LANG_SHEET_COLS).setFontWeight("bold");
    if (!sh.getFilter()) sh.getRange(1, 1, 1, LANG_SHEET_COLS).createFilter();
    sh.autoResizeColumns(1, LANG_SHEET_COLS);
    sh.setColumnWidths(COL_TASK, 2, 380);
    sh.setColumnWidths(COL_LAST_UPDATED, 2, 140);
    applyValidations_(sh, name);
  });

  // USERS formatting + validations
  formatUsersSheet_(ss.getSheetByName(USERS_SHEET));

  // DATA formatting
  const data = ss.getSheetByName(DATA_SHEET);
  data.setFrozenRows(1);
  data.getRange(1, 1, 1, DATA_SHEET_COLS).setFontWeight("bold");

  // Warm up all caches (IDs, users, projects) for maximum performance
  warmAllCaches_(ss);
  SpreadsheetApp.getActiveSpreadsheet().toast(TOAST_CACHE_WARMED, TOAST_INIT_COMPLETE, 5);
}

/**
 * Handles spreadsheet edits with bidirectional sync.
 * When a user edits columns B-G (Owner, Due date, Priority, Status, Task, Comments) in any language sheet,
 * this function updates the DATA sheet and syncs the changes to all other language sheets with automatic translation.
 * @param {Object} e - The onEdit event object containing range, range values, and source spreadsheet
 * @returns {void}
 */
function onEdit(e) {
  if (!e || !e.range) return;

  const ss = e.source;
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();

  if (!CONFIG[sheetName]) return;        // only EN/ES/ZH
  if (sheetName === DATA_SHEET) return;  // ignore DATA

  const lock = LockService.getDocumentLock();
 try {
  // Wait up to 30 seconds for lock - most edits will get it in <1 second
  if (!lock.tryLock(LOCK_TIMEOUT)) {
    // If still can't get lock after 30s, notify user
    SpreadsheetApp.getActiveSpreadsheet().toast(
      TOAST_SYNC_QUEUED,
      TOAST_SYNC_QUEUED_TITLE,
      10
    );
    return;
  }
 } catch (err) {
  SpreadsheetApp.getActiveSpreadsheet().toast(
    TOAST_SYNC_ERROR + err.message + ". Your change may not have synced to all language tabs.",
    TOAST_SYNC_ERROR_TITLE,
    15
  );
  return;
}

const props = PropertiesService.getDocumentProperties();
if (props.getProperty("SYNCING") === "1") { 
  lock.releaseLock(); 
  return; 
}
  try {
    props.setProperty("SYNCING", "1");

    const startRow = e.range.getRow();
    const startCol = e.range.getColumn();
    const numRows = e.range.getNumRows();
    const numCols = e.range.getNumColumns();

    for (let rOff = 0; rOff < numRows; rOff++) {
      const row = startRow + rOff;
      if (row === 1) continue;

      // React only if edit touches B..H (Owner..Comments)
      let touchesEditable = false;
      for (let cOff = 0; cOff < numCols; cOff++) {
        const col = startCol + cOff;
        if (col >= COL_OWNER && col <= COL_COMMENTS) { touchesEditable = true; break; }
      }
      if (!touchesEditable) continue;

      handleRowEdit(ss, sheet, sheetName, row);
    }
  } catch (syncError) {
  // NEW: Catch any errors during sync and notify user
  SpreadsheetApp.getActiveSpreadsheet().toast(
    "❌ Sync failed: " + syncError.message + ". Check the DATA sheet or contact admin.",
    "Sync Error",
    15
  );
  Logger.log("Sync error in row " + row + ": " + syncError);
} finally {
  props.deleteProperty("SYNCING");
  lock.releaseLock();
}
}
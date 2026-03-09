/**
 * Auto-archive tasks marked "Done" for more than 90 days
 * Set up a daily trigger: setupAutoArchiveTrigger()
 */
function autoArchiveTasks() {
  const ss = SpreadsheetApp.getActive();
  const dataSheet = ss.getSheetByName(DATA_SHEET);
  if (!dataSheet) return;
  
  const now = new Date();
  const cutoffDate = new Date(now.getTime() - (90 * 24 * 60 * 60 * 1000)); // 90 days ago
  
  const values = dataSheet.getDataRange().getValues();
  let archivedCount = 0;
  
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const id = row[DATA_COL_ID - 1];
    const statusCode = String(row[DATA_COL_STATUS_CODE - 1] || "").trim();
    const lastUpdated = row[DATA_COL_LAST_UPDATED - 1];
    
    // Only archive tasks marked DONE
    if (statusCode !== STATUS_DONE) continue;
    
    // Check if updated more than 90 days ago
    if (!lastUpdated || !(lastUpdated instanceof Date)) continue;
    if (lastUpdated > cutoffDate) continue;
    
    // Archive it
    dataSheet.getRange(r + 1, DATA_COL_STATUS_CODE).setValue(STATUS_ARCHIVED);
    archivedCount++;
    
    // Clear cache for this ID
    const cache = CacheService.getScriptCache();
    cache.remove(`row_DATA_${id}`);
  }
  
  // Sync archived tasks to language sheets
  if (archivedCount > 0) {
    for (let r = 1; r < values.length; r++) {
      const statusCode = dataSheet.getRange(r + 1, DATA_COL_STATUS_CODE).getValue();
      if (statusCode === STATUS_ARCHIVED) {
        syncFromDataRow(ss, r + 1);
      }
    }
    Logger.log(`Auto-archived ${archivedCount} tasks`);
    SpreadsheetApp.getActiveSpreadsheet().toast(
      `${archivedCount} tasks automatically archived (Done for 90+ days)`,
      "Auto-Archive Complete",
      10
    );
  }
}

/**
 * Set up daily trigger for auto-archiving (run this once)
 */
function setupAutoArchiveTrigger() {
  // Delete existing trigger if any
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "autoArchiveTasks") {
      ScriptApp.deleteTrigger(t);
    }
  });
  
  // Create new daily trigger at 2 AM
  ScriptApp.newTrigger("autoArchiveTasks")
    .timeBased()
    .everyDays(1)
    .atHour(2)
    .create();
  
  SpreadsheetApp.getUi().alert(TOAST_ARCHIVE_COMPLETE);
}
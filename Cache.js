/**
 * Finds a row by Action ID using text search, or appends a new row if not found.
 * @param {Sheet} sheet - The sheet to search
 * @param {string} id - Action ID to find
 * @returns {number} Row number containing the ID
 */
function findOrAppendById(sheet, id) {
  const lastRow = Math.max(sheet.getLastRow(), 1);
  if (lastRow === 1) {
    sheet.getRange(2, 1).setValue(id);
    return 2;
  }

  const finder = sheet.getRange(2, 1, lastRow - 1, 1)
    .createTextFinder(id)
    .matchEntireCell(true)
    .findNext();

  if (finder) return finder.getRow();

  const newRow = lastRow + 1;
  sheet.getRange(newRow, 1).setValue(id);
  return newRow;
}
/**
 * Finds a row by Action ID using cached lookup for performance.
 * Falls back to expensive search if cache miss, then caches result for 6 hours.
 * @param {Sheet} sheet - The sheet to search
 * @param {string} id - Action ID to find
 * @returns {number} Row number containing the ID
 */
function findOrAppendByIdCached_(sheet, id) {
  const cache = CacheService.getScriptCache();
  const sheetName = sheet.getName();
  const cacheKey = `row_${sheetName}_${id}`;
  
  // Try cache first (valid for 6 hours)
  const cached = cache.get(cacheKey);
  if (cached) {
    const rowNum = parseInt(cached);
    // Verify cache is still valid
    const cellValue = sheet.getRange(rowNum, 1).getValue();
    if (cellValue === id) {
      return rowNum;
    }
  }
  
  // Cache miss - do expensive lookup
  const rowNum = findOrAppendById(sheet, id);
  
  // Store in cache for 6 hours
  cache.put(cacheKey, String(rowNum), 21600);
  
  return rowNum;
}

/**
 * Gets cached user list from USERS sheet.
 * Returns array of {name, lang, email, slackId}.
 * Caches for 12 hours for better performance.
 * @param {Spreadsheet} ss - The active spreadsheet
 * @returns {Array} Array of user objects
 */
function getUsersCached_(ss) {
  const cache = CacheService.getScriptCache();
  const cacheKey = "users_list";
  
  // Try cache first
  const cached = cache.get(cacheKey);
  if (cached) {
    return JSON.parse(cached);
  }
  
  // Cache miss - fetch from sheet
  const usersSheet = ss.getSheetByName(USERS_SHEET);
  const users = [];
  if (usersSheet && usersSheet.getLastRow() >= 2) {
    const rows = usersSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      users.push({
        name: String(row[USERS_COL_NAME - 1] || "").trim(),
        lang: String(row[USERS_COL_LANGUAGE - 1] || "EN").trim().toUpperCase(),
        email: String(row[USERS_COL_EMAIL - 1] || "").trim(),
        slackId: String(row[USERS_COL_SLACK_ID - 1] || "").trim()
      });
    }
  }
  
  // Store in cache for 12 hours
  cache.put(cacheKey, JSON.stringify(users), 43200);
  return users;
}

/**
 * Gets cached project list from Projects sheet.
 * Caches for 12 hours for better performance.
 * @param {Spreadsheet} ss - The active spreadsheet
 * @returns {Array} Array of project names
 */
function getProjectsCached_(ss) {
  const cache = CacheService.getScriptCache();
  const cacheKey = "projects_list";
  
  // Try cache first
  const cached = cache.get(cacheKey);
  if (cached) {
    return JSON.parse(cached);
  }
  
  // Cache miss - fetch from sheet
  const projectsSheet = ss.getSheetByName("Projects");
  const projects = [];
  if (projectsSheet && projectsSheet.getLastRow() >= 2) {
    const rows = projectsSheet.getRange(2, 1, projectsSheet.getLastRow() - 1, 1).getValues();
    rows.forEach(row => {
      const proj = String(row[0] || "").trim();
      if (proj) projects.push(proj);
    });
  }
  
  // Store in cache for 12 hours
  cache.put(cacheKey, JSON.stringify(projects), 43200);
  return projects;
}

/**
 * Invalidates (clears) all user and project caches.
 * Call this after modifying USERS or Projects sheets.
 * @returns {void}
 */
function invalidateUserAndProjectCaches_() {
  const cache = CacheService.getScriptCache();
  cache.remove("users_list");
  cache.remove("projects_list");
  Logger.log("Cleared user and project caches");
}
/**
 * Clear all caches (IDs, users, projects) - call this after bulk operations
 */
function clearAllCaches_() {
  const cache = CacheService.getScriptCache();
  cache.removeAll(['row_', 'users_list', 'projects_list']);
  Logger.log("All caches cleared");
}

/**
 * Warm up all caches during initialization for maximum performance.
 * Includes ID lookups, user list, and project list.
 */
function warmAllCaches_(ss) {
  const cache = CacheService.getScriptCache();
  const startTime = Date.now();
  
  // Warm ID caches for all sheets
  Object.keys(CONFIG).forEach(name => {
    warmIdCache_(ss.getSheetByName(name));
  });
  warmIdCache_(ss.getSheetByName(DATA_SHEET));
  
  // Pre-fetch and cache user list
  const users = getUsersCached_(ss);
  Logger.log(`Cached ${users.length} users`);
  
  // Pre-fetch and cache project list
  const projects = getProjectsCached_(ss);
  Logger.log(`Cached ${projects.length} projects`);
  
  const elapsed = Date.now() - startTime;
  Logger.log(`Cache warming completed in ${elapsed}ms`);
}

/**
 * Clear ID cache only - call this when adding/removing tasks
 */
function clearIdCache_() {
  CacheService.getScriptCache().removeAll(['row_']);
  Logger.log("ID lookup cache cleared");
}

/**
 * Warm up cache - call this during initialization for frequently accessed tasks
 */
function warmIdCache_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  
  const cache = CacheService.getScriptCache();
  const sheetName = sheet.getName();
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  
  const cacheEntries = {};
  ids.forEach((row, idx) => {
    const id = String(row[0] || "").trim();
    if (id) {
      cacheEntries[`row_${sheetName}_${id}`] = String(idx + 2);
    }
  });
  
  cache.putAll(cacheEntries, 21600); // 6 hours
  Logger.log(`Warmed cache for ${Object.keys(cacheEntries).length} IDs in ${sheetName}`);
}
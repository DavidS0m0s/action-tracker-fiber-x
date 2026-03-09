/**
 * Show dashboard in sidebar
 */
function showDashboard() {
  const html = HtmlService.createHtmlOutputFromFile("Dashboard")
    .setTitle("Dashboard")
    .setWidth(800);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Get dashboard data
 */
function getDashboardData() {
  const ss = SpreadsheetApp.getActive();
  const dataSheet = ss.getSheetByName(DATA_SHEET);
  const usersSheet = ss.getSheetByName(USERS_SHEET);
  
  if (!dataSheet || !usersSheet) {
    throw new Error("Missing DATA or USERS sheet");
  }
  
  const now = new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const weekFromNow = new Date(today.getTime() + (7 * 24 * 60 * 60 * 1000));
  
  // Build user language map from cached data
  const userLangMap = new Map();
  const cachedUsers = getUsersCached_(ss);
  cachedUsers.forEach(u => {
    if (u.name) {
      userLangMap.set(u.name, u.lang);
    }
  });
  
  // Read all tasks
  const values = dataSheet.getDataRange().getValues();
  const stats = {
    total: 0,
    overdue: 0,
    dueSoon: 0,
    inProgress: 0
  };
  
  const overdueTasks = [];
  const byOwner = {};
  const byLanguage = { EN: { total: 0, overdue: 0, dueSoon: 0 }, 
                       ES: { total: 0, overdue: 0, dueSoon: 0 }, 
                       ZH: { total: 0, overdue: 0, dueSoon: 0 } };
  
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const id = row[DATA_COL_ID - 1];
    const owner = String(row[DATA_COL_OWNER - 1] || "").trim();
    const due = row[DATA_COL_DUE_DATE - 1];
    const priorityCode = row[DATA_COL_PRIORITY_CODE - 1];
    const statusCode = String(row[DATA_COL_STATUS_CODE - 1] || "").trim();
    const taskEN = String(row[DATA_COL_TASK_EN - 1] || "").trim();
    
    // Skip archived and done tasks
    if (statusCode === STATUS_ARCHIVED || statusCode === STATUS_DONE) continue;
    if (!id || !owner) continue;
    
    stats.total++;
    
    const userLang = userLangMap.get(owner) || "EN";
    byLanguage[userLang].total++;
    
    // Initialize owner stats
    if (!byOwner[owner]) {
      byOwner[owner] = { total: 0, overdue: 0, inProgress: 0, blocked: 0 };
    }
    byOwner[owner].total++;
    
    if (statusCode === STATUS_IN_PROGRESS) {
      stats.inProgress++;
      byOwner[owner].inProgress++;
    }
    
    if (statusCode === STATUS_BLOCKED) {
      byOwner[owner].blocked++;
    }
    
    // Check if overdue
    if (due && due instanceof Date) {
      const dueDate = new Date(due.getFullYear(), due.getMonth(), due.getDate());
      
      if (dueDate < today) {
        stats.overdue++;
        byOwner[owner].overdue++;
        byLanguage[userLang].overdue++;
        
        const daysLate = Math.floor((today - dueDate) / (24 * 60 * 60 * 1000));
        overdueTasks.push({
          id: id,
          owner: owner,
          task: taskEN.substring(0, 80) + (taskEN.length > 80 ? "..." : ""),
          due: Utilities.formatDate(due, Session.getScriptTimeZone(), "MMM dd, yyyy"),
          daysLate: daysLate,
          priority: CONFIG.EN.codeToPriority[priorityCode] || "Medium"
        });
      } else if (dueDate <= weekFromNow) {
        stats.dueSoon++;
        byLanguage[userLang].dueSoon++;
      }
    }
  }
  
  // Sort overdue by days late (worst first)
  overdueTasks.sort((a, b) => b.daysLate - a.daysLate);
  
  return {
    stats: stats,
    overdue: overdueTasks,
    byOwner: byOwner,
    byLanguage: byLanguage
  };
}
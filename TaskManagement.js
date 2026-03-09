/**
 * Creates a new task in the DATA sheet and syncs it to all language sheets.
 * Automatically translates task description and comments to all three languages.
 * @param {Spreadsheet} ss - The active spreadsheet
 * @param {string} sheetName - Language sheet name ("EN", "ES", or "ZH")
 * @param {Object} input - Task input object with properties: owner, due (YYYY-MM-DD), priority, status, project, task, comments
 * @returns {void}
 */
function createTask(ss, sheetName, input) {
  const cfg = CONFIG[sheetName];
  const dataSheet = ss.getSheetByName(DATA_SHEET);

  const id = "AT-" + Utilities.getUuid();

  // Parse YYYY-MM-DD
  let dueDate = "";
  try {
    const parts = (input.due || "").trim().split("-");
    dueDate = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]), 12, 0, 0);
    if (isNaN(dueDate.getTime())) dueDate = "";
  } catch (e) {
    dueDate = "";
  }

  const priorityCode = cfg.priorityToCode[(input.priority || "").trim()] || PRIORITY_MEDIUM;
  const statusCode = cfg.statusToCode[(input.status || "").trim()] || STATUS_NOT_STARTED;

  const taskTri = translateTri((input.task || ""), cfg.lang);
  const comTri = translateTri((input.comments || ""), cfg.lang);

  const now = new Date();
  const who = Session.getEffectiveUser().getEmail() || "";

  const newRow = dataSheet.getLastRow() + 1;
  dataSheet.getRange(newRow, 1, 1, DATA_SHEET_COLS).setValues([[
    id,
    (input.owner || "").trim(),
    dueDate,
    priorityCode,
    statusCode,
    (input.project || "").trim(),
    taskTri.en, taskTri.es, taskTri.zh,
    comTri.en, comTri.es, comTri.zh,
    now,
    who
  ]]);

  syncFromDataRow(ss, newRow);

  // Clear cache for new ID to prevent stale data
  const cache = CacheService.getScriptCache();
  cache.remove(`row_DATA_${id}`);
  Object.keys(CONFIG).forEach(name => {
    cache.remove(`row_${name}_${id}`);
  });
}
/**
 * Prompts user to select and delete a task by Action ID.
 * Removes the task from DATA sheet and all language sheets, and clears associated cache.
 * @returns {void}
 */
function deleteTaskPrompt() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActive();
  
  const response = ui.prompt(
    "Delete Task",
    "Enter the Action ID to delete (e.g., AT-xxx...):",
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response.getSelectedButton() !== ui.Button.OK) return;
  
  const id = response.getResponseText().trim();
  if (!id) {
    ui.alert("No ID provided.");
    return;
  }
  
  // Find task in DATA sheet
  const dataSheet = ss.getSheetByName(DATA_SHEET);
  const lastRow = dataSheet.getLastRow();
  if (lastRow < 2) {
    ui.alert("No tasks found.");
    return;
  }
  
  const ids = dataSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let foundRow = -1;
  
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === id) {
      foundRow = i + 2; // +2 because array is 0-indexed and row 1 is header
      break;
    }
  }
  
  if (foundRow === -1) {
    ui.alert(`Task "${id}" not found.`);
    return;
  }
  
  // Get task details for confirmation
  const taskData = dataSheet.getRange(foundRow, 1, 1, 6).getValues()[0];
  const taskText = taskData[5] || "No description"; // Task_EN
  
  const confirm = ui.alert(
    "Confirm Deletion",
    `Delete task "${id}"?\n\nTask: ${taskText}\n\nThis cannot be undone.`,
    ui.ButtonSet.YES_NO
  );
  
  if (confirm !== ui.Button.YES) return;
  
  // Delete from DATA sheet
  dataSheet.deleteRow(foundRow);
  
  // Delete from all language sheets
  Object.keys(CONFIG).forEach(name => {
    const sheet = ss.getSheetByName(name);
    const sheetLastRow = sheet.getLastRow();
    if (sheetLastRow < 2) return;
    
    const sheetIds = sheet.getRange(2, 1, sheetLastRow - 1, 1).getValues();
    for (let i = 0; i < sheetIds.length; i++) {
      if (String(sheetIds[i][0]).trim() === id) {
        sheet.deleteRow(i + 2);
        break;
      }
    }
  });
  
  // Clear cache
  const cache = CacheService.getScriptCache();
  cache.remove(`row_DATA_${id}`);
  Object.keys(CONFIG).forEach(name => {
    cache.remove(`row_${name}_${id}`);
  });
  
  ui.alert(`✓ Task "${id}" deleted successfully.`);
  Logger.log(`Task deleted: ${id}`);
}
/**
 * Opens the New Task sidebar dialog for users to create a new task.
 * @returns {void}
 */
function showNewTaskSidebar() {
  const html = HtmlService.createHtmlOutputFromFile("NewTaskSidebar")
    .setTitle("New Task");
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Retrieves data for the New Task form sidebar (user list, languages, priorities, statuses, and projects).
 * Uses aggressive caching for better performance.
 * @returns {Object} Object containing users array, languages array, priorities array, statuses array, and projects array
 */
function getNewTaskFormData() {
  const ss = SpreadsheetApp.getActive();
  
  // Use cached user and project retrieval
  const users = getUsersCached_(ss).map(u => ({ name: u.name, language: u.lang }));
  const projects = getProjectsCached_(ss);

  return {
    users,
    languages: ["EN","ES","ZH"],
    priorities: ["Low", "Medium", "High"],
    statuses: ["Not started", "In progress", "Blocked", "Done"],
    projects
  };
}

/**
 * Submits a new task from the sidebar form.
 * Validates input and creates the task via createTask().
 * @param {Object} payload - Form submission payload with owner, due, priority, status, project, task, comments, langTab
 * @returns {Object} Object with {ok: true} on success, throws error on validation failure
 */
function submitNewTaskFromSidebar(payload) {
  const ss = SpreadsheetApp.getActive();

  const owner = (payload.owner || "").trim();
  const due = (payload.due || "").trim();
  const priority = (payload.priority || "").trim();
  const status = (payload.status || "").trim();
  const project = (payload.project || "").trim();
  const task = (payload.task || "").trim();
  const comments = (payload.comments || "").trim();
  const sheetName = (payload.langTab || "EN").toString().trim().toUpperCase();

  if (!owner) throw new Error("Owner is required.");
  if (!task) throw new Error("Task is required.");
  if (!due) throw new Error("Due date is required.");
  if (!CONFIG[sheetName]) throw new Error("Invalid input language.");

  createTask(ss, sheetName, { owner, due, priority, status, project, task, comments });
  return { ok: true };
}
/**
 * Opens a series of prompts to create a new task (legacy UI method).
 * Validates owner against USERS sheet before creating task.
 * @returns {void}
 */
function newTaskPrompt() {
  const ss = SpreadsheetApp.getActive();
  const ui = SpreadsheetApp.getUi();

  // Must have USERS sheet
  const usersSheet = ss.getSheetByName(USERS_SHEET);
  if (!usersSheet) {
    ui.alert("USERS sheet not found. Run Action Tracker → Initialize / Repair first.");
    return;
  }

  const owner = ui.prompt("New Task", "Owner name (must match USERS tab):", ui.ButtonSet.OK_CANCEL);
  if (owner.getSelectedButton() !== ui.Button.OK) return;

  const ownerName = owner.getResponseText().trim();
  if (!ownerName) return;

  if (!ownerExists_(ss, ownerName)) {
    ui.alert("Owner not found in USERS tab. Please add them first, then try again.");
    return;
  }

  const task = ui.prompt("New Task", "Task description (English):", ui.ButtonSet.OK_CANCEL);
  if (task.getSelectedButton() !== ui.Button.OK) return;

  const due = ui.prompt("New Task", "Due date (YYYY-MM-DD):", ui.ButtonSet.OK_CANCEL);
  if (due.getSelectedButton() !== ui.Button.OK) return;

  const priority = ui.prompt("New Task", "Priority (Low / Medium / High):", ui.ButtonSet.OK_CANCEL);
  if (priority.getSelectedButton() !== ui.Button.OK) return;

  const status = ui.prompt("New Task", "Status (Not started / In progress / Blocked / Done):", ui.ButtonSet.OK_CANCEL);
  if (status.getSelectedButton() !== ui.Button.OK) return;

  const project = ui.prompt("New Task", "Project (optional):", ui.ButtonSet.OK_CANCEL);
  if (project.getSelectedButton() !== ui.Button.OK) return;

  const comments = ui.prompt("New Task", "Comments (optional, English):", ui.ButtonSet.OK_CANCEL);
  if (comments.getSelectedButton() !== ui.Button.OK) return;

  // Always create in English
  let sheetName = "EN";

  createTask(ss, sheetName, {
    owner: ownerName,
    task: task.getResponseText(),
    due: due.getResponseText(),
    priority: priority.getResponseText(),
    status: status.getResponseText(),
    project: project.getResponseText(),
    comments: comments.getResponseText()
  });
}

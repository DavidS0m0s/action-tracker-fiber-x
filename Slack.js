/**
 * Validates status code format
 */
function isValidStatusCode_(code) {
  const valid = [STATUS_NOT_STARTED, STATUS_IN_PROGRESS, STATUS_BLOCKED, STATUS_DONE];
  return valid.includes(String(code).trim().toUpperCase());
}

/**
 * Normalizes status code (handles mixed case or display names)
 */
function normalizeStatusCode_(code) {
  const cleaned = String(code || "").trim().toUpperCase();
  
  // Map display names to codes (in case someone edited DATA sheet manually)
  const displayToCode = {
    "NOT STARTED": STATUS_NOT_STARTED,
    "IN PROGRESS": STATUS_IN_PROGRESS,
    "BLOCKED": STATUS_BLOCKED,
    "DONE": STATUS_DONE,
    "NO INICIADO": STATUS_NOT_STARTED,
    "EN PROGRESO": STATUS_IN_PROGRESS,
    "BLOQUEADO": STATUS_BLOCKED,
    "HECHO": STATUS_DONE,
    "未开始": STATUS_NOT_STARTED,
    "进行中": STATUS_IN_PROGRESS,
    "受阻": STATUS_BLOCKED,
    "完成": STATUS_DONE
  };
  
  // Return mapped code or original if already valid
  return displayToCode[cleaned] || cleaned;
}
/**
 * Sets up daily triggers to send Slack reminders for tasks due today.
 * Creates two triggers: one for Bogota timezone (EN/ES) at 8:00, one for Shanghai (ZH) at 19:00 Bogota time.
 * Deletes existing triggers to avoid duplicates.
 * @returns {void}
 */
function setupSlackReminderTriggers() {
  // Delete existing triggers for these functions (avoid duplicates)
  ScriptApp.getProjectTriggers().forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === "sendRemindersBogota" || fn === "sendRemindersShanghai") {
      ScriptApp.deleteTrigger(t);
    }
  });

  // 8:00 Bogota (EN + ES)
  ScriptApp.newTrigger("sendRemindersBogota")
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .create();

  // 19:00 Bogota = 08:00 Shanghai next day (ZH)
  ScriptApp.newTrigger("sendRemindersShanghai")
    .timeBased()
    .everyDays(1)
    .atHour(19)
    .create();
}
/**
 * Sends Slack reminders for tasks due today in Bogota timezone (EN + ES users).
 * Triggered daily at 8:00 AM America/Bogota.
 * @returns {void}
 */
function sendRemindersBogota() {
  sendDueTodayReminders_({
    tz: "America/Bogota",
    targetLanguages: new Set(["EN", "ES"]),
    label: "CO"
  });
}

/**
 * Sends Slack reminders for tasks due today in Shanghai timezone (ZH users).
 * Triggered daily at 7:00 PM America/Bogota (which is 8:00 AM next day in Shanghai).
 * @returns {void}
 */
function sendRemindersShanghai() {
  sendDueTodayReminders_({
    tz: "Asia/Shanghai",
    targetLanguages: new Set(["ZH"]),
    label: "CN"
  });
}
/**
 * Core function to send Slack reminders for tasks due today in a specific timezone.
 * Queries DATA sheet, filters by due date and target languages, and sends DM reminders via Slack API.
 * Tracks which reminders were sent to avoid duplicates in the same day.
 * @param {Object} opts - Options object with tz (timezone string), targetLanguages (Set of "EN"/"ES"/"ZH"), label ("CO" or "CN")
 * @returns {void}
 */
function sendDueTodayReminders_(opts) {
  const ss = SpreadsheetApp.getActive();
  const dataSh = ss.getSheetByName(DATA_SHEET);
  if (!dataSh) {
    Logger.log("ERROR: Missing DATA sheet");
    return;
  }

  const token = PropertiesService.getScriptProperties().getProperty("SLACK_BOT_TOKEN");
  if (!token) {
    Logger.log("ERROR: Missing Script Property SLACK_BOT_TOKEN");
    return; // Don't throw - this would stop the trigger
  }

  // Build user lookup from cached data: Name -> { lang, slackId }
  const cachedUsers = getUsersCached_(ss);
  const userMap = new Map();
  cachedUsers.forEach(u => {
    if (u.name && u.slackId) {
      userMap.set(u.name.toLowerCase(), {
        lang: u.lang,
        slackId: u.slackId
      });
    }
  });

  // Determine "today" in the target timezone
  const todayStr = Utilities.formatDate(new Date(), opts.tz, "yyyy-MM-dd");

  // Read DATA rows
  const values = dataSh.getDataRange().getValues(); // row1 header
  let successCount = 0;
  let skipCount = 0;
  let errorCount = 0;
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const actionId = row[DATA_COL_ID - 1];
    const ownerName = String(row[DATA_COL_OWNER - 1] || "").trim();
    const due = row[DATA_COL_DUE_DATE - 1]; // Date object or blank
    const rawStatusCode = String(row[DATA_COL_STATUS_CODE - 1] || "").trim();
    const taskEN = String(row[DATA_COL_TASK_EN - 1] || "").trim();
    const taskES = String(row[DATA_COL_TASK_ES - 1] || "").trim();
    const taskZH = String(row[DATA_COL_TASK_ZH - 1] || "").trim();

    if (!actionId || !ownerName || !due) {
      skipCount++;
      continue;
    }

    // NEW: Normalize and validate status code
    const statusCode = normalizeStatusCode_(rawStatusCode);
    if (!isValidStatusCode_(statusCode)) {
      Logger.log(`WARNING: Invalid status code "${rawStatusCode}" for task ${actionId}. Skipping.`);
      skipCount++;
      continue;
    }

    // Only remind for not-done tasks
    if (statusCode === STATUS_DONE) {
      skipCount++;
      continue;
    }

    // Compare due date in the target timezone
    let dueStr;
    try {
      dueStr = Utilities.formatDate(new Date(due), opts.tz, "yyyy-MM-dd");
    } catch (dateErr) {
      Logger.log(`WARNING: Invalid due date for task ${actionId}: ${due}`);
      skipCount++;
      continue;
    }
    
    if (dueStr !== todayStr) {
      skipCount++;
      continue;
    }

    const u = userMap.get(ownerName.toLowerCase());
    if (!u) {
      Logger.log(`WARNING: Owner "${ownerName}" not found in USERS sheet for task ${actionId}`);
      skipCount++;
      continue;
    }

    if (!opts.targetLanguages.has(u.lang)) {
      skipCount++;
      continue;
    }
    
    if (!u.slackId) {
      Logger.log(`WARNING: No Slack ID for user "${ownerName}" (task ${actionId})`);
      skipCount++;
      continue;
    }

    // Optional: prevent duplicates (per day + timezone label)
    if (alreadyRemindedToday_(dataSh, r + 1, todayStr, opts.label)) {
      skipCount++;
      continue;
    }

    const taskText =
      (u.lang === "ES") ? taskES :
      (u.lang === "ZH") ? taskZH :
      taskEN;

    const msg = buildReminderMessage_(u.lang, ownerName, actionId, taskText);

    try {
      const channelId = slackOpenIm_(token, u.slackId);
      slackPostMessage_(token, channelId, msg);
      markRemindedToday_(dataSh, r + 1, todayStr, opts.label);
      successCount++;
    } catch (slackErr) {
      Logger.log(`ERROR: Failed to send Slack reminder for task ${actionId} to ${ownerName}: ${slackErr.message}`);
      errorCount++;
    }
  }
  
  // NEW: Summary logging
  Logger.log(`Slack reminders (${opts.label}): ${successCount} sent, ${skipCount} skipped, ${errorCount} errors`);
}
/**
 * Builds a localized Slack reminder message.
 * @param {string} lang - Language code ("EN", "ES", or "ZH")
 * @param {string} ownerName - Task owner name
 * @param {string} actionId - Action ID (e.g., "AT-xxxxx")
 * @param {string} taskText - Task description in the appropriate language
 * @returns {string} Formatted reminder message
 */
function buildReminderMessage_(lang, ownerName, actionId, taskText) {
  if (lang === "ZH") {
    return `⏰ 任务到期提醒（今天）\n• 负责人: ${ownerName}\n• ID: ${actionId}\n• 任务: ${taskText}`;
  }
  if (lang === "ES") {
    return `⏰ Recordatorio de tarea (vence hoy)\n• Responsable: ${ownerName}\n• ID: ${actionId}\n• Tarea: ${taskText}`;
  }
  return `⏰ Task reminder (due today)\n• Owner: ${ownerName}\n• ID: ${actionId}\n• Task: ${taskText}`;
}

/**
 * Opens or retrieves a direct message conversation with a Slack user.
 * Uses Slack conversations.open API endpoint.
 * @param {string} token - Slack bot token
 * @param {string} userId - Slack user ID
 * @returns {string} Channel/conversation ID
 */
function slackOpenIm_(token, userId) {
  // conversations.open opens a DM (or returns existing) :contentReference[oaicite:3]{index=3}
  const url = "https://slack.com/api/conversations.open";
  const payload = { users: userId };

  const res = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: "Bearer " + token },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const obj = JSON.parse(res.getContentText());
  if (!obj.ok) throw new Error("conversations.open failed: " + (obj.error || res.getContentText()));
  return obj.channel.id;
}

/**
 * Posts a message to a Slack channel or DM conversation.
 * Uses Slack chat.postMessage API endpoint.
 * @param {string} token - Slack bot token
 * @param {string} channelId - Channel or conversation ID
 * @param {string} text - Message text to send
 * @returns {void}
 */
function slackPostMessage_(token, channelId, text) {
  // chat.postMessage :contentReference[oaicite:4]{index=4}
  const url = "https://slack.com/api/chat.postMessage";
  const payload = { channel: channelId, text };

  const res = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: "Bearer " + token },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const obj = JSON.parse(res.getContentText());
  if (!obj.ok) throw new Error("chat.postMessage failed: " + (obj.error || res.getContentText()));
}
/**
 * Gets or creates the "Reminded" column (column N) in the DATA sheet.
 * Used to track which tasks have already had reminders sent.
 * @param {Sheet} dataSh - The DATA sheet
 * @returns {number} Column number (14)
 */
function remindedCol_(dataSh) {
  // Put "Reminded" header in column N if missing
  const col = 14; // N = 14
  const header = dataSh.getRange(1, col).getValue();
  if (String(header || "").trim() !== "Reminded") dataSh.getRange(1, col).setValue("Reminded");
  return col;
}

/**
 * Checks if a task has already been reminded about today.
 * @param {Sheet} dataSh - The DATA sheet
 * @param {number} rowNum - Row number in DATA sheet
 * @param {string} todayStr - Today's date in YYYY-MM-DD format
 * @param {string} label - Timezone label ("CO" for Bogota, "CN" for Shanghai)
 * @returns {boolean} True if reminder was already sent today
 */
function alreadyRemindedToday_(dataSh, rowNum, todayStr, label) {
  const col = remindedCol_(dataSh);
  const v = String(dataSh.getRange(rowNum, col).getValue() || "");
  return v === `${todayStr}|${label}`;
}

/**
 * Marks a task as reminded in the DATA sheet to prevent duplicate reminders.
 * @param {Sheet} dataSh - The DATA sheet
 * @param {number} rowNum - Row number in DATA sheet
 * @param {string} todayStr - Today's date in YYYY-MM-DD format
 * @param {string} label - Timezone label ("CO" for Bogota, "CN" for Shanghai)
 * @returns {void}
 */
function markRemindedToday_(dataSh, rowNum, todayStr, label) {
  const col = remindedCol_(dataSh);
  dataSh.getRange(rowNum, col).setValue(`${todayStr}|${label}`);
}

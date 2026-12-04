// ==========================================
// CONFIGURATION
// ==========================================
// API keys are NOT stored in this file (the GitHub repo is public).
// Add them in the Apps Script editor: Project Settings (gear icon) > Script Properties
//   PRIMARY_API_KEY  = a Gemini key (AQ... / AIza...) OR a Claude key (sk-ant-...)
//   BACKUP_API_KEY   = optional second key for automatic failover
const SPREADSHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();
const PRIMARY_API_KEY = getSecret_('PRIMARY_API_KEY');
const BACKUP_API_KEY = getSecret_('BACKUP_API_KEY');

const EMAILS_SHEET_NAME = 'Emails Log';
const TASKS_SHEET_NAME = 'Extracted Tasks';
const LABEL_NAME = '✓';
const MAX_THREADS_PER_RUN = 10;
const SEARCH_PAGE_SIZE = 50;        // threads fetched per search page while looking for unprocessed ones
const MAX_THREADS_SCANNED = 200;    // safety cap on how far back each run looks
const MARKER_PREFIX = 'T_';         // Script Property key prefix: T_<threadId> = <lastMessageId>|<epochMs>
const MARKER_DAYS_TO_KEEP = 7;
const MY_EMAIL = Session.getActiveUser().getEmail();

// ==========================================
// MAIN FUNCTION
// ==========================================
function syncRecentEmailsToAppSheet() {
  // Prevent two overlapping trigger runs from processing the same emails twice
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    Logger.log("Previous run still in progress. Skipping this run.");
    return;
  }

  try {
    runSync_();
  } finally {
    lock.releaseLock();
  }
}

function runSync_() {
  const startTime = Date.now();
  let label = GmailApp.getUserLabelByName(LABEL_NAME);
  if (!label) {
    label = GmailApp.createLabel(LABEL_NAME);
  }

  const props = PropertiesService.getScriptProperties();
  const threads = findUnprocessedThreads_(props, label);

  if (threads.length === 0) {
    Logger.log("No new unprocessed emails found.");
    cleanupOldSheetLogs();
    return;
  }

  const emailsToAnalyze = [];
  const threadMap = {};
  const autoIgnoredRows = [];
  const autoIgnoredThreads = [];

  threads.forEach(thread => {
    const threadId = thread.getId();
    const messages = thread.getMessages();
    const lastMessage = messages[messages.length - 1];
    const sender = lastMessage.getFrom();
    const recipient = lastMessage.getTo();
    const subject = thread.getFirstMessageSubject() || "(No Subject)";
    const timestamp = lastMessage.getDate().toISOString();
    const direction = isFromMe_(sender) ? 'Outbound' : 'Inbound';

    // Only obvious machine senders are skipped without AI. Bulk mail (List-Unsubscribe)
    // still goes to the AI, because invoices, bookings and CRMs often carry that header too.
    const isNoReply = /no-?reply|mailer-daemon|donotreply|do-not-reply/i.test(sender);
    const isBulk = Boolean(lastMessage.getHeader("List-Unsubscribe"));

    const recentMessages = messages.slice(-2);
    let compactBody = '';
    recentMessages.forEach((msg, idx) => {
      compactBody += '[Msg ' + (idx + 1) + ' | From: ' + msg.getFrom() + ']: ' +
                     msg.getPlainBody().replace(/\s+/g, ' ').trim().substring(0, 1200) + '\n';
    });

    const info = {
      thread: thread,
      threadId: threadId,
      lastMessageId: lastMessage.getId(),
      direction: direction,
      sender: sender,
      recipient: recipient,
      subject: subject,
      body: compactBody,
      timestamp: timestamp
    };

    if (isNoReply && direction === 'Inbound') {
      autoIgnoredRows.push([
        threadId, direction, sender, recipient, subject,
        compactBody.substring(0, 2000), timestamp, false, "Auto-Skipped (No-Reply Sender)"
      ]);
      autoIgnoredThreads.push(info);
      return;
    }

    threadMap[threadId] = info;
    emailsToAnalyze.push({
      threadId: threadId,
      direction: direction,
      isBulkMail: isBulk,
      timestamp: timestamp,
      subject: subject,
      body: compactBody
    });
  });

  // 1. Auto-route to Gemini or Claude based on key prefix (with optional backup failover)
  let aiResponse = { success: true, results: {} };
  if (emailsToAnalyze.length > 0) {
    aiResponse = routeBatchToAI(emailsToAnalyze, PRIMARY_API_KEY);

    if (!aiResponse.success && BACKUP_API_KEY) {
      Logger.log("Primary AI failed. Switching to backup API key...");
      aiResponse = routeBatchToAI(emailsToAnalyze, BACKUP_API_KEY);
    }
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  if (!aiResponse.success) {
    bulkAppendRows(ss.getSheetByName(EMAILS_SHEET_NAME), autoIgnoredRows);
    markProcessed_(props, label, autoIgnoredThreads);
    Logger.log("AI temporarily unavailable. Left " + emailsToAnalyze.length + " email(s) to retry on next run.");
    return;
  }

  // 2. Prepare bulk rows for Google Sheets & create Google Tasks
  const emailLogRows = [...autoIgnoredRows];
  const taskLogRows = [];
  const processedThreads = [...autoIgnoredThreads];

  Object.keys(threadMap).forEach(threadId => {
    const info = threadMap[threadId];
    const aiResult = aiResponse.results[threadId];

    if (!aiResult) {
      // The AI skipped this thread. Leave it unprocessed so the next run retries it.
      Logger.log("No AI result for thread " + threadId + ". Will retry next run.");
      return;
    }

    const hasTask = Boolean(aiResult.actionRequired === true && aiResult.taskTitle);

    emailLogRows.push([
      info.threadId,
      info.direction,
      info.sender,
      info.recipient,
      info.subject,
      info.body.substring(0, 2000),
      info.timestamp,
      hasTask,
      hasTask ? "Task Created" : "Ignored"
    ]);

    if (hasTask) {
      const emailLink = gmailThreadLink_(info.threadId);
      const taskId = createGoogleTask(aiResult.taskTitle, aiResult.taskNotes, aiResult.dueDate, emailLink);
      Logger.log("Task Created (" + Boolean(taskId) + "): " + aiResult.taskTitle);

      taskLogRows.push([
        Utilities.getUuid(),
        info.threadId,
        aiResult.taskTitle,
        aiResult.taskNotes || "",
        aiResult.dueDate || "",
        aiResult.priority || "Medium",
        Boolean(taskId),
        taskId,
        emailLink
      ]);
    }

    processedThreads.push(info);
  });

  // 3. Bulk write all rows to Google Sheets
  bulkAppendRows(ss.getSheetByName(EMAILS_SHEET_NAME), emailLogRows);
  const tasksSheet = ss.getSheetByName(TASKS_SHEET_NAME);
  ensureHeaders_(tasksSheet, TASKS_EXTRA_HEADERS);
  bulkAppendRows(tasksSheet, taskLogRows);

  // 4. Remember which message each thread was processed up to, and apply the ✓ label
  markProcessed_(props, label, processedThreads);

  const elapsedSec = ((Date.now() - startTime) / 1000).toFixed(2);
  Logger.log("Done! Processed " + processedThreads.length + " threads (" + emailsToAnalyze.length + " sent to AI) in " + elapsedSec + "s.");

  cleanupOldSheetLogs();
}

// ==========================================
// PROCESSED-THREAD TRACKING
// ==========================================
// A thread is "processed" up to a specific message. When someone replies, the thread
// has a new last message, so it is picked up again (the old ✓-label check missed these).
function findUnprocessedThreads_(props, label) {
  const query = '(in:inbox OR in:sent) -category:promotions -category:social -category:forums newer_than:1d';
  const allProps = props.getProperties();
  const isFirstRun = !allProps['TRACKING_V2_STARTED'];
  const result = [];
  const migrated = [];

  // On the first run, scan everything (up to the cap) so every ✓ thread gets migrated
  const wantMore = () => isFirstRun || result.length < MAX_THREADS_PER_RUN;

  for (let start = 0; start < MAX_THREADS_SCANNED && wantMore(); start += SEARCH_PAGE_SIZE) {
    const page = GmailApp.search(query, start, SEARCH_PAGE_SIZE);
    if (page.length === 0) break;

    for (let i = 0; i < page.length && wantMore(); i++) {
      const thread = page[i];
      const lastMessageId = thread.getMessages().pop().getId();
      const marker = allProps[MARKER_PREFIX + thread.getId()];

      if (marker && marker.split('|')[0] === lastMessageId) continue; // nothing new

      // One-time upgrade: threads the old version already labelled ✓ count as processed
      if (!marker && isFirstRun && threadHasLabel_(thread, label)) {
        migrated.push({ threadId: thread.getId(), lastMessageId: lastMessageId });
        continue;
      }

      if (result.length < MAX_THREADS_PER_RUN) result.push(thread);
    }
    if (page.length < SEARCH_PAGE_SIZE) break;
  }

  if (isFirstRun) {
    const updates = { TRACKING_V2_STARTED: new Date().toISOString() };
    migrated.forEach(m => { updates[MARKER_PREFIX + m.threadId] = m.lastMessageId + '|' + Date.now(); });
    props.setProperties(updates);
    Logger.log("Upgraded tracking: " + migrated.length + " already-labelled thread(s) marked as processed.");
  }

  return result;
}

function markProcessed_(props, label, infos) {
  if (!infos || infos.length === 0) return;
  const updates = {};
  infos.forEach(info => {
    updates[MARKER_PREFIX + info.threadId] = info.lastMessageId + '|' + Date.now();
  });
  props.setProperties(updates);
  label.addToThreads(infos.map(info => info.thread));
}

function threadHasLabel_(thread, label) {
  const name = label.getName();
  return thread.getLabels().some(l => l.getName() === name);
}

function pruneThreadMarkers_() {
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties();
  const cutoff = Date.now() - MARKER_DAYS_TO_KEEP * 24 * 60 * 60 * 1000;
  let removed = 0;
  Object.keys(all).forEach(key => {
    if (key.indexOf(MARKER_PREFIX) !== 0) return;
    const savedAt = Number(all[key].split('|')[1]);
    if (!savedAt || savedAt < cutoff) {
      props.deleteProperty(key);
      removed++;
    }
  });
  if (removed > 0) Logger.log("Removed " + removed + " old thread marker(s).");
}

// ==========================================
// SMART AI ROUTER (DETECTS CLAUDE VS GEMINI)
// ==========================================
function routeBatchToAI(emailBatch, apiKey) {
  const cleanKey = (apiKey || '').trim();
  if (!cleanKey) {
    Logger.log("Error: No API key. Add PRIMARY_API_KEY under Project Settings > Script Properties.");
    return { success: false, results: {} };
  }

  const prompt = buildExecutiveAssistantPrompt(emailBatch);

  if (cleanKey.indexOf("sk-ant-") === 0) {
    Logger.log("Using Claude (" + CLAUDE_MODEL + ")...");
    return callClaudeBatch(prompt, cleanKey);
  } else {
    Logger.log("Using Gemini (" + GEMINI_MODEL + ")...");
    return callGeminiBatch(prompt, cleanKey);
  }
}

function buildExecutiveAssistantPrompt(emailBatch) {
  return "You are an executive assistant for " + MY_EMAIL + ". Analyze the following array of email threads and determine for EACH thread whether there is a clear, actionable to-do task specifically for " + MY_EMAIL + ".\n\n" +
    "Rules:\n" +
    "- Inbound emails: Look for direct requests, questions needing a reply, or tasks assigned to " + MY_EMAIL + ". Ignore newsletters, receipts, promotions, and purely informational FYIs.\n" +
    "- isBulkMail=true means the email was sent to a mailing list. It is usually a newsletter, but invoices due, bookings, account problems and client-system notifications can still need action.\n" +
    "- Outbound emails: Look for promises or commitments " + MY_EMAIL + " made to do something (e.g., 'I will send that tomorrow'). Ignore emails where " + MY_EMAIL + " is only delegating work to someone else.\n" +
    "- Return one result for EVERY threadId in the input.\n" +
    "- Return ONLY valid JSON with NO markdown code fences or extra text, using this exact schema:\n" +
    '{\n' +
    '  "results": [\n' +
    '    {\n' +
    '      "threadId": "exact threadId from input",\n' +
    '      "actionRequired": boolean,\n' +
    '      "taskTitle": "Verb-first concise task title (or empty string)",\n' +
    '      "taskNotes": "Brief context summary (or empty string)",\n' +
    '      "dueDate": "YYYY-MM-DD based on email timestamp if a deadline is mentioned, otherwise empty string",\n' +
    '      "priority": "High, Medium, or Low"\n' +
    '    }\n' +
    '  ]\n' +
    '}\n\n' +
    "Emails JSON:\n" + JSON.stringify(emailBatch);
}

// JSON schema for Claude structured outputs: guarantees the reply parses.
const AI_RESULT_SCHEMA = {
  type: "object",
  properties: {
    results: {
      type: "array",
      items: {
        type: "object",
        properties: {
          threadId: { type: "string" },
          actionRequired: { type: "boolean" },
          taskTitle: { type: "string" },
          taskNotes: { type: "string" },
          dueDate: { type: "string" },
          priority: { type: "string", enum: ["High", "Medium", "Low"] }
        },
        required: ["threadId", "actionRequired", "taskTitle", "taskNotes", "dueDate", "priority"],
        additionalProperties: false
      }
    }
  },
  required: ["results"],
  additionalProperties: false
};

// ==========================================
// PROVIDER 1: GEMINI
// ==========================================
const GEMINI_MODEL = "gemini-3.8-flash";

function callGeminiBatch(prompt, cleanKey) {
  const host = "generativelanguage" + "." + "googleapis" + "." + "com";
  const endpoint = "https://" + host + "/v1beta/models/" + GEMINI_MODEL + ":generateContent";
  const resultsById = {};

  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: {
      responseMimeType: "application/json",
      thinkingConfig: { thinkingBudget: 0 }
    }
  };

  for (let attempt = 1; attempt <= 2; attempt++) {
    try {
      const response = UrlFetchApp.fetch(endpoint, {
        method: "post",
        contentType: "application/json",
        headers: { "x-goog-api-key": cleanKey },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });

      const responseCode = response.getResponseCode();
      const rawText = response.getContentText();

      if (responseCode === 503 && attempt === 1) {
        Logger.log("Gemini busy (503), waiting 3s and retrying...");
        Utilities.sleep(3000);
        continue;
      }

      if (responseCode !== 200) {
        Logger.log("Gemini HTTP " + responseCode + " Error: " + rawText.substring(0, 400));
        return { success: false, results: resultsById };
      }

      const json = JSON.parse(rawText);
      const parts = json.candidates[0].content.parts;
      const textPart = parts.filter(p => p.text && !p.thought).pop();
      return parseAiArrayResponse(textPart ? textPart.text : '');
    } catch (e) {
      Logger.log("Gemini Batch Error: " + e.toString());
      return { success: false, results: resultsById };
    }
  }
  return { success: false, results: resultsById };
}

// ==========================================
// PROVIDER 2: CLAUDE
// ==========================================
const CLAUDE_MODEL = "claude-haiku-5-5";

function callClaudeBatch(prompt, cleanKey) {
  const host = "api" + "." + "anthropic" + "." + "com";
  const endpoint = "https://" + host + "/v1/messages";
  const resultsById = {};

  const payload = {
    model: CLAUDE_MODEL,
    max_tokens: 16000,  // room for 10 results plus thinking; it only bills what is used
    output_config: {
      effort: "low",    // simple classification; keeps cost and latency down
      format: { type: "json_schema", schema: AI_RESULT_SCHEMA }
    },
    messages: [{ role: "user", content: prompt }]
  };

  try {
    const response = UrlFetchApp.fetch(endpoint, {
      method: "post",
      contentType: "application/json",
      headers: {
        "x-api-key": cleanKey,
        "anthropic-version": "2023-06-01"
      },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const responseCode = response.getResponseCode();
    const rawText = response.getContentText();

    if (responseCode !== 200) {
      Logger.log("Claude HTTP " + responseCode + " Error: " + rawText.substring(0, 400));
      return { success: false, results: resultsById };
    }

    const json = JSON.parse(rawText);
    if (json.stop_reason !== "end_turn") {
      Logger.log("Claude stopped early (" + json.stop_reason + "). Will retry next run.");
      return { success: false, results: resultsById };
    }

    // The reply can start with a "thinking" block, so find the text block by type
    const textBlock = json.content.filter(b => b.type === "text").pop();
    return parseAiArrayResponse(textBlock ? textBlock.text : '');
  } catch (e) {
    Logger.log("Claude Batch Error: " + e.toString());
    return { success: false, results: resultsById };
  }
}

// ==========================================
// SHARED JSON PARSER & HELPERS
// ==========================================
function parseAiArrayResponse(rawResponseText) {
  const resultsById = {};
  try {
    const cleanJsonText = rawResponseText.replace(/^```json\s*/i, '').replace(/```\s*$/i, '').trim();
    const parsed = JSON.parse(cleanJsonText);
    const parsedArray = Array.isArray(parsed) ? parsed : (parsed && parsed.results);

    if (!Array.isArray(parsedArray)) throw new Error("No results array in AI reply");

    parsedArray.forEach(item => {
      if (item && item.threadId) {
        resultsById[item.threadId] = item;
      }
    });
    return { success: true, results: resultsById };
  } catch (e) {
    Logger.log("JSON Parse Error: " + e.toString() + " | Raw: " + String(rawResponseText).substring(0, 200));
    return { success: false, results: resultsById };
  }
}

function getSecret_(name) {
  return (PropertiesService.getScriptProperties().getProperty(name) || '').trim();
}

function isFromMe_(fromHeader) {
  return String(fromHeader).toLowerCase().indexOf(String(MY_EMAIL).toLowerCase()) !== -1;
}

function bulkAppendRows(sheet, rows) {
  if (!sheet || !rows || rows.length === 0) return;
  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
}

// Opens the thread in the right Gmail account even if you're signed in to several
function gmailThreadLink_(threadId) {
  return 'https://mail.google.com/mail/u/' + encodeURIComponent(MY_EMAIL) + '/#all/' + threadId;
}

// Columns added after the original 7 in 'Extracted Tasks' (A-G). Later stages append here.
const TASKS_EXTRA_HEADERS = { 8: 'Task ID', 9: 'Email Link' };

// Writes any missing header names into row 1 without touching existing ones
function ensureHeaders_(sheet, headersByColumn) {
  if (!sheet) return;
  Object.keys(headersByColumn).forEach(col => {
    const cell = sheet.getRange(1, Number(col));
    const current = String(cell.getValue()).trim();
    const wanted = headersByColumn[col];
    if (current === '') {
      cell.setValue(wanted);
    } else if (current !== wanted) {
      Logger.log("Warning: '" + sheet.getName() + "' column " + col + " is '" + current + "', expected '" + wanted + "'.");
    }
  });
}

// Returns the new task's ID, or '' if it failed
function createGoogleTask(title, notes, dueDate, emailLink) {
  try {
    const fullNotes = (notes ? notes + '\n\n' : '') + (emailLink ? '📧 Open email: ' + emailLink : '');
    const taskResource = { title: title, notes: fullNotes };
    if (dueDate && dueDate !== "") {
      const parsedDate = new Date(dueDate);
      if (!isNaN(parsedDate.getTime())) {
        taskResource.due = parsedDate.toISOString();
      }
    }
    const created = Tasks.Tasks.insert(taskResource, '@default');
    return created.id;
  } catch (e) {
    Logger.log("Google Tasks Error: " + e.toString());
    return '';
  }
}

// ==========================================
// AUTO-CLEANUP: KEEP LAST 30 DAYS OF LOGS
// ==========================================
function cleanupOldSheetLogs() {
  const DAYS_TO_KEEP = 30;
  const props = PropertiesService.getScriptProperties();
  const todayStr = new Date().toISOString().slice(0, 10);

  // Only run once per calendar day so it adds zero overhead to normal 5-min runs
  if (props.getProperty('LAST_CLEANUP_DATE') === todayStr) return;

  const cutoffMs = Date.now() - (DAYS_TO_KEEP * 24 * 60 * 60 * 1000);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  // 1. Clean 'Emails Log' (Timestamp is in Column G / index 6)
  pruneSheetByDateColumn(ss.getSheetByName(EMAILS_SHEET_NAME), 6, cutoffMs);

  // 2. Cap 'Extracted Tasks' to the most recent 500 rows
  const tasksSheet = ss.getSheetByName(TASKS_SHEET_NAME);
  if (tasksSheet && tasksSheet.getLastRow() > 501) {
    const excessRows = tasksSheet.getLastRow() - 501;
    tasksSheet.deleteRows(2, excessRows);
  }

  // 3. Forget processed-thread markers older than a week
  pruneThreadMarkers_();

  props.setProperty('LAST_CLEANUP_DATE', todayStr);
  Logger.log("Daily log cleanup completed (kept last " + DAYS_TO_KEEP + " days).");
}

function pruneSheetByDateColumn(sheet, dateColIndex, cutoffMs) {
  if (!sheet || sheet.getLastRow() <= 1) return;
  const data = sheet.getDataRange().getValues();
  const header = data[0];
  const keptRows = data.slice(1).filter(row => {
    const rowTime = new Date(row[dateColIndex]).getTime();
    return isNaN(rowTime) || rowTime >= cutoffMs;
  });

  if (keptRows.length < data.length - 1) {
    sheet.clearContents();
    const updatedData = [header].concat(keptRows);
    sheet.getRange(1, 1, updatedData.length, header.length).setValues(updatedData);
  }
}

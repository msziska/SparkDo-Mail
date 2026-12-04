// ==========================================
// CONFIGURATION - FILL THESE 2 IN
// ==========================================
const SPREADSHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();

// Paste a Gemini key (AQ... / AIza...) OR a Claude key (sk-ant-...) here:
const PRIMARY_API_KEY = '[API_KEY]';

// OPTIONAL: Paste a backup key here (e.g., Claude if Gemini is primary) for automatic 503 failover, or leave blank '':
const BACKUP_API_KEY = '';

const EMAILS_SHEET_NAME = 'Emails Log';
const TASKS_SHEET_NAME = 'Extracted Tasks';
const LABEL_NAME = '✓';
const MAX_THREADS_PER_RUN = 10; 
const MY_EMAIL = Session.getActiveUser().getEmail();

// ==========================================
// MAIN FUNCTION
// ==========================================
function syncRecentEmailsToAppSheet() {
  const startTime = Date.now();
  let label = GmailApp.getUserLabelByName(LABEL_NAME);
  if (!label) {
    label = GmailApp.createLabel(LABEL_NAME);
  }

  const query = '(in:inbox OR in:sent) -category:promotions -category:social -category:forums -label:' + LABEL_NAME + ' newer_than:1d';
  const threads = GmailApp.search(query, 0, MAX_THREADS_PER_RUN);

  if (threads.length === 0) {
    Logger.log("No new unprocessed emails found.");
    return;
  }

  const emailsToAnalyze = [];
  const threadMap = {};
  const autoIgnoredRows = [];
  const threadsToLabel = [];

  threads.forEach(thread => {
    const threadId = thread.getId();
    const messages = thread.getMessages();
    const lastMessage = messages[messages.length - 1];
    const sender = lastMessage.getFrom();
    const recipient = lastMessage.getTo();
    const subject = thread.getFirstMessageSubject() || "(No Subject)";
    const timestamp = lastMessage.getDate().toISOString();
    const direction = sender.includes(MY_EMAIL) ? 'Outbound' : 'Inbound';

    const isAutomated = /no-?reply|noreply|mailer-daemon|notifications@|donotreply/i.test(sender) ||
                        Boolean(lastMessage.getHeader("List-Unsubscribe"));

    const recentMessages = messages.slice(-2);
    let compactBody = '';
    recentMessages.forEach((msg, idx) => {
      compactBody += '[Msg ' + (idx + 1) + ' | From: ' + msg.getFrom() + ']: ' +
                     msg.getPlainBody().replace(/\s+/g, ' ').trim().substring(0, 1200) + '\n';
    });

    if (isAutomated && direction === 'Inbound') {
      autoIgnoredRows.push([
        threadId, direction, sender, recipient, subject,
        compactBody.substring(0, 2000), timestamp, false, "Auto-Skipped (Newsletter/No-Reply)"
      ]);
      threadsToLabel.push(thread);
      return;
    }

    threadMap[threadId] = {
      thread: thread,
      threadId: threadId,
      direction: direction,
      sender: sender,
      recipient: recipient,
      subject: subject,
      body: compactBody,
      timestamp: timestamp
    };

    emailsToAnalyze.push({
      threadId: threadId,
      direction: direction,
      timestamp: timestamp,
      subject: subject,
      body: compactBody
    });
  });

  // 1. Auto-route to Gemini or Claude based on key prefix (with optional backup failover)
  let aiResponse = { success: true, results: {} };
  if (emailsToAnalyze.length > 0) {
    aiResponse = routeBatchToAI(emailsToAnalyze, PRIMARY_API_KEY);

    if (!aiResponse.success && BACKUP_API_KEY && BACKUP_API_KEY.trim() !== '') {
      Logger.log("Primary AI failed—automatically switching to Backup API Key...");
      aiResponse = routeBatchToAI(emailsToAnalyze, BACKUP_API_KEY);
    }
  }

  if (!aiResponse.success) {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    bulkAppendRows(ss.getSheetByName(EMAILS_SHEET_NAME), autoIgnoredRows);
    if (threadsToLabel.length > 0) label.addToThreads(threadsToLabel);
    Logger.log("AI temporarily unavailable—left " + emailsToAnalyze.length + " email(s) unlabeled to retry on next run.");
    return;
  }

  // 2. Prepare bulk rows for Google Sheets & create Google Tasks
  const emailLogRows = [...autoIgnoredRows];
  const taskLogRows = [];

  Object.keys(threadMap).forEach(threadId => {
    const info = threadMap[threadId];
    const aiResult = aiResponse.results[threadId];
    const hasTask = Boolean(aiResult && aiResult.actionRequired === true && aiResult.taskTitle);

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
      const taskCreated = createGoogleTask(aiResult.taskTitle, aiResult.taskNotes, aiResult.dueDate);
      Logger.log("Task Created (" + taskCreated + "): " + aiResult.taskTitle);

      taskLogRows.push([
        Utilities.getUuid(),
        info.threadId,
        aiResult.taskTitle,
        aiResult.taskNotes || "",
        aiResult.dueDate || "",
        aiResult.priority || "Medium",
        taskCreated
      ]);
    }

    threadsToLabel.push(info.thread);
  });

  // 3. Bulk write all rows to Google Sheets
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  bulkAppendRows(ss.getSheetByName(EMAILS_SHEET_NAME), emailLogRows);
  bulkAppendRows(ss.getSheetByName(TASKS_SHEET_NAME), taskLogRows);

  // 4. Bulk apply ✓ label
  if (threadsToLabel.length > 0) {
    label.addToThreads(threadsToLabel);
  }

  const elapsedSec = ((Date.now() - startTime) / 1000).toFixed(2);
  Logger.log("Done! Processed " + threads.length + " threads (" + emailsToAnalyze.length + " sent to AI) in " + elapsedSec + "s.");
  
  cleanupOldSheetLogs();
}

// ==========================================
// SMART AI ROUTER (DETECTS CLAUDE VS GEMINI)
// ==========================================
function routeBatchToAI(emailBatch, apiKey) {
  const cleanKey = (apiKey || '').trim();
  if (!cleanKey) {
    Logger.log("Error: No API key provided.");
    return { success: false, results: {} };
  }

  const prompt = buildExecutiveAssistantPrompt(emailBatch);

  if (cleanKey.indexOf("sk-ant-") === 0) {
    Logger.log("Using Claude (claude-haiku-4-5)...");
    return callClaudeBatch(prompt, cleanKey);
  } else {
    Logger.log("Using Gemini (gemini-3.8-flash)...");
    return callGeminiBatch(prompt, cleanKey);
  }
}

function buildExecutiveAssistantPrompt(emailBatch) {
  return "You are an executive assistant for " + MY_EMAIL + ". Analyze the following array of email threads and determine for EACH thread whether there is a clear, actionable to-do task specifically for " + MY_EMAIL + ".\n\n" +
    "Rules:\n" +
    "- Inbound emails: Look for direct requests, questions needing a reply, or tasks assigned to " + MY_EMAIL + ". Ignore newsletters, receipts, promotions, and purely informational FYIs.\n" +
    "- Outbound emails: Look for promises or commitments " + MY_EMAIL + " made to do something (e.g., 'I will send that tomorrow'). Ignore emails where " + MY_EMAIL + " is only delegating work to someone else.\n" +
    "- Return ONLY a valid JSON array of objects with NO markdown code fences or extra text, using this exact schema:\n" +
    '[\n' +
    '  {\n' +
    '    "threadId": "exact threadId from input",\n' +
    '    "actionRequired": boolean,\n' +
    '    "taskTitle": "Verb-first concise task title (or empty string)",\n' +
    '    "taskNotes": "Brief context summary (or empty string)",\n' +
    '    "dueDate": "YYYY-MM-DD based on email timestamp if a deadline is mentioned, otherwise empty string",\n' +
    '    "priority": "High, Medium, or Low"\n' +
    '  }\n' +
    ']\n\n' +
    "Emails JSON:\n" + JSON.stringify(emailBatch);
}

// ==========================================
// PROVIDER 1: GEMINI
// ==========================================
function callGeminiBatch(prompt, cleanKey) {
  const host = "generativelanguage" + "." + "googleapis" + "." + "com";
  const endpoint = "https://" + host + "/v1beta/models/gemini-3.8-flash:generateContent";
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
      const firstCandidate = json.candidates.slice(0, 1).pop();
      const firstPart = firstCandidate.content.parts.slice(0, 1).pop();
      return parseAiArrayResponse(firstPart.text);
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
function callClaudeBatch(prompt, cleanKey) {
  const host = "api" + "." + "anthropic" + "." + "com";
  const endpoint = "https://" + host + "/v1/messages";
  const resultsById = {};

  const payload = {
    model: "claude-haiku-4-5-20251001",
    max_tokens: 1500,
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
    const firstBlock = json.content.slice(0, 1).pop();
    return parseAiArrayResponse(firstBlock.text);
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
    const parsedArray = JSON.parse(cleanJsonText);

    if (Array.isArray(parsedArray)) {
      parsedArray.forEach(item => {
        if (item && item.threadId) {
          resultsById[item.threadId] = item;
        }
      });
    }
    return { success: true, results: resultsById };
  } catch (e) {
    Logger.log("JSON Parse Error: " + e.toString() + " | Raw: " + rawResponseText.substring(0, 200));
    return { success: false, results: resultsById };
  }
}

function bulkAppendRows(sheet, rows) {
  if (!sheet || !rows || rows.length === 0) return;
  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rows.length, rows.slice(0, 1).pop().length).setValues(rows);
}

function createGoogleTask(title, notes, dueDate) {
  try {
    const taskResource = { title: title, notes: notes };
    if (dueDate && dueDate !== "") {
      const parsedDate = new Date(dueDate);
      if (!isNaN(parsedDate.getTime())) {
        taskResource.due = parsedDate.toISOString();
      }
    }
    Tasks.Tasks.insert(taskResource, '@default');
    return true;
  } catch (e) {
    Logger.log("Google Tasks Error: " + e.toString());
    return false;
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



// ==========================================
// CONFIGURATION
// ==========================================
// API keys are NOT stored in this file (the GitHub repo is public).
// Add them in the Apps Script editor: Project Settings (gear icon) > Script Properties
//   SPREADSHEET_ID   = the ID from your log Sheet's URL (between /d/ and /edit)
//   PRIMARY_API_KEY  = a Gemini key (AQ... / AIza...) OR a Claude key (sk-ant-...)
//   BACKUP_API_KEY   = optional second key for automatic failover
const SPREADSHEET_ID = getSecret_('SPREADSHEET_ID') || activeSpreadsheetId_();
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
// Gmail files Google Group mail under the Forums tab, which is skipped. Mail from these
// group addresses is processed anyway (matched with Gmail's list: search).
const FORUMS_GROUPS_TO_INCLUDE = ['support@webbird.com.au'];
const MY_EMAIL = Session.getActiveUser().getEmail();

// One task per email; separate requests and checklist steps become its subtasks
const MAX_SUBTASKS_PER_TASK = 10;     // subtasks under the email's task (Google Tasks allows one level)
const LATEST_MESSAGE_CHARS = 3000;    // text of the newest message sent to the AI (lists need room)
const EARLIER_MESSAGE_CHARS = 1200;   // text of the message before it

// Newsletter labelling & archiving (Stage 2)
const NEWSLETTER_LABEL_NAME = 'Newsletters';  // archived newsletters stay findable here
const ARCHIVE_NEWSLETTERS = true;             // set to false to only label newsletters, never archive

// Attachment extraction (Stage 3)
const ATTACHMENTS_FOLDER_NAME = 'SparkDo Mail Attachments'; // in My Drive: YYYY-MM / <email thread ID> / files
const MIN_IMAGE_BYTES = 30 * 1024;      // smaller images are treated as logos / signature icons
const SKIP_ATTACHMENT_TYPES = /\.(ics|vcf|p7s|asc|sig)$/i;  // calendar invites, vCards, signatures
const SKIP_ATTACHMENT_NAMES = /^(image\d{3}|logo|signature|banner|icon|facebook|linkedin|twitter|instagram|outlook)/i;

// Follow-up nudges (Stage 4)
const FOLLOWUPS_SHEET_NAME = 'Follow-Ups';       // created automatically
const FOLLOWUP_BUSINESS_DAYS = 3;
const FOLLOWUP_CHECK_EVERY_MINUTES = 60;
const FOLLOWUP_HEADERS = ['Thread ID', 'Sent At', 'To', 'Name', 'Subject', 'What Was Asked',
                          'Nudge On', 'Status', 'Task ID', 'Email Link'];

// Daily morning digest (Stage 5)
const DIGEST_SUBJECT = 'SparkDo Morning Digest';  // these emails are ignored by the sync
const DIGEST_HOUR = 7;                            // 7:30 AM in the script's time zone
const DIGEST_MINUTE = 30;

// Meeting prep briefings (Stage 7)
const PREP_CONTEXT_EMAILS = 8;     // past email threads with the person to summarise
const PREP_CONTEXT_FILES = 8;      // Drive files shared with / by the person
const PREP_MARKER_PREFIX = 'P_';   // Script Property: one prep task per meeting

// Feedback loop (Stage 6)
const CORRECTIONS_SHEET_NAME = 'AI Corrections';  // created automatically; the AI learns from it
const MAX_FEW_SHOT_EXAMPLES = 15;                 // most recent corrections included in each prompt
const CORRECTION_CHECK_EVERY_MINUTES = 60;
const TASK_EDIT_LOOKBACK_DAYS = 14;               // watch Google Tasks renames for this long
const CORRECTION_HEADERS = ['Learned At', 'Thread ID', 'Subject', 'Email Snippet', 'AI Title', 'AI Priority',
                            'Correct Title', 'Correct Priority', 'Should Be Task', 'Note'];
const EMAILS_EXTRA_HEADERS = { 10: 'Should Be Task? (Y/N)', 11: 'Correct Title', 12: 'Correct Priority', 13: 'Learned' };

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
    checkFollowUps_();
    learnFromCorrections_();
    cleanupOldSheetLogs();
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
      const limit = idx === recentMessages.length - 1 ? LATEST_MESSAGE_CHARS : EARLIER_MESSAGE_CHARS;
      compactBody += '[Msg ' + (idx + 1) + ' | From: ' + msg.getFrom() + ']: ' +
                     compactText_(msg.getPlainBody()).substring(0, limit) + '\n';
    });

    const marker = props.getProperty(MARKER_PREFIX + threadId);
    const info = {
      thread: thread,
      threadId: threadId,
      previousMessageId: marker ? marker.split('|')[0] : '',
      lastMessageId: lastMessage.getId(),
      direction: direction,
      sender: sender,
      recipient: recipient,
      subject: subject,
      body: compactBody,
      timestamp: timestamp,
      isBulk: isBulk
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

  // Tell the AI which tasks earlier messages in each thread already produced, so a reply
  // only adds tasks for new requests
  if (emailsToAnalyze.length > 0) {
    const existing = existingTaskTitlesByThread_(emailsToAnalyze.map(e => e.threadId));
    emailsToAnalyze.forEach(e => { e.existingTasks = existing[e.threadId] || []; });
  }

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
  const tasksSheet = ss.getSheetByName(TASKS_SHEET_NAME);
  const taskLogRows = [];

  // No-reply senders (receipts, invoices, statements) skip the AI, but their
  // attachments are still saved, with a "Review attachments" task
  autoIgnoredThreads.forEach((info, i) => {
    const taskRow = createAttachmentsTask_(info);
    if (!taskRow) return;
    autoIgnoredRows[i][7] = true;
    autoIgnoredRows[i][8] = "Attachments Saved";
    taskLogRows.push(taskRow);
  });

  if (!aiResponse.success) {
    bulkAppendRows(ss.getSheetByName(EMAILS_SHEET_NAME), autoIgnoredRows);
    ensureHeaders_(tasksSheet, TASKS_EXTRA_HEADERS);
    bulkAppendRows(tasksSheet, taskLogRows);
    markProcessed_(props, label, autoIgnoredThreads);
    Logger.log("AI temporarily unavailable. Left " + emailsToAnalyze.length + " email(s) to retry on next run.");
    return;
  }

  // 2. Prepare bulk rows for Google Sheets & create Google Tasks
  const emailLogRows = [...autoIgnoredRows];
  const processedThreads = [...autoIgnoredThreads];
  const newsletterThreads = [];
  const followUpRows = [];

  Object.keys(threadMap).forEach(threadId => {
    const info = threadMap[threadId];
    const aiResult = aiResponse.results[threadId];

    if (!aiResult) {
      // The AI skipped this thread. Leave it unprocessed so the next run retries it.
      Logger.log("No AI result for thread " + threadId + ". Will retry next run.");
      return;
    }

    const aiTasks = aiResult.actionRequired === true ? normaliseAiTasks_(aiResult) : [];
    const hasTask = aiTasks.length > 0;
    const isSafeNewsletter = !hasTask && isSafeToArchiveAsNewsletter_(info, aiResult);

    // Received mail with no task (and not a newsletter): still save its attachments
    let attachmentsTaskRow = null;
    if (!hasTask && !isSafeNewsletter && info.direction === 'Inbound') {
      attachmentsTaskRow = createAttachmentsTask_(info);
      if (attachmentsTaskRow) taskLogRows.push(attachmentsTaskRow);
    }

    let status = "Ignored";
    if (hasTask) status = aiTasks.length === 1 ? "Task Created" : aiTasks.length + " Tasks Created";
    else if (attachmentsTaskRow) status = "Attachments Saved";
    else if (isSafeNewsletter) status = ARCHIVE_NEWSLETTERS ? "Newsletter Archived" : "Newsletter Labelled";

    emailLogRows.push([
      info.threadId,
      info.direction,
      info.sender,
      info.recipient,
      info.subject,
      info.body.substring(0, 2000),
      info.timestamp,
      hasTask || Boolean(attachmentsTaskRow),
      status
    ]);

    if (isSafeNewsletter) newsletterThreads.push(info.thread);

    if (info.direction === 'Outbound' && aiResult.awaitingReply === true) {
      followUpRows.push(buildFollowUpRow_(info, aiResult));
    }

    if (aiResult.meetingConfirmed === true) {
      const prepRow = createMeetingPrepTask_(info, aiResult);
      if (prepRow) taskLogRows.push(prepRow);
    }

    if (hasTask) {
      createTasksFromEmail_(info, aiTasks).forEach(row => taskLogRows.push(row));
    }

    processedThreads.push(info);
  });

  // Label + archive safe newsletters
  labelAndArchiveNewsletters_(newsletterThreads);

  // 3. Bulk write all rows to Google Sheets
  bulkAppendRows(ss.getSheetByName(EMAILS_SHEET_NAME), emailLogRows);
  ensureHeaders_(tasksSheet, TASKS_EXTRA_HEADERS);
  bulkAppendRows(tasksSheet, taskLogRows);
  recordFollowUps_(ss, followUpRows);

  // 4. Remember which message each thread was processed up to, and apply the ✓ label
  markProcessed_(props, label, processedThreads);

  const elapsedSec = ((Date.now() - startTime) / 1000).toFixed(2);
  Logger.log("Done! Processed " + processedThreads.length + " threads (" + emailsToAnalyze.length + " sent to AI) in " + elapsedSec + "s.");
}

// ==========================================
// ONE TASK PER EMAIL, WITH SUBTASKS
// ==========================================
// Cleans up the AI's task list into at most ONE task per email. If the AI still returns
// several tasks, the extra ones become subtasks of the first (earliest due date, highest
// priority wins). Subtasks inherit the task's due date and priority.
function normaliseAiTasks_(aiResult) {
  let list = Array.isArray(aiResult.tasks) ? aiResult.tasks : [];
  if (list.length === 0 && aiResult.taskTitle) { // older single-task reply format
    list = [{ title: aiResult.taskTitle, notes: aiResult.taskNotes, dueDate: aiResult.dueDate,
              priority: aiResult.priority, subtasks: [] }];
  }
  list = list
    .filter(t => t && String(t.title || '').trim())
    .map(t => ({
      title: String(t.title).trim().substring(0, 200),
      notes: String(t.notes || '').trim(),
      dueDate: String(t.dueDate || '').trim(),
      priority: ['High', 'Medium', 'Low'].indexOf(t.priority) !== -1 ? t.priority : 'Medium',
      subtasks: (Array.isArray(t.subtasks) ? t.subtasks : [])
        .map(s => String((s && typeof s === 'object') ? (s.title || '') : (s || '')).trim())
        .filter(Boolean)
        .map(s => s.substring(0, 200))
    }));
  if (list.length === 0) return [];

  const main = list[0];
  const rank = { High: 0, Medium: 1, Low: 2 };
  list.slice(1).forEach(t => {
    main.subtasks.push(t.title);
    main.subtasks = main.subtasks.concat(t.subtasks);
    if (t.notes) main.notes = [main.notes, t.notes].filter(Boolean).join('\n');
    if (t.dueDate && (!main.dueDate || t.dueDate < main.dueDate)) main.dueDate = t.dueDate;
    if (rank[t.priority] < rank[main.priority]) main.priority = t.priority;
  });
  main.subtasks = main.subtasks.slice(0, MAX_SUBTASKS_PER_TASK);
  return [main];
}

// Creates the tasks and their subtasks in Google Tasks, in the same order as the email.
// Each top-level task starts with the email's subject and time, and links the Drive folder
// holding the email's attachments. Returns task-log rows.
function createTasksFromEmail_(info, aiTasks) {
  const emailLink = gmailThreadLink_(info.threadId);
  const saved = saveNewAttachments_(info);
  const header = emailHeaderLine_(info.subject, info.timestamp);
  const rows = [];
  let previousTaskId = '';

  aiTasks.forEach(t => {
    const notes = [header, t.notes, attachmentsNote_(saved)].filter(Boolean).join('\n\n');
    const taskId = createGoogleTask(t.title, notes, t.dueDate, { previous: previousTaskId });
    Logger.log("Task Created (" + Boolean(taskId) + "): " + t.title +
               (t.subtasks.length ? " [" + t.subtasks.length + " subtask(s)]" : ""));
    rows.push(taskLogRow_(info.threadId, t.title, t.notes, t.dueDate, t.priority, taskId, emailLink,
                           saved ? saved.folderUrl : '', ''));
    if (!taskId) return;
    previousTaskId = taskId;

    let previousSubId = '';
    t.subtasks.forEach(sub => {
      const subId = createGoogleTask(sub, '', t.dueDate, { parent: taskId, previous: previousSubId });
      rows.push(taskLogRow_(info.threadId, sub, '', t.dueDate, t.priority, subId, emailLink, '', taskId));
      if (subId) previousSubId = subId;
    });
  });
  return rows;
}

// One 'Extracted Tasks' row. Subtasks also fill Parent Task ID (column Q).
function taskLogRow_(threadId, title, notes, dueDate, priority, taskId, emailLink, attachments, parentTaskId) {
  const row = [Utilities.getUuid(), threadId, title, notes || '', dueDate || '', priority || 'Medium',
               Boolean(taskId), taskId || '', emailLink, attachments || '', new Date()];
  if (parentTaskId) row.push('', '', '', '', '', parentTaskId);
  return row;
}

// Titles of top-level tasks already logged for these threads (so replies don't duplicate them)
function existingTaskTitlesByThread_(threadIds) {
  const result = {};
  try {
    const wanted = {};
    threadIds.forEach(id => { wanted[id] = true; });
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(TASKS_SHEET_NAME);
    if (!sheet || sheet.getLastRow() < 2) return result;
    const width = Math.min(17, sheet.getLastColumn());
    sheet.getRange(2, 1, sheet.getLastRow() - 1, width).getValues().forEach(r => {
      const threadId = String(r[1]);
      if (!wanted[threadId] || !r[2] || r[16]) return; // r[16] = Parent Task ID (subtask)
      (result[threadId] = result[threadId] || []).push(String(r[2]));
    });
  } catch (e) {
    Logger.log("Existing task lookup error: " + e.toString());
  }
  return result;
}

// Keeps line breaks (so numbered and bulleted lists stay visible) but squeezes extra spacing
function compactText_(text) {
  return String(text || '')
    .replace(/\r/g, '')
    .replace(/[ \t ]+/g, ' ')
    .replace(/ ?\n ?/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

// ==========================================
// NEWSLETTER LABELING & ARCHIVING (STAGE 2)
// ==========================================
// Archives only when ALL of these are true, so important mail is never hidden:
//  - it was received (not sent by you) and has no task
//  - it's mailing-list mail (List-Unsubscribe header)
//  - the AI classed it as a newsletter / marketing
//  - you have never emailed that sender
function isSafeToArchiveAsNewsletter_(info, aiResult) {
  if (info.direction !== 'Inbound' || !info.isBulk || aiResult.isNewsletter !== true) return false;
  const senderEmail = extractEmail_(info.sender);
  if (!senderEmail) return false;
  return !hasEmailedAddress_(senderEmail);
}

function labelAndArchiveNewsletters_(threads) {
  if (threads.length === 0) return;
  let label = GmailApp.getUserLabelByName(NEWSLETTER_LABEL_NAME);
  if (!label) label = GmailApp.createLabel(NEWSLETTER_LABEL_NAME);
  label.addToThreads(threads);
  if (ARCHIVE_NEWSLETTERS) GmailApp.moveThreadsToArchive(threads);
  Logger.log((ARCHIVE_NEWSLETTERS ? "Archived " : "Labelled ") + threads.length + " newsletter(s).");
}

function hasEmailedAddress_(email) {
  const q = 'in:sent (to:' + email + ' OR cc:' + email + ' OR bcc:' + email + ')';
  return GmailApp.search(q, 0, 1).length > 0;
}

function extractEmail_(fromHeader) {
  const match = String(fromHeader).match(/<([^>]+)>/);
  const email = (match ? match[1] : String(fromHeader)).trim().toLowerCase();
  return /^[^\s@]+@[^\s@]+$/.test(email) ? email : '';
}

// ==========================================
// PROCESSED-THREAD TRACKING
// ==========================================
// A thread is "processed" up to a specific message. When someone replies, the thread
// has a new last message, so it is picked up again (the old ✓-label check missed these).
function findUnprocessedThreads_(props, label) {
  const forumsFilter = '(-category:forums' +
    FORUMS_GROUPS_TO_INCLUDE.map(g => ' OR list:' + g).join('') + ')';
  const query = '(in:inbox OR in:sent) -category:promotions -category:social ' + forumsFilter + ' ' +
                '-subject:"' + DIGEST_SUBJECT + '" newer_than:1d';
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
  const prepCutoff = Date.now() - 60 * 24 * 60 * 60 * 1000;
  Object.keys(all).forEach(key => {
    // Meeting-prep markers: P_<email>_<day> = <epochMs>, kept 60 days
    if (key.indexOf(PREP_MARKER_PREFIX) === 0) {
      if (Number(all[key]) < prepCutoff) { props.deleteProperty(key); removed++; }
      return;
    }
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
// FOLLOW-UP NUDGES (STAGE 4)
// ==========================================
// When you send an email asking someone for something, it's logged in 'Follow-Ups'.
// If nobody else has replied in the thread after 3 business days, a
// "Follow up with [Name]" task is created.
function buildFollowUpRow_(info, aiResult) {
  const sentAt = new Date(info.timestamp);
  const name = aiResult.awaitingFrom || extractEmail_(info.recipient) || info.recipient;
  return [
    info.threadId,
    sentAt,
    info.recipient,
    name,
    info.subject,
    aiResult.requestSummary || '',
    addBusinessDays_(sentAt, FOLLOWUP_BUSINESS_DAYS),
    'Waiting',
    '',
    gmailThreadLink_(info.threadId)
  ];
}

function getFollowUpsSheet_(ss) {
  let sheet = ss.getSheetByName(FOLLOWUPS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(FOLLOWUPS_SHEET_NAME);
    sheet.getRange(1, 1, 1, FOLLOWUP_HEADERS.length).setValues([FOLLOWUP_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function recordFollowUps_(ss, rows) {
  if (rows.length === 0) return;
  const sheet = getFollowUpsSheet_(ss);

  // A newer request in the same thread replaces any older one still waiting
  const newThreadIds = rows.map(r => r[0]);
  if (sheet.getLastRow() > 1) {
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
    data.forEach((r, i) => {
      if (r[7] === 'Waiting' && newThreadIds.indexOf(String(r[0])) !== -1) {
        sheet.getRange(i + 2, 8).setValue('Superseded');
      }
    });
  }
  bulkAppendRows(sheet, rows);
  Logger.log("Logged " + rows.length + " follow-up(s) to watch.");
}

function checkFollowUps_() {
  const props = PropertiesService.getScriptProperties();
  const lastRun = Number(props.getProperty('LAST_FOLLOWUP_CHECK') || 0);
  if (Date.now() - lastRun < FOLLOWUP_CHECK_EVERY_MINUTES * 60 * 1000) return;
  props.setProperty('LAST_FOLLOWUP_CHECK', String(Date.now()));

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(FOLLOWUPS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return;

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, FOLLOWUP_HEADERS.length).getValues();
  const now = new Date();
  const taskLogRows = [];

  data.forEach((r, i) => {
    if (r[7] !== 'Waiting') return;
    const threadId = String(r[0]);
    const sentAt = new Date(r[1]);
    const rowNum = i + 2;

    let thread;
    try { thread = GmailApp.getThreadById(threadId); } catch (e) { thread = null; }
    if (!thread) { sheet.getRange(rowNum, 8).setValue('Thread Gone'); return; }

    const gotReply = thread.getMessages().some(m => m.getDate() > sentAt && !isFromMe_(m.getFrom()));
    if (gotReply) { sheet.getRange(rowNum, 8).setValue('Replied'); return; }

    if (now < new Date(r[6])) return; // not due yet

    const title = 'Follow up with ' + r[3];
    const notes = emailHeaderLine_(r[4], sentAt) + '\n\nNo reply yet.' +
      (r[5] ? '\nYou asked: ' + r[5] : '');
    const taskId = createGoogleTask(title, notes, '');
    sheet.getRange(rowNum, 8, 1, 2).setValues([['Nudged', taskId]]);

    if (taskId) {
      // Also log it in 'Extracted Tasks'
      taskLogRows.push([Utilities.getUuid(), threadId, title, notes, '', 'Medium', true, taskId, r[9], '', new Date()]);
    }
  });

  if (taskLogRows.length > 0) {
    const tasksSheet = ss.getSheetByName(TASKS_SHEET_NAME);
    ensureHeaders_(tasksSheet, TASKS_EXTRA_HEADERS);
    bulkAppendRows(tasksSheet, taskLogRows);
    Logger.log("Created " + taskLogRows.length + " follow-up nudge task(s).");
  }
}

function addBusinessDays_(date, days) {
  const d = new Date(date.getTime());
  let added = 0;
  while (added < days) {
    d.setDate(d.getDate() + 1);
    const dow = d.getDay(); // 0 = Sun, 6 = Sat
    if (dow !== 0 && dow !== 6) added++;
  }
  return d;
}

// ==========================================
// MEETING PREP BRIEFINGS (STAGE 7)
// ==========================================
// When an email confirms an upcoming meeting, gather past emails and Drive files
// involving that person, have the AI summarise them, and create a
// "Prep for [meeting]" Google Task due on the meeting day. The calendar event
// itself is NOT changed (so other guests never see your notes).
// Returns a task-log row, or null.
function createMeetingPrepTask_(info, aiResult) {
  try {
    const personEmail = extractEmail_(aiResult.meetingWith) ||
      extractEmail_(info.direction === 'Inbound' ? info.sender : info.recipient);
    if (!personEmail || personEmail === String(MY_EMAIL).toLowerCase()) return null;

    const meetingDate = parseLocalDateTime_(aiResult.meetingStart);
    if (!meetingDate) return null;
    const todayStart = new Date(); todayStart.setHours(0, 0, 0, 0);
    if (meetingDate < todayStart) return null; // already happened

    // One prep task per person per meeting day
    const dayStr = Utilities.formatDate(meetingDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const props = PropertiesService.getScriptProperties();
    const markerKey = PREP_MARKER_PREFIX + personEmail + '_' + dayStr;
    if (props.getProperty(markerKey)) return null;

    const event = findCalendarEvent_(meetingDate, personEmail, aiResult.meetingTitle);
    const pastEmails = gatherPastEmails_(personEmail, info.threadId);
    const files = gatherSharedFiles_(personEmail);

    const summary = summariseMeetingContext_(aiResult, personEmail, pastEmails, files) ||
                    '(AI summary unavailable. See the emails and files below.)';

    const meetingTitle = aiResult.meetingTitle || (event ? event.getTitle() : 'meeting');
    const title = 'Prep for ' + meetingTitle + ' with ' + senderName_(info.direction === 'Inbound' ? info.sender : personEmail);
    const when = event
      ? Utilities.formatDate(event.getStartTime(), Session.getScriptTimeZone(), 'EEE d MMM, h:mm a')
      : aiResult.meetingStart;

    let notes = emailHeaderLine_(info.subject, info.timestamp) + '\n\n🗓 ' + when + (event ? '\n' + calendarEventLink_(event) : '\n(Not found in your calendar yet)') +
                '\n\n📝 Prep note:\n' + summary;
    if (pastEmails.length) notes += '\n\n✉️ Recent emails:\n' + pastEmails.slice(0, 5).map(e => '• ' + e.subject + ': ' + e.link).join('\n');
    if (files.length) notes += '\n\n📁 Files:\n' + files.slice(0, 5).map(f => '• ' + f.name + ': ' + f.url).join('\n');

    const emailLink = gmailThreadLink_(info.threadId);
    const taskId = createGoogleTask(title.substring(0, 200), notes.substring(0, 8000), dayStr);
    if (!taskId) return null;

    props.setProperty(markerKey, String(Date.now()));
    Logger.log("Meeting prep task created: " + title);
    return [Utilities.getUuid(), info.threadId, title, notes, dayStr, 'Medium', true, taskId, emailLink, '', new Date()];
  } catch (e) {
    Logger.log("Meeting prep error: " + e.toString());
    return null;
  }
}

// 'YYYY-MM-DDTHH:MM' or 'YYYY-MM-DD' in the script's time zone
function parseLocalDateTime_(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2}))?/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4] || 9), Number(m[5] || 0));
}

// Looks for the event on that day: guest email first, then title words
function findCalendarEvent_(date, personEmail, title) {
  const start = new Date(date); start.setHours(0, 0, 0, 0);
  const end = new Date(start); end.setDate(end.getDate() + 1);
  const events = CalendarApp.getDefaultCalendar().getEvents(start, end);
  const byGuest = events.filter(ev => ev.getGuestList().some(g => g.getEmail().toLowerCase() === personEmail));
  if (byGuest.length) return byGuest[0];
  const words = String(title || '').toLowerCase().split(/\W+/).filter(w => w.length > 3);
  return events.filter(ev => words.some(w => ev.getTitle().toLowerCase().indexOf(w) !== -1))[0] || null;
}

function calendarEventLink_(event) {
  const eid = Utilities.base64Encode(event.getId().split('@')[0] + ' ' + CalendarApp.getDefaultCalendar().getId())
    .replace(/=+$/, '');
  return 'https://www.google.com/calendar/event?eid=' + eid;
}

function gatherPastEmails_(personEmail, excludeThreadId) {
  const threads = GmailApp.search('from:' + personEmail + ' OR to:' + personEmail, 0, PREP_CONTEXT_EMAILS + 1);
  return threads
    .filter(t => t.getId() !== excludeThreadId)
    .slice(0, PREP_CONTEXT_EMAILS)
    .map(t => {
      const last = t.getMessages().pop();
      return {
        subject: t.getFirstMessageSubject() || '(No Subject)',
        date: Utilities.formatDate(last.getDate(), Session.getScriptTimeZone(), 'd MMM yyyy'),
        snippet: last.getPlainBody().replace(/\s+/g, ' ').trim().substring(0, 400),
        link: gmailThreadLink_(t.getId())
      };
    });
}

function gatherSharedFiles_(personEmail) {
  const files = [];
  try {
    const q = "trashed = false and ('" + personEmail + "' in owners or '" + personEmail + "' in writers or '" +
              personEmail + "' in readers)";
    const it = DriveApp.searchFiles(q);
    while (it.hasNext() && files.length < PREP_CONTEXT_FILES) {
      const f = it.next();
      files.push({ name: f.getName(), url: f.getUrl(),
                   updated: Utilities.formatDate(f.getLastUpdated(), Session.getScriptTimeZone(), 'd MMM yyyy') });
    }
  } catch (e) {
    Logger.log("Drive search error: " + e.toString());
  }
  return files;
}

function summariseMeetingContext_(aiResult, personEmail, pastEmails, files) {
  if (pastEmails.length === 0 && files.length === 0) return 'No earlier emails or shared files with ' + personEmail + '.';
  const prompt =
    "Write a short meeting prep note for " + MY_EMAIL + ".\n" +
    "Meeting: " + (aiResult.meetingTitle || 'meeting') + " with " + personEmail + " on " + aiResult.meetingStart + ".\n" +
    "Using ONLY the context below, give: (1) who they are / the relationship in one line, " +
    "(2) 3-5 bullet points of relevant history, open items and commitments, (3) 2-3 suggested talking points. " +
    "Plain text, under 180 words, no markdown headings.\n\n" +
    "Past emails:\n" + pastEmails.map(e => '- [' + e.date + '] ' + e.subject + ': ' + e.snippet).join('\n') +
    "\n\nShared Drive files:\n" + (files.map(f => '- ' + f.name + ' (updated ' + f.updated + ')').join('\n') || '- none');

  let text = callAiText_(prompt, PRIMARY_API_KEY);
  if (!text && BACKUP_API_KEY) text = callAiText_(prompt, BACKUP_API_KEY);
  return text;
}

// Plain-text AI call (no JSON schema), routed by key type like the batch call
function callAiText_(prompt, apiKey) {
  const key = (apiKey || '').trim();
  if (!key) return '';
  try {
    if (key.indexOf('sk-ant-') === 0) {
      const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
        method: 'post',
        contentType: 'application/json',
        headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
        payload: JSON.stringify({
          model: CLAUDE_MODEL,
          max_tokens: 4000,
          output_config: { effort: 'low' },
          messages: [{ role: 'user', content: prompt }]
        }),
        muteHttpExceptions: true
      });
      if (res.getResponseCode() !== 200) {
        Logger.log("Claude text HTTP " + res.getResponseCode() + ": " + res.getContentText().substring(0, 300));
        return '';
      }
      const json = JSON.parse(res.getContentText());
      if (json.stop_reason !== 'end_turn') return '';
      return json.content.filter(b => b.type === 'text').map(b => b.text).join('\n').trim();
    }

    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + GEMINI_MODEL + ':generateContent', {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': key },
      payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }],
                                generationConfig: { thinkingConfig: { thinkingBudget: 0 } } }),
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) {
      Logger.log("Gemini text HTTP " + res.getResponseCode() + ": " + res.getContentText().substring(0, 300));
      return '';
    }
    const parts = JSON.parse(res.getContentText()).candidates[0].content.parts;
    return parts.filter(p => p.text && !p.thought).map(p => p.text).join('\n').trim();
  } catch (e) {
    Logger.log("AI text error: " + e.toString());
    return '';
  }
}

// ==========================================
// FEEDBACK LOOP FOR AI ACCURACY (STAGE 6)
// ==========================================
// How to correct the AI:
//  - 'Extracted Tasks' sheet: fill in Correct Title (L), Correct Priority (M),
//    Should Be Task? (N: Y/N) and/or Correction Note (O) on a bad task.
//  - 'Emails Log' sheet: on an email that SHOULD have made a task, put Y in
//    'Should Be Task? (Y/N)' (J), plus optionally Correct Title (K) / Correct Priority (L).
//  - Renaming a task in Google Tasks is picked up automatically as a title correction.
// Once an hour, new corrections are copied into the 'AI Corrections' sheet (and marked
// 'Learned'). The most recent ones are added to every AI prompt as examples.
function learnFromCorrections_() {
  const props = PropertiesService.getScriptProperties();
  const lastRun = Number(props.getProperty('LAST_CORRECTION_CHECK') || 0);
  if (Date.now() - lastRun < CORRECTION_CHECK_EVERY_MINUTES * 60 * 1000) return;
  props.setProperty('LAST_CORRECTION_CHECK', String(Date.now()));

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tasksSheet = ss.getSheetByName(TASKS_SHEET_NAME);
  const emailsSheet = ss.getSheetByName(EMAILS_SHEET_NAME);
  if (!tasksSheet || !emailsSheet) return;
  ensureHeaders_(tasksSheet, TASKS_EXTRA_HEADERS);
  ensureHeaders_(emailsSheet, EMAILS_EXTRA_HEADERS);
  addCorrectionDropdowns_(tasksSheet, emailsSheet);

  // Subject + snippet for each thread, from the Emails Log (latest row wins)
  const emailInfo = {};
  const emailRows = emailsSheet.getLastRow() > 1
    ? emailsSheet.getRange(2, 1, emailsSheet.getLastRow() - 1, 13).getValues() : [];
  emailRows.forEach(r => {
    emailInfo[String(r[0])] = { subject: r[4], snippet: String(r[5]).substring(0, 300) };
  });

  const learned = [];
  const nowStamp = new Date();

  // A. Google Tasks renames -> title corrections, then B. harvest task corrections
  if (tasksSheet.getLastRow() > 1) {
    const range = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, 16);
    const rows = range.getValues();
    const cutoff = Date.now() - TASK_EDIT_LOOKBACK_DAYS * 24 * 60 * 60 * 1000;
    let changed = false;

    rows.forEach(r => {
      const aiTitle = String(r[2]), taskId = String(r[7] || '');
      const created = r[10] instanceof Date ? r[10].getTime() : 0;
      const isScriptMade = /^(Review attachment|Follow up with|Prep for )/.test(aiTitle);

      if (taskId && !isScriptMade && !r[11] && !r[15] && created >= cutoff) {
        const current = getTaskTitle_(taskId);
        if (current && current.trim() !== aiTitle.trim()) {
          r[11] = current.trim();
          r[14] = r[14] || 'Auto: renamed in Google Tasks';
          changed = true;
        }
      }

      const hasCorrection = r[11] || r[12] || r[13] || r[14];
      if (hasCorrection && !r[15] && !isScriptMade) {
        const info = emailInfo[String(r[1])] || {};
        learned.push([nowStamp, r[1], info.subject || '', info.snippet || r[3], aiTitle, r[5],
                      r[11] || '', r[12] || '', normaliseYesNo_(r[13]), r[14] || '']);
        r[15] = nowStamp;
        changed = true;
      }
    });
    if (changed) range.setValues(rows);
  }

  // C. Emails the AI ignored that should have been tasks
  if (emailRows.length > 0) {
    const range = emailsSheet.getRange(2, 10, emailRows.length, 4);
    const marks = range.getValues();
    let changed = false;
    marks.forEach((m, i) => {
      const r = emailRows[i];
      const hasCorrection = m[0] || m[1] || m[2];
      if (!hasCorrection || m[3]) return;
      learned.push([nowStamp, r[0], r[4], String(r[5]).substring(0, 300),
                    r[7] === true ? '(task created)' : '(no task)', '',
                    m[1] || '', m[2] || '', normaliseYesNo_(m[0]), '']);
      m[3] = nowStamp;
      changed = true;
    });
    if (changed) range.setValues(marks);
  }

  if (learned.length > 0) {
    bulkAppendRows(getCorrectionsSheet_(ss), learned);
    CacheService.getScriptCache().remove('FEW_SHOT');
    Logger.log("Learned " + learned.length + " new correction(s).");
  }
}

function getCorrectionsSheet_(ss) {
  let sheet = ss.getSheetByName(CORRECTIONS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CORRECTIONS_SHEET_NAME);
    sheet.getRange(1, 1, 1, CORRECTION_HEADERS.length).setValues([CORRECTION_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// Dropdowns make corrections quick and consistent (added once)
function addCorrectionDropdowns_(tasksSheet, emailsSheet) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('CORRECTION_DROPDOWNS_ADDED')) return;
  const yesNo = SpreadsheetApp.newDataValidation().requireValueInList(['Y', 'N'], true).setAllowInvalid(true).build();
  const priority = SpreadsheetApp.newDataValidation().requireValueInList(['High', 'Medium', 'Low'], true).setAllowInvalid(true).build();
  tasksSheet.getRange('M2:M').setDataValidation(priority);
  tasksSheet.getRange('N2:N').setDataValidation(yesNo);
  emailsSheet.getRange('J2:J').setDataValidation(yesNo);
  emailsSheet.getRange('L2:L').setDataValidation(priority);
  props.setProperty('CORRECTION_DROPDOWNS_ADDED', 'yes');
}

function getTaskTitle_(taskId) {
  try {
    const t = Tasks.Tasks.get('@default', taskId);
    return t.deleted ? '' : (t.title || '');
  } catch (e) {
    return '';
  }
}

function normaliseYesNo_(v) {
  const s = String(v || '').trim().toUpperCase();
  if (s === 'Y' || s === 'YES' || s === 'TRUE') return 'Yes';
  if (s === 'N' || s === 'NO' || s === 'FALSE') return 'No';
  return '';
}

// Builds the "learn from my corrections" part of the AI prompt (cached for an hour)
function buildFewShotSection_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('FEW_SHOT');
  if (cached !== null) return cached;

  let section = '';
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(CORRECTIONS_SHEET_NAME);
    if (sheet && sheet.getLastRow() > 1) {
      const count = Math.min(MAX_FEW_SHOT_EXAMPLES, sheet.getLastRow() - 1);
      const rows = sheet.getRange(sheet.getLastRow() - count + 1, 1, count, CORRECTION_HEADERS.length).getValues();
      const lines = rows.map(r => {
        const parts = [];
        if (r[8] === 'No') parts.push('should NOT have been a task');
        if (r[8] === 'Yes') parts.push('SHOULD have been a task');
        if (r[6]) parts.push('better title: "' + r[6] + '"');
        if (r[7]) parts.push('correct priority: ' + r[7]);
        if (r[9]) parts.push('note: ' + r[9]);
        return '- Email "' + r[2] + '" (' + String(r[3]).substring(0, 160).replace(/\s+/g, ' ') + '). ' +
               'You said: ' + (r[4] || '(no task)') + (r[5] ? ' [' + r[5] + ']' : '') + '. ' +
               'User correction: ' + (parts.join('; ') || 'see note') + '.';
      });
      section = "Learn from the user's past corrections of your results. Apply the same preferences to similar emails:\n" +
                lines.join('\n') + "\n\n";
    }
  } catch (e) {
    Logger.log("Few-shot load error: " + e.toString());
  }
  cache.put('FEW_SHOT', section, 3600);
  return section;
}

// ==========================================
// DAILY MORNING DIGEST (STAGE 5)
// ==========================================
// Run setupMorningDigestTrigger() ONCE from the editor to schedule the 7:30 AM email.
// (Google runs daily triggers within about 15 minutes of the chosen time.)
function setupMorningDigestTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendMorningDigest')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendMorningDigest')
    .timeBased()
    .everyDays(1)
    .atHour(DIGEST_HOUR)
    .nearMinute(DIGEST_MINUTE)
    .inTimezone(Session.getScriptTimeZone())
    .create();
  Logger.log("Morning digest scheduled for about " + DIGEST_HOUR + ":" + DIGEST_MINUTE + " daily.");
}

function sendMorningDigest() {
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  // 1. Open tasks from Google Tasks: overdue and due today
  const openTasks = listOpenTasks_();
  // Subtasks are left out: their parent task already represents the job
  const overdue = openTasks.filter(t => !t.parent && t.due && t.due.slice(0, 10) < todayStr);
  const dueToday = openTasks.filter(t => !t.parent && t.due && t.due.slice(0, 10) === todayStr);
  const openIds = {};
  openTasks.forEach(t => { openIds[t.id] = true; });

  // 2. High-priority tasks created in the last 24 hours that are still open
  const sinceMs = now.getTime() - 24 * 60 * 60 * 1000;
  const newHigh = [];
  const emailLinkByTaskId = {}; // task notes no longer hold the email link; the sheet does
  const tasksSheet = ss.getSheetByName(TASKS_SHEET_NAME);
  if (tasksSheet && tasksSheet.getLastRow() > 1) {
    const width = Math.min(17, tasksSheet.getLastColumn());
    tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, width).getValues().forEach(r => {
      if (r[7] && r[8]) emailLinkByTaskId[String(r[7])] = String(r[8]);
      const created = r[10] instanceof Date ? r[10].getTime() : 0;
      const isSubtask = Boolean(r[16]);
      if (created >= sinceMs && !isSubtask && r[5] === 'High' && openIds[String(r[7])]) {
        newHigh.push({ title: r[2], link: r[8] });
      }
    });
  }

  // 3. Follow-ups: still waiting, and nudged in the last 24 hours
  const waiting = [];
  const fuSheet = ss.getSheetByName(FOLLOWUPS_SHEET_NAME);
  if (fuSheet && fuSheet.getLastRow() > 1) {
    fuSheet.getRange(2, 1, fuSheet.getLastRow() - 1, FOLLOWUP_HEADERS.length).getValues().forEach(r => {
      if (r[7] === 'Waiting') {
        waiting.push({ title: r[3] + ': ' + (r[5] || r[4]),
                       link: r[9],
                       extra: 'nudge ' + Utilities.formatDate(new Date(r[6]), tz, 'EEE d MMM') });
      }
    });
  }

  const sections = [
    { heading: '🔥 New high-priority tasks (last 24h)', items: newHigh },
    { heading: '⏰ Overdue', items: overdue.map(t => taskToItem_(t, emailLinkByTaskId)) },
    { heading: '📅 Due today', items: dueToday.map(t => taskToItem_(t, emailLinkByTaskId)) },
    { heading: '⏳ Waiting on replies', items: waiting }
  ];

  const total = sections.reduce((n, s) => n + s.items.length, 0);
  const dateLabel = Utilities.formatDate(now, tz, 'EEEE d MMMM');
  const subject = DIGEST_SUBJECT + ' – ' + dateLabel +
                  (overdue.length ? ' (' + overdue.length + ' overdue)' : '');

  let html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#222">' +
             '<h2 style="margin:0 0 4px">Good morning ☀️</h2>' +
             '<p style="margin:0 0 16px;color:#666">' + escapeHtml_(dateLabel) + ' · ' +
             openTasks.length + ' open task(s)</p>';
  let text = 'Good morning. ' + dateLabel + ' · ' + openTasks.length + ' open task(s)\n';

  sections.forEach(s => {
    html += '<h3 style="margin:16px 0 6px">' + s.heading + ' (' + s.items.length + ')</h3>';
    text += '\n' + s.heading + ' (' + s.items.length + ')\n';
    if (s.items.length === 0) {
      html += '<p style="margin:0;color:#999">Nothing here.</p>';
      return;
    }
    html += '<ul style="margin:0;padding-left:20px">';
    s.items.slice(0, 25).forEach(item => {
      const label = escapeHtml_(item.title) + (item.extra ? ' <span style="color:#999">(' + escapeHtml_(item.extra) + ')</span>' : '');
      html += '<li style="margin:3px 0">' + (item.link ? '<a href="' + escapeHtml_(item.link) + '">' + label + '</a>' : label) + '</li>';
      text += '- ' + item.title + (item.extra ? ' (' + item.extra + ')' : '') + '\n';
    });
    html += '</ul>';
  });

  html += '<p style="margin-top:20px"><a href="https://tasks.google.com/">Open Google Tasks</a></p></div>';

  GmailApp.sendEmail(MY_EMAIL, subject, text, { htmlBody: html, name: 'SparkDo Mail' });
  Logger.log("Morning digest sent (" + total + " item(s)).");
}

function listOpenTasks_() {
  const all = [];
  let pageToken;
  do {
    const res = Tasks.Tasks.list('@default', { showCompleted: false, maxResults: 100, pageToken: pageToken });
    (res.items || []).forEach(t => all.push(t));
    pageToken = res.nextPageToken;
  } while (pageToken);
  return all;
}

function taskToItem_(t, emailLinkByTaskId) {
  // Older tasks have the link in their notes; newer ones only in the 'Extracted Tasks' sheet
  const linkMatch = String(t.notes || '').match(/https:\/\/mail\.google\.com\/\S+/);
  return {
    title: t.title,
    link: (emailLinkByTaskId && emailLinkByTaskId[t.id]) || (linkMatch ? linkMatch[0] : ''),
    extra: t.due ? 'due ' + t.due.slice(0, 10) : ''
  };
}

function escapeHtml_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// ==========================================
// ATTACHMENT EXTRACTION (STAGE 3)
// ==========================================
// Saves real attachments from messages that arrived since the thread was last processed
// (received mail only) to Drive, one folder per email:
//   SparkDo Mail Attachments / YYYY-MM / <email thread ID> / file
// Returns { names, folderUrl }, or null if nothing was saved. Files stay private to you.
function saveNewAttachments_(info) {
  const names = [];
  let emailFolder = null;
  try {
    const messages = info.thread.getMessages();
    let startIdx = 0;
    if (info.previousMessageId) {
      const prevIdx = messages.findIndex(m => m.getId() === info.previousMessageId);
      startIdx = prevIdx + 1;
    }
    // Never reach further back than the 2 messages the AI read
    startIdx = Math.max(startIdx, messages.length - 2);

    messages.slice(startIdx).forEach(msg => {
      if (isFromMe_(msg.getFrom())) return;
      msg.getAttachments({ includeInlineImages: false, includeAttachments: true }).forEach(att => {
        if (!isRealAttachment_(att)) return;
        if (!emailFolder) emailFolder = getEmailFolder_(msg.getDate(), info);
        const file = emailFolder.createFile(att.copyBlob()).setName(att.getName());
        file.setDescription('From: ' + msg.getFrom() + '\nSubject: ' + msg.getSubject() +
                            '\nEmail: ' + gmailThreadLink_(info.threadId));
        names.push(att.getName());
      });
    });
    if (names.length > 0) Logger.log("Saved " + names.length + " attachment(s) to Drive.");
  } catch (e) {
    Logger.log("Attachment save error: " + e.toString());
  }
  return names.length > 0 ? { names: names, folderUrl: emailFolder.getUrl() } : null;
}

// SparkDo Mail Attachments / YYYY-MM / <thread ID>. Later replies in the same thread
// (in the same month) add their files to the same folder.
function getEmailFolder_(date, info) {
  const monthFolder = getMonthFolder_(date);
  const existing = monthFolder.getFoldersByName(info.threadId);
  if (existing.hasNext()) return existing.next();
  const folder = monthFolder.createFolder(info.threadId);
  folder.setDescription('Subject: ' + info.subject + '\nFrom: ' + info.sender);
  return folder;
}

// "📁 Attachments (3): <folder link>" for task notes ('' if nothing was saved)
function attachmentsNote_(saved) {
  if (!saved) return '';
  return '📁 Attachments (' + saved.names.length + '): ' + saved.names.join(', ') + '\n' + saved.folderUrl;
}

// First line of a task's notes: the email's subject and when it was sent
function emailHeaderLine_(subject, when) {
  const date = when instanceof Date ? when : new Date(when);
  const time = isNaN(date.getTime()) ? '' :
    ' · ' + Utilities.formatDate(date, Session.getScriptTimeZone(), 'EEE d MMM, h:mm a');
  return '✉️ ' + (subject || '(No Subject)') + time;
}

// For received emails that have attachments but no other task.
// Saves the files and creates "Review attachments from [Name]". Returns the task-log row, or null.
function createAttachmentsTask_(info) {
  const saved = saveNewAttachments_(info);
  if (!saved) return null;

  const fromName = senderName_(info.sender);
  const title = 'Review attachment' + (saved.names.length > 1 ? 's' : '') + ' from ' + fromName +
                ': ' + saved.names.join(', ').substring(0, 80);
  const notes = emailHeaderLine_(info.subject, info.timestamp) + '\n\n' + attachmentsNote_(saved);
  const emailLink = gmailThreadLink_(info.threadId);
  const taskId = createGoogleTask(title, notes, '');
  if (!taskId) return null;

  Logger.log("Attachments task created: " + title);
  return [Utilities.getUuid(), info.threadId, title, notes, '', 'Low', true, taskId, emailLink,
          saved.folderUrl, new Date()];
}

// "Jane Smith <jane@x.com>" -> "Jane Smith"; bare address -> address
function senderName_(fromHeader) {
  const s = String(fromHeader);
  const name = s.replace(/<[^>]*>/, '').replace(/"/g, '').trim();
  return name || extractEmail_(s) || s;
}

function isRealAttachment_(att) {
  const name = att.getName() || '';
  const type = att.getContentType() || '';
  if (!name || SKIP_ATTACHMENT_TYPES.test(name) || /calendar|pkcs7|vcard/i.test(type)) return false;
  if (type.indexOf('image/') === 0) {
    if (att.getSize() < MIN_IMAGE_BYTES) return false;      // logos, social icons
    if (SKIP_ATTACHMENT_NAMES.test(name)) return false;      // image001.png etc.
  }
  return true;
}

function getMonthFolder_(date) {
  const props = PropertiesService.getScriptProperties();
  let root = null;
  const rootId = props.getProperty('ATTACHMENTS_FOLDER_ID');
  if (rootId) {
    try { root = DriveApp.getFolderById(rootId); if (root.isTrashed()) root = null; } catch (e) { root = null; }
  }
  if (!root) {
    root = DriveApp.createFolder(ATTACHMENTS_FOLDER_NAME);
    props.setProperty('ATTACHMENTS_FOLDER_ID', root.getId());
  }
  const monthName = Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM');
  const existing = root.getFoldersByName(monthName);
  return existing.hasNext() ? existing.next() : root.createFolder(monthName);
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
  return "You are an executive assistant for " + MY_EMAIL + ". Analyze the following array of email threads and determine for EACH thread whether there are clear, actionable to-do tasks specifically for " + MY_EMAIL + ".\n\n" +
    "Rules:\n" +
    "- Inbound emails: Look for direct requests, questions needing a reply, or tasks assigned to " + MY_EMAIL + ". Ignore newsletters, receipts, promotions, and purely informational FYIs.\n" +
    "- isBulkMail=true means the email was sent to a mailing list. It is usually a newsletter, but invoices due, bookings, account problems and client-system notifications can still need action.\n" +
    "- Outbound emails: Look for promises or commitments " + MY_EMAIL + " made to do something (e.g., 'I will send that tomorrow'). Ignore emails where " + MY_EMAIL + " is only delegating work to someone else.\n" +
    "- isNewsletter: true ONLY for newsletters, marketing, promotions or content digests with nothing personal or transactional. Receipts, invoices, bills, bookings, shipping, security/account alerts, and anything from a real person are NOT newsletters.\n" +
    "- awaitingReply: true ONLY for Outbound emails where " + MY_EMAIL + " asks someone else for something (information, a document, a decision, an answer, a quote) and is waiting on them. Not for thank-yous, FYIs or emails that close a conversation. Then set awaitingFrom to the person's first name (or email if no name) and requestSummary to a short description of what was asked; otherwise use empty strings.\n" +
    "- meetingConfirmed: true ONLY when the latest message confirms or accepts a specific upcoming meeting/call (date agreed). Then set meetingTitle (short), meetingStart as local 'YYYY-MM-DDTHH:MM' (or 'YYYY-MM-DD' if no time), and meetingWith as the other person's email address. Otherwise use false and empty strings.\n" +
    "- tasks: at most ONE task per email (an array with a single item), covering every action for " + MY_EMAIL + " in it:\n" +
    "  * A single request -> ONE task with no subtasks.\n" +
    "  * Several requests or steps (separate asks, or a numbered/bulleted checklist) -> ONE task whose title names the overall job (e.g. 'Action Sam's website requests'), with each request or step as a short verb-first subtask. At most " + MAX_SUBTASKS_PER_TASK + " subtasks; group small related items together rather than listing every tiny detail. Use the earliest deadline as dueDate and the highest priority. Put any per-item deadlines in the subtask text.\n" +
    "  * Do not invent subtasks for a simple request.\n" +
    "  * existingTasks lists tasks already created from earlier messages in this thread. Do NOT return those again; only return tasks for NEW requests. If there is nothing new, set actionRequired to false.\n" +
    "  * If actionRequired is false, tasks must be an empty array.\n" +
    "- Return one result for EVERY threadId in the input.\n" +
    "- Return ONLY valid JSON with NO markdown code fences or extra text, using this exact schema:\n" +
    '{\n' +
    '  "results": [\n' +
    '    {\n' +
    '      "threadId": "exact threadId from input",\n' +
    '      "actionRequired": boolean,\n' +
    '      "tasks": [\n' +
    '        {\n' +
    '          "title": "Verb-first concise task title",\n' +
    '          "notes": "Brief context summary (or empty string)",\n' +
    '          "dueDate": "YYYY-MM-DD based on email timestamp if a deadline is mentioned, otherwise empty string",\n' +
    '          "priority": "High, Medium, or Low",\n' +
    '          "subtasks": ["Verb-first step", "..."]\n' +
    '        }\n' +
    '      ],\n' +
    '      "isNewsletter": boolean,\n' +
    '      "awaitingReply": boolean,\n' +
    '      "awaitingFrom": "First name of the person asked (or empty string)",\n' +
    '      "requestSummary": "What was asked for (or empty string)",\n' +
    '      "meetingConfirmed": boolean,\n' +
    '      "meetingTitle": "Short meeting name (or empty string)",\n' +
    '      "meetingStart": "YYYY-MM-DDTHH:MM or YYYY-MM-DD (or empty string)",\n' +
    '      "meetingWith": "Other person\'s email address (or empty string)"\n' +
    '    }\n' +
    '  ]\n' +
    '}\n\n' +
    buildFewShotSection_() +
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
          tasks: {
            type: "array",
            items: {
              type: "object",
              properties: {
                title: { type: "string" },
                notes: { type: "string" },
                dueDate: { type: "string" },
                priority: { type: "string", enum: ["High", "Medium", "Low"] },
                subtasks: { type: "array", items: { type: "string" } }
              },
              required: ["title", "notes", "dueDate", "priority", "subtasks"],
              additionalProperties: false
            }
          },
          isNewsletter: { type: "boolean" },
          awaitingReply: { type: "boolean" },
          awaitingFrom: { type: "string" },
          requestSummary: { type: "string" },
          meetingConfirmed: { type: "boolean" },
          meetingTitle: { type: "string" },
          meetingStart: { type: "string" },
          meetingWith: { type: "string" }
        },
        required: ["threadId", "actionRequired", "tasks",
                   "isNewsletter", "awaitingReply", "awaitingFrom", "requestSummary",
                   "meetingConfirmed", "meetingTitle", "meetingStart", "meetingWith"],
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

// Fallback for when the script is attached to the Sheet itself
function activeSpreadsheetId_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Add SPREADSHEET_ID under Project Settings > Script Properties.");
  return ss.getId();
}

function isFromMe_(fromHeader) {
  return String(fromHeader).toLowerCase().indexOf(String(MY_EMAIL).toLowerCase()) !== -1;
}

function bulkAppendRows(sheet, rows) {
  if (!sheet || !rows || rows.length === 0) return;
  // Rows can differ in length (e.g. subtasks fill an extra column); pad them to match
  const width = Math.max.apply(null, rows.map(r => r.length));
  const padded = rows.map(r => r.length === width ? r : r.concat(new Array(width - r.length).fill('')));
  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, padded.length, width).setValues(padded);
}

// Opens the thread in the inbox view, in the right Gmail account even if you're signed in to several
function gmailThreadLink_(threadId) {
  return 'https://mail.google.com/mail/u/' + encodeURIComponent(MY_EMAIL) + '/#inbox/' + threadId;
}

// Columns added after the original 7 in 'Extracted Tasks' (A-G). Later stages append here.
const TASKS_EXTRA_HEADERS = { 8: 'Task ID', 9: 'Email Link', 10: 'Attachments', 11: 'Created At',
                              12: 'Correct Title', 13: 'Correct Priority', 14: 'Should Be Task? (Y/N)',
                              15: 'Correction Note', 16: 'Learned', 17: 'Parent Task ID' };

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

// Returns the new task's ID, or '' if it failed.
// position (optional): { parent: taskId } makes a subtask; { previous: taskId } places it after that task.
function createGoogleTask(title, notes, dueDate, position) {
  try {
    const taskResource = { title: title, notes: notes || '' };
    if (dueDate && dueDate !== "") {
      const parsedDate = new Date(dueDate);
      if (!isNaN(parsedDate.getTime())) {
        taskResource.due = parsedDate.toISOString();
      }
    }
    const placement = {};
    if (position && position.parent) placement.parent = position.parent;
    if (position && position.previous) placement.previous = position.previous;
    const created = Tasks.Tasks.insert(taskResource, '@default', placement);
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

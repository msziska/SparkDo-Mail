# SparkDo Mail

AI email assistant for Gmail, built in Google Apps Script. It reads new mail,
logs it to a Google Sheet, and turns anything actionable into Google Tasks.

Runs as the **Task Sync** Apps Script project, attached to the log Sheet.
The code lives in `Code.js`; changes are tracked with git (GitHub: msziska) and
uploaded to Google with [clasp](https://github.com/google/clasp).

## Features

| Feature | What it does |
|---|---|
| Task extraction | Claude or Gemini reads new threads and creates Google Tasks for real to-dos |
| One task per email | Each email becomes at most one task. Several requests or checklist steps become its subtasks (up to 10, sharing the task's earliest due date and highest priority). Replies only add a task for new requests |
| Email details | Each task's notes start with the email's subject and the time it was sent (the email link is kept in the *Extracted Tasks* sheet) |
| Newsletter archiving | Safe newsletters are labelled `Newsletters` and archived (only mailing-list mail the AI calls a newsletter, with no task, from a sender you've never emailed) |
| Attachments | Real attachments from received mail are saved to Drive `SparkDo Mail Attachments/YYYY-MM/<email thread ID>`, one folder per email; the task links that folder, or a "Review attachments" task is created |
| Follow-up nudges | When you ask someone for something and nobody replies within 3 business days, a "Follow up with [Name]" task is created |
| Morning digest | ~7:30 AM email: overdue, due today, latest tasks (new in last 24h), waiting on replies |
| Learns from corrections | Your corrections in the Sheet (and task renames) are fed back to the AI as examples |
| Meeting prep | When a meeting is confirmed, a "Prep for…" task with an AI summary of past emails and shared files |

## Sheets (in the log spreadsheet)

| Sheet | Contents |
|---|---|
| Emails Log | Every processed thread. Columns J–L are for corrections |
| Extracted Tasks | Every task and subtask created. Columns L–O are for corrections; Q (Parent Task ID) is filled for subtasks |
| Follow-Ups | Requests you're waiting on (created automatically) |
| AI Corrections | What the AI has learned (created automatically). Delete a row to make it forget |

## First-time setup in Google

In the Task Sync editor (open the Sheet, then Extensions > Apps Script):

1. **Project Settings > Script Properties**: add `PRIMARY_API_KEY` (a Claude
   `sk-ant-...` or Gemini key). Optional: `BACKUP_API_KEY`.
2. **Run `syncRecentEmailsToAppSheet` once** and approve the permissions
   (Gmail, Sheets, Tasks, Drive, Calendar).
3. **Run `setupMorningDigestTrigger` once** to schedule the morning email.
4. Make sure there's a time-driven trigger running `syncRecentEmailsToAppSheet`
   (Triggers, the clock icon, e.g. every 5 minutes).

API keys are never stored in the code (this repo is public).

## Correcting the AI

- **Bad task**, in *Extracted Tasks*: fill in Correct Title (L), Correct
  Priority (M), Should Be Task? Y/N (N), or Correction Note (O).
- **Missed task**, in *Emails Log*: put `Y` in Should Be Task? (J), plus
  optionally Correct Title (K) and Correct Priority (L).
- **Rename the task in Google Tasks**: picked up automatically within an hour.

## Settings

The `const` values at the top of `Code.js`: labels, `ARCHIVE_NEWSLETTERS`,
follow-up days, digest time, attachment filters, number of AI examples, etc.

---

## Working on the code (PowerShell)

All commands start from a **freshly opened PowerShell window**.

### Edit

```powershell
cd C:\Users\info\code\SparkDo-Mail
notepad Code.js
```

### Upload to Google

```powershell
cd C:\Users\info\code\SparkDo-Mail
clasp push --force
```

`--force` also uploads `appsscript.json` (the enabled services).
`clasp pull` downloads edits made in the online editor. **Careful:** it
overwrites local files, so commit first.

### Save changes to GitHub

```powershell
cd C:\Users\info\code\SparkDo-Mail
git status
git add -A
git commit -m "Describe what changed"
git push
```

### One-time clasp setup (per computer)

```powershell
npm install -g @google/clasp
clasp login
```

Then turn on **Google Apps Script API** at
https://script.google.com/home/usersettings while signed in to the **same Google
account** you used for `clasp login`. Allow a few minutes for it to take effect.

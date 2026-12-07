# SparkDo Mail

Google Apps Script project (**Task Sync**, attached to the log Sheet). Follow the `apps-script` skill for setup, the edit/commit/push loop and testing. The rules that matter most: commit after every change without asking, and ask before `clasp push` or `git push`.

## This project

- Runs on the **franziska@webbird.com.au** mailbox, so clasp must be signed in as franziska@.
- All code is in `Code.js`. `appsscript.json` enables the Tasks advanced service.
- Script Properties: `PRIMARY_API_KEY` (Claude `sk-ant-...` or Gemini), optional `BACKUP_API_KEY`. The repo is public.
- Triggers: `syncRecentEmailsToAppSheet` (time-driven, ~every 5 min), morning digest (`setupMorningDigestTrigger`).
- AI calls go through the existing primary/backup provider code, not new direct API calls.

## Testing

Run `syncRecentEmailsToAppSheet` in the editor, then check the *Emails Log* and *Extracted Tasks* sheets and Google Tasks.

## Keep stable

- Sheet correction columns: *Emails Log* J–L, *Extracted Tasks* L–O, and Q (Parent Task ID). Add new columns at the end only.
- Update the README's Features, Sheets and Settings tables when behaviour changes.

# SparkDo-Mail

Google Apps Script project. Code lives here and is tracked with git
(GitHub: msziska). clasp syncs it with Google.

All commands below start from a **freshly opened PowerShell window**.

## Open the project and edit the code

```powershell
cd C:\Users\info\code\SparkDo-Mail
notepad Code.js
```

Paste or edit, then save and close Notepad.

## Save your changes to GitHub

```powershell
cd C:\Users\info\code\SparkDo-Mail
git status
git add -A
git commit -m "Describe what changed"
git push
```

`git status` lists the files you changed. `git log --oneline` shows past saves.

## One-time Google setup (once per computer)

```powershell
npm install -g @google/clasp
clasp login
```

Also turn on "Google Apps Script API" at https://script.google.com/home/usersettings

## Link this folder to Google (once per project)

Existing script (find its Script ID in the Apps Script editor under Project Settings):

```powershell
cd C:\Users\info\code\SparkDo-Mail
clasp clone <SCRIPT_ID> --rootDir .
```

Or create a new one: `clasp create --type standalone --title "SparkDo-Mail" --rootDir .`

## Sync with Google

```powershell
cd C:\Users\info\code\SparkDo-Mail
clasp push          # send local code to Google
clasp pull          # fetch edits made in the online editor
clasp open-script   # open it in the browser
```

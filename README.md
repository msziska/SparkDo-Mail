# SparkDo-Mail

Google Apps Script project. Code lives here and is tracked in git, and
[clasp](https://github.com/google/clasp) syncs it with Google.

## One-time setup (per computer)

```powershell
npm install -g @google/clasp
clasp login
```

Also turn on the Apps Script API at https://script.google.com/home/usersettings

## Link this folder to an Apps Script project

New script: `clasp create --type standalone --title "SparkDo-Mail" --rootDir .`
(use `--type sheets` / `docs` / `forms` for a bound script)

Existing script: `clasp clone <scriptId> --rootDir .`

## Daily workflow

```powershell
clasp push            # upload local code to Google
clasp pull            # download edits made in the online editor
clasp open-script     # open in the browser

git add -A
git commit -m "What changed"
git push
```

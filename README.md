# Symposium Notes Generator (Apps Script)

Use Google Apps Script so docs are created as your user account (no service-account Drive limitations).

## Files

- `apps_script/Code.gs`
- `apps_script/appsscript.json`

## Setup (brief)

1. Open https://script.new and create a project.
2. Replace the default `Code.gs` with `apps_script/Code.gs`.
3. In Project Settings, enable `Show "appsscript.json" manifest file in editor`.
4. Replace manifest with `apps_script/appsscript.json`.
5. In Apps Script: `Services` -> add `Drive API` (Advanced Google Services).
6. In `Code.gs`, update `CONFIG` if needed. `OUTPUT_FOLDER_ID` is already set to your `Symposium Notes` folder.

## Run

Run `generateSymposiumDocs`.

It creates:

- `Symposium Notes` Google Doc
- A Google Form using `form_title`, `columns`, and `question_1/question_2` (also supports `question_2/question_3`)
- A new Google Sheet linked as the Form response destination

`generateSymposiumDocs()` now returns:

- `docUrl`
- `formUrl` (published URL)
- `formEditUrl`
- `sheetUrl` (linked response sheet)

## Sheet columns

Expected headers (aliases supported):

- `Video Link`
- `Name(s)`
- `Description`
- `notes_title` (optional; doc name)
- `Order` (optional)
- `Time` (optional; auto-filled from Drive video metadata when possible)
- `Secondary Links` (optional; used in Phase 2)

## Style

Output now matches your reference PDF style:

- Plain white document
- Linked presenter names followed by plain `(time, description)`
- Secondary links listed in the lower section

# Symposium Notes Generator (Google Apps Script)

This repository is Apps Script-first. The primary workflow runs inside Google Apps Script and generates Google Docs/Forms/Sheets directly in Drive.

## Repository Layout

- `Code.gs`: main generator (`generateSymposiumDocs`)
- `PostProcess.gs`: post-process workflow (`postProcessSymposiumLinksAndSurveySummary`)
- `appsscript.json`: manifest and OAuth scopes
- `plans/`: implementation plans and phase tracking

## Setup

1. Open https://script.new and create a project.
2. Replace default `Code.gs` with this repo's `Code.gs`.
3. Add `PostProcess.gs` as a second script file.
4. In Project Settings, enable `Show "appsscript.json" manifest file in editor`.
5. Replace manifest with this repo's `appsscript.json`.
6. In Apps Script `Services`, add `Drive API` (Advanced Google Services).
7. In `Code.gs`, confirm `CONFIG` values (`SHEET_ID`, optional `SHEET_NAME`, `OUTPUT_FOLDER_ID`).

## Run Workflow

1. Run `generateSymposiumDocs()`.
2. Run `postProcessSymposiumLinksAndSurveySummary()`.

## What Step 1 Does (`generateSymposiumDocs`)

- Creates a Symposium Notes Google Doc from presenter rows.
- Optionally creates a Google Form and linked response spreadsheet.
- Moves generated files to `OUTPUT_FOLDER_ID`.
- Persists artifact URLs into `Meta` sheet in the same control spreadsheet:
  - `source_doc_url`
  - `form_url`
  - `form_edit_url`
  - `response_sheet_url`
  - `last_generated_at`

## What Step 2 Does (`postProcessSymposiumLinksAndSurveySummary`)

- Reads link labels from row 2 and URLs from row 3 for columns:
  - `link_1`
  - `form_link`
  - `sheets_link`
- Reads `source_doc_url` from `Meta` sheet.
- Builds a new survey summary doc from the response spreadsheet URL in `sheets_link` row 3.
- Writes a managed links block to the absolute end of the source notes doc.
- Replaces prior managed block on rerun using markers:
  - `--- AUTO LINKS START ---`
  - `--- AUTO LINKS END ---`

The appended links are:
1. `link_1` label -> `link_1` row-3 URL
2. `form_link` label -> `form_link` row-3 URL
3. `sheets_link` label -> newly created survey summary doc URL

## Expected Control Sheet Inputs

Headers (row 1) use alias matching for core generator fields. Post-process specifically requires:
- `link_1`
- `form_link`
- `sheets_link`

For those three columns:
- Row 2: display label text
- Row 3: destination URL

## Notes

- Manifest requires Sheets write scope: `https://www.googleapis.com/auth/spreadsheets`.
- If `Meta.source_doc_url` is missing, run `generateSymposiumDocs()` first.

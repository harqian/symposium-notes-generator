# Symposium Notes Post-Process Links and Survey Summary Implementation Plan

## Overview

Implement a second, independent Apps Script workflow that post-processes an existing Symposium Notes Google Doc by appending three managed links at the absolute end, where the third link points to a newly generated survey-summary Google Doc built from Form response spreadsheet data.

This plan also adds URL persistence to a metadata tab so post-processing can target the exact previously generated Symposium Notes doc without relying on execution logs.

## Current State Analysis

The current Apps Script flow (`generateSymposiumDocs`) creates a notes doc, form, and linked response sheet, and returns/logs URLs, but it does not persist those URLs back into the source spreadsheet.

Relevant current behavior:
- Primary generation entrypoint and returned URLs: `generateSymposiumDocs()` in [apps_script/Code.gs](/Users/hq/code/symposium_notes_generator/apps_script/Code.gs:9)
- Survey form and response sheet creation: `createSurveyForm_()` in [apps_script/Code.gs](/Users/hq/code/symposium_notes_generator/apps_script/Code.gs:187)
- Doc writing pattern (App Script DocumentApp with paragraph-level styling): [apps_script/Code.gs](/Users/hq/code/symposium_notes_generator/apps_script/Code.gs:147)
- Manifest scopes currently include read-only Sheets access, which blocks writing metadata back to spreadsheet: [apps_script/appsscript.json](/Users/hq/code/symposium_notes_generator/apps_script/appsscript.json:13)

Input data conventions confirmed:
- Main control sheet has headers in row 1.
- `link_1`, `form_link`, `sheets_link` labels are in row 2 and URLs in row 3: [apps_script/symposium_notes_generator - Sheet1.csv](/Users/hq/code/symposium_notes_generator/apps_script/symposium_notes_generator%20-%20Sheet1.csv:2), [apps_script/symposium_notes_generator - Sheet1.csv](/Users/hq/code/symposium_notes_generator/apps_script/symposium_notes_generator%20-%20Sheet1.csv:3)
- Survey response sheet includes checkbox-grid columns by presenter and two paragraph response columns: [apps_script/Audience survey -- Block 1 (Responses) - Form Responses 1.csv](/Users/hq/code/symposium_notes_generator/apps_script/Audience%20survey%20--%20Block%201%20(Responses)%20-%20Form%20Responses%201.csv:1)

## Desired End State

After implementation:
1. Running `generateSymposiumDocs()` persists generated URLs into a dedicated `Meta` sheet in the same spreadsheet.
2. Running a separate post-process function:
   - Reopens the stored source Symposium Notes doc,
   - Generates a new survey-summary Google Doc from `sheets_link` row-3 URL,
   - Moves that summary doc to `OUTPUT_FOLDER_ID`,
   - Replaces any prior managed links block in the source doc,
   - Appends exactly one blank line, then 3 hyperlink lines using row-2 labels:
     - `link_1` label -> row-3 `link_1` URL
     - `form_link` label -> row-3 `form_link` URL
     - `sheets_link` label -> newly generated summary doc URL
3. Re-running post-process is idempotent for the managed block (replace, not duplicate).

Verification of end state:
- `Meta` tab contains current source doc URL after generation.
- Post-process returns/logs source + summary URLs.
- The source doc ends with one managed links block only.
- Third link navigates to newly generated summary doc (not raw responses sheet).

### Key Discoveries
- URL persistence gap exists in current implementation: [apps_script/Code.gs](/Users/hq/code/symposium_notes_generator/apps_script/Code.gs:33)
- Scope change is required to write to Sheets: [apps_script/appsscript.json](/Users/hq/code/symposium_notes_generator/apps_script/appsscript.json:16)
- Label/URL row split for link columns is stable in provided source data: [apps_script/symposium_notes_generator - Sheet1.csv](/Users/hq/code/symposium_notes_generator/apps_script/symposium_notes_generator%20-%20Sheet1.csv:2)

## What We're NOT Doing

- No changes to the existing presenter/topic parsing or primary doc content generation logic.
- No support for processing multiple symposium datasets in one run.
- No UI menu/dialog work in Apps Script editor.
- No external storage or database; metadata remains in the same Google Sheet.
- No change to form question structure beyond reading existing response columns.

## Implementation Approach

Keep the existing generation path intact and layer post-processing as a separate entrypoint in a new script file. Persist required artifact URLs into a `Meta` tab to decouple post-process from logs. Use deterministic markers to safely replace a managed links block in the source doc on each run.

## Phase 1: Manifest and Metadata Persistence

### Overview

Enable spreadsheet writes and persist generated artifact URLs so post-process has stable pointers.

### Changes Required

#### 1. Expand Sheets OAuth scope
**File**: `apps_script/appsscript.json`
**Changes**:
- Replace read-only Sheets scope with write-capable Sheets scope.

```json
"oauthScopes": [
  "https://www.googleapis.com/auth/documents",
  "https://www.googleapis.com/auth/drive",
  "https://www.googleapis.com/auth/spreadsheets"
]
```

#### 2. Add metadata sheet helpers
**File**: `apps_script/Code.gs`
**Changes**:
- Add helper to get/create `Meta` sheet in `CONFIG.SHEET_ID` spreadsheet.
- Add helper to set key/value pairs (e.g., column A key, column B value), upserting by key.
- Recommended keys:
  - `source_doc_url`
  - `form_url`
  - `form_edit_url`
  - `response_sheet_url`
  - `last_generated_at`

```javascript
function getOrCreateMetaSheet_(ss) { /* ... */ }
function upsertMetaValue_(metaSheet, key, value) { /* ... */ }
function persistGenerationArtifacts_(result) { /* ... */ }
```

#### 3. Persist artifacts from main generation flow
**File**: `apps_script/Code.gs`
**Changes**:
- In `generateSymposiumDocs()`, after result object is built, call `persistGenerationArtifacts_`.
- Keep existing returned object unchanged.

### Success Criteria

#### Automated Verification
- [x] Apps Script project saves without manifest/syntax errors.
- [x] Scope re-authorization prompt includes Sheets write access.

#### Manual Verification
- [ ] Run `generateSymposiumDocs()` once.
- [ ] Confirm `Meta` sheet is auto-created if missing.
- [ ] Confirm `source_doc_url`, `form_url`, `form_edit_url`, and `response_sheet_url` are populated.

**Implementation Note**: After completing this phase and verification passes, pause for manual confirmation before Phase 2.

---

## Phase 2: Post-Process Entrypoint and Input Resolution

### Overview

Add a separate runnable function that resolves all required inputs (source doc URL, label/url pairs, responses sheet URL) from the control spreadsheet and metadata.

### Changes Required

#### 1. Add new script file with standalone entrypoint
**File**: `apps_script/PostProcess.gs`
**Changes**:
- Add function `postProcessSymposiumLinksAndSurveySummary()` as independent run target.
- Reuse `CONFIG` from `Code.gs` (same project global scope).

```javascript
function postProcessSymposiumLinksAndSurveySummary() {
  // resolve inputs
  // build summary doc
  // replace links block in source doc
  // return result object
}
```

#### 2. Resolve control sheet link labels/URLs
**File**: `apps_script/PostProcess.gs`
**Changes**:
- Open main worksheet (`CONFIG.SHEET_NAME` or first tab).
- Locate `link_1`, `form_link`, `sheets_link` columns from header row.
- Read labels from row 2 and URLs from row 3.
- Validate non-empty required values.

```javascript
function loadPostProcessLinkInputs_() {
  // returns { link1Label, link1Url, formLabel, formUrl, sheetsLabel, sheetsUrl }
}
```

#### 3. Resolve source doc URL from `Meta`
**File**: `apps_script/PostProcess.gs`
**Changes**:
- Read key `source_doc_url` from `Meta` tab.
- Validate URL format and extract doc ID.

```javascript
function getMetaValue_(ss, key) { /* ... */ }
function extractGoogleDocId_(url) { /* ... */ }
```

### Success Criteria

#### Automated Verification
- [x] Function compiles and is selectable in Apps Script Run menu.
- [x] Invalid/missing inputs produce clear throw errors.

#### Manual Verification
- [ ] `postProcessSymposiumLinksAndSurveySummary()` reads expected row-2 labels and row-3 URLs.
- [ ] Function aborts with actionable error if `source_doc_url` is missing.

**Implementation Note**: After completing this phase and verification passes, pause for manual confirmation before Phase 3.

---

## Phase 3: Survey Summary Doc Generation

### Overview

Create a new Google Doc summarizing survey response data from the `sheets_link` responses spreadsheet, including a counts table and both free-response sections.

### Changes Required

#### 1. Parse responses sheet structure
**File**: `apps_script/PostProcess.gs`
**Changes**:
- Open responses spreadsheet by URL/ID from `sheets_link` row-3 URL.
- Use first sheet data range.
- Detect columns:
  - Checkbox-grid columns matching prefix `The following presentations have caused me to... [` and suffix `]`
  - Free-response columns matching the two prompt headers.

```javascript
function loadSurveyResponses_(responsesSheetUrl) { /* ... */ }
```

#### 2. Aggregate presenter-option counts with explicit zeros
**File**: `apps_script/PostProcess.gs`
**Changes**:
- Presenter names come from bracketed header text.
- Option list order from the source control sheet `columns` values (or fallback default from `Code.gs`).
- For each presenter x option, count selected occurrences by parsing comma-separated cell values.
- Blank responses contribute 0.

```javascript
function buildGridCounts_(responsesData, optionOrder) { /* ... */ }
```

#### 3. Create summary Google Doc
**File**: `apps_script/PostProcess.gs`
**Changes**:
- Create doc titled like `<notesTitle> - Survey Summary - <timestamp>`.
- Write:
  - Grid question title line.
  - Table with first column presenter and remaining columns options/counts.
  - Free-response section 1 heading + one paragraph per non-empty response.
  - Free-response section 2 heading + one paragraph per non-empty response.
- Apply basic style consistency (Arial 11).
- Move created summary doc to `CONFIG.OUTPUT_FOLDER_ID` via shared helper `moveFileToFolder_`.

```javascript
function createSurveySummaryDoc_(summaryPayload) { /* ... */ }
```

### Success Criteria

#### Automated Verification
- [x] Summary doc creation path runs without runtime exceptions on provided response format.
- [x] Count matrix dimensions match detected presenters x options.

#### Manual Verification
- [ ] Generated table shows numeric counts and includes explicit 0 values where no selections exist.
- [ ] Both free-response sections are present and include captured responses.
- [ ] Summary doc appears in the configured output folder.

**Implementation Note**: After completing this phase and verification passes, pause for manual confirmation before Phase 4.

---

## Phase 4: Managed End-of-Doc Links Block Replacement

### Overview

Append a controlled links block to the absolute end of the existing Symposium Notes doc, replacing any prior managed block on reruns.

### Changes Required

#### 1. Implement managed block markers and replacement
**File**: `apps_script/PostProcess.gs`
**Changes**:
- Use marker paragraphs:
  - `--- AUTO LINKS START ---`
  - `--- AUTO LINKS END ---`
- On run:
  - Scan body paragraphs for markers.
  - If found, delete inclusive block.
  - Append exactly one blank paragraph.
  - Append start marker (optional hidden style or small text), 3 link lines, end marker.

```javascript
function replaceManagedLinksBlock_(body, linkItems) { /* ... */ }
```

#### 2. Link mapping behavior
**File**: `apps_script/PostProcess.gs`
**Changes**:
- Line 1 text = `link_1` row-2 label, URL = `link_1` row-3 URL.
- Line 2 text = `form_link` row-2 label, URL = `form_link` row-3 URL.
- Line 3 text = `sheets_link` row-2 label, URL = newly created summary doc URL.
- Style lines as Arial 11 with underline enabled by link style.

```javascript
function appendHyperlinkLine_(body, label, url) { /* ... */ }
```

#### 3. Return structured result
**File**: `apps_script/PostProcess.gs`
**Changes**:
- Return object including:
  - `sourceDocUrl`
  - `summaryDocUrl`
  - `link1Label`, `link1Url`
  - `formLabel`, `formUrl`
  - `sheetsLabel`, `sheetsSummaryUrl`
  - `processedAt`

### Success Criteria

#### Automated Verification
- [x] Re-run does not duplicate links block.
- [x] Source doc update operation succeeds with existing/absent prior block.

#### Manual Verification
- [ ] Source Symposium Notes doc ends with one blank line then exactly 3 hyperlink lines.
- [ ] Third hyperlink opens the newly generated summary doc.
- [ ] Re-running post-process replaces prior block (no duplicates).

**Implementation Note**: After completing this phase and verification passes, pause for manual confirmation before Phase 5.

---

## Phase 5: Documentation and Operational Notes

### Overview

Document new two-step workflow for operators.

### Changes Required

#### 1. Update README run instructions
**File**: `README.md`
**Changes**:
- Add “Post-process workflow” section:
  1. Run `generateSymposiumDocs()`.
  2. Run `postProcessSymposiumLinksAndSurveySummary()`.
- Document that source doc URL is read from `Meta` sheet and links labels/URLs from row2/row3 of main sheet columns.
- Document marker-based replacement behavior and summary doc creation.

### Success Criteria

#### Automated Verification
- [x] N/A (docs-only)

#### Manual Verification
- [ ] A new operator can execute both runs in order without guessing where URLs come from.

**Implementation Note**: After completing this phase, pause for final manual confirmation.

---

## Testing Strategy

### Unit-Level Checks (Script Helpers)
- Header/column resolution for `link_1`, `form_link`, `sheets_link`.
- URL ID extraction helpers for docs/spreadsheets.
- Checkbox value parsing (`"a, b, c"` -> discrete normalized tokens).
- Managed block detection and deletion logic.

### Integration Scenarios
- Happy path with current provided dataset.
- Missing `Meta.source_doc_url` should fail early with explicit error.
- Missing row-3 URL in one link column should fail with explicit column name.
- Responses with blank grid/free-response cells still produce 0 counts and valid doc.
- Re-run post-process confirms replacement semantics.

### Manual Testing Steps
1. Run `generateSymposiumDocs()` and verify `Meta` contains `source_doc_url`.
2. Confirm main sheet row 2 labels and row 3 URLs for three link columns are populated.
3. Run `postProcessSymposiumLinksAndSurveySummary()`.
4. Open source notes doc and verify only one managed links block exists at absolute end.
5. Click all three links and verify destinations.
6. Re-run post-process and verify previous block is replaced, not duplicated.

## Performance Considerations

- Response parsing is linear in `rows x gridColumns`; expected dataset sizes are small/medium for class surveys.
- Apps Script execution limits are unlikely to be hit under current size.
- If dataset grows materially, optimize by minimizing repeated string normalization in inner loops.

## Migration Notes

- Manifest scope change requires script re-authorization.
- Existing projects copied from repo must replace `appsscript.json` to pick up updated scope.
- `Meta` tab is auto-created; no manual migration needed.

## References

- Primary generator: [apps_script/Code.gs](/Users/hq/code/symposium_notes_generator/apps_script/Code.gs:9)
- Form/response sheet creation: [apps_script/Code.gs](/Users/hq/code/symposium_notes_generator/apps_script/Code.gs:187)
- Manifest scopes: [apps_script/appsscript.json](/Users/hq/code/symposium_notes_generator/apps_script/appsscript.json:13)
- Control sheet link layout: [apps_script/symposium_notes_generator - Sheet1.csv](/Users/hq/code/symposium_notes_generator/apps_script/symposium_notes_generator%20-%20Sheet1.csv:2)
- Response header layout: [apps_script/Audience survey -- Block 1 (Responses) - Form Responses 1.csv](/Users/hq/code/symposium_notes_generator/apps_script/Audience%20survey%20--%20Block%201%20(Responses)%20-%20Form%20Responses%201.csv:1)

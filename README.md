# Symposium Notes Generator

Generates symposium notes docs from a Google Sheet in two phases:

- Phase 1: ordered entries with presenter, topic, time, and video link.
- Phase 2: same entries with secondary/follow-up links under each item.

## Files

- `generate_symposium_notes.py`: CLI script.
- `requirements.txt`: Python dependencies.

## Setup

```bash
cd /Users/hq/code/symposium_notes_generator
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Auth (brief)

Use a Google service account:

1. Enable Google Sheets API in Google Cloud.
2. Create a service account and JSON key.
3. Save the key as `service_account.json` in this folder.
4. Share your sheet with the service account `client_email`.

### Public CSV (optional)

Only works if the sheet/tab is publicly exportable.

## Run

Using your sheet ID:

```bash
python generate_symposium_notes.py \
  --sheet-id 14e_C84kfyNpRCsFb4VyM8JirPz3P1NqYSpPiXfU0tao \
  --auth-mode service-account \
  --service-account-file service_account.json \
  --presenter-column "Name(s)" \
  --topic-column "Description" \
  --video-column "Video Link" \
  --phase both \
  --include-docx
```

If you know your tab name, add `--worksheet "Sheet1"` (or your actual tab name).

## Column detection

The script auto-detects headers and supports common aliases.

Expected semantic columns:

- order
- presenter names (your `Name(s)` header is supported)
- topic/description (your `Description` header is supported)
- video link
- time/duration (optional)
- secondary links (optional)

If auto-detection misses a column, pass explicit mappings:

```bash
python generate_symposium_notes.py \
  --sheet-id 14e_C84kfyNpRCsFb4VyM8JirPz3P1NqYSpPiXfU0tao \
  --auth-mode service-account \
  --service-account-file service_account.json \
  --presenter-column "presenter_names" \
  --topic-column "topic_description" \
  --video-column "video_link" \
  --order-column "order" \
  --time-column "time" \
  --secondary-links-column "secondary_links"
```

## Output

By default output files are written to `output/`:

- `symposium_notes_phase1.md`
- `symposium_notes_phase2.md`
- and `.docx` equivalents if `--include-docx` is set.

## Notes

- Duration lookup is automatic (uses `yt-dlp`) when `Time` is blank.
- Use `--no-fetch-durations` to disable that behavior.
- If a video duration cannot be fetched (private/unsupported), time stays blank unless present in sheet.

#!/usr/bin/env python3
"""Generate symposium notes docs from a Google Sheet in two phases.

Phase 1: ordered entries with presenter, topic, time, and video link.
Phase 2: adds secondary links under each entry.
"""

from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from dataclasses import dataclass
from datetime import datetime
from typing import Iterable, Sequence

import requests
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

SHEETS_READ_SCOPE = "https://www.googleapis.com/auth/spreadsheets.readonly"
DOCS_SCOPE = "https://www.googleapis.com/auth/documents"
DRIVE_SCOPE = "https://www.googleapis.com/auth/drive"
DEFAULT_SHEET_ID = "14e_C84kfyNpRCsFb4VyM8JirPz3P1NqYSpPiXfU0tao"


@dataclass
class Entry:
    raw_order: str
    order_num: float | None
    presenter: str
    topic: str
    time_text: str
    video_link: str
    secondary_links: list[str]


HEADER_ALIASES = {
    "order": ["order", "sequence", "position", "index", "#"],
    "presenter": [
        "presenter_names",
        "presenters",
        "presenter",
        "speaker",
        "speakers",
        "name",
        "names",
        "name_s",
    ],
    "topic": ["topic_description", "topic", "title", "description", "session"],
    "video_link": ["video_link", "video", "recording", "recording_link", "url", "link", "video_url"],
    "time": ["time", "duration", "length", "video_time"],
    "secondary_links": [
        "secondary_links",
        "secondary_docs",
        "secondary_doc_links",
        "doc_links",
        "resources",
        "links",
        "survey_links",
        "followup_links",
    ],
}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate symposium notes from Google Sheets")
    parser.add_argument("--sheet-id", default=DEFAULT_SHEET_ID, help="Google Sheet ID")
    parser.add_argument("--worksheet", default=None, help="Worksheet tab name (defaults to first tab)")
    parser.add_argument(
        "--auth-mode",
        choices=["service-account", "public-csv"],
        default="service-account",
        help="How to access the sheet",
    )
    parser.add_argument(
        "--service-account-file",
        default="service_account.json",
        help="Service account JSON key for --auth-mode service-account",
    )

    parser.add_argument("--phase", choices=["1", "2", "both"], default="both")
    parser.add_argument("--google-doc-title", default="Symposium Notes")
    parser.add_argument("--google-doc-folder-id", default=None, help="Optional Drive folder ID to move created docs into")
    parser.add_argument(
        "--no-fetch-durations",
        action="store_true",
        help="Disable automatic duration lookup for rows with missing time",
    )

    parser.add_argument("--order-column", default=None)
    parser.add_argument("--presenter-column", default="name_s")
    parser.add_argument("--topic-column", default="description")
    parser.add_argument("--time-column", default=None)
    parser.add_argument("--video-column", default="video_link")
    parser.add_argument("--secondary-links-column", default=None)

    return parser.parse_args()


def normalize_header(value: str) -> str:
    cleaned = re.sub(r"[^a-z0-9]+", "_", value.strip().lower())
    return cleaned.strip("_")


def parse_order(value: str) -> float | None:
    if not value:
        return None
    try:
        return float(value.strip())
    except ValueError:
        return None


def parse_secondary_links(cell: str) -> list[str]:
    text = (cell or "").strip()
    if not text:
        return []

    urls = re.findall(r"https?://\S+", text)
    if urls:
        return [u.rstrip(").,;") for u in urls]

    parts = re.split(r"[\n;,|]+", text)
    return [p.strip() for p in parts if p.strip()]


def resolve_column(explicit_name: str | None, normalized_headers: list[str], key: str) -> str | None:
    if explicit_name:
        normalized_explicit = normalize_header(explicit_name)
        if normalized_explicit not in normalized_headers:
            raise ValueError(
                f"Column '{explicit_name}' was requested for {key}, but available columns are: {', '.join(normalized_headers)}"
            )
        return normalized_explicit

    alias_set = {normalize_header(a) for a in HEADER_ALIASES[key]}
    for header in normalized_headers:
        if header in alias_set:
            return header
    return None


def worksheet_gid_lookup(service, sheet_id: str) -> dict[str, str]:
    metadata = service.spreadsheets().get(spreadsheetId=sheet_id).execute()
    gid_to_title = {}
    for sheet in metadata.get("sheets", []):
        props = sheet.get("properties", {})
        gid_to_title[str(props.get("sheetId"))] = props.get("title")
    return gid_to_title


def load_public_csv(sheet_id: str, worksheet: str | None) -> list[list[str]]:
    if worksheet and worksheet.isdigit():
        gid = worksheet
    elif worksheet and not worksheet.isdigit():
        raise ValueError("For --auth-mode public-csv, --worksheet must be the numeric gid of the tab")
    else:
        gid = "0"

    url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"
    response = requests.get(url, timeout=30)
    try:
        response.raise_for_status()
    except requests.HTTPError as exc:
        raise RuntimeError(
            f"Public CSV export failed ({response.status_code}). "
            "If the sheet is private, use --auth-mode service-account."
        ) from exc

    if "<!DOCTYPE html" in response.text[:2000]:
        raise RuntimeError(
            "Sheet is not publicly exportable. Use --auth-mode service-account for private sheets."
        )

    reader = csv.reader(io.StringIO(response.text))
    return list(reader)


def get_service_account_credentials(service_account_file: str, scopes: list[str]):
    return service_account.Credentials.from_service_account_file(service_account_file, scopes=scopes)


def load_sheet_values_via_api(sheet_id: str, worksheet: str | None, creds) -> list[list[str]]:
    service = build("sheets", "v4", credentials=creds)

    if worksheet:
        requested_range = worksheet
    else:
        metadata = service.spreadsheets().get(spreadsheetId=sheet_id).execute()
        first_sheet = metadata["sheets"][0]["properties"]["title"]
        requested_range = first_sheet

    result = service.spreadsheets().values().get(spreadsheetId=sheet_id, range=requested_range).execute()
    return result.get("values", [])


def detect_entries(rows: list[list[str]], args: argparse.Namespace) -> list[Entry]:
    if not rows:
        raise ValueError("Sheet is empty")

    normalized_headers = [normalize_header(h) for h in rows[0]]
    data_rows = rows[1:]

    selected = {
        "order": resolve_column(args.order_column, normalized_headers, "order"),
        "presenter": resolve_column(args.presenter_column, normalized_headers, "presenter"),
        "topic": resolve_column(args.topic_column, normalized_headers, "topic"),
        "time": resolve_column(args.time_column, normalized_headers, "time"),
        "video_link": resolve_column(args.video_column, normalized_headers, "video_link"),
        "secondary_links": resolve_column(args.secondary_links_column, normalized_headers, "secondary_links"),
    }

    if not selected["presenter"]:
        raise ValueError("Could not infer presenter column. Pass --presenter-column explicitly.")
    if not selected["video_link"]:
        raise ValueError("Could not infer video column. Pass --video-column explicitly.")

    header_index = {h: i for i, h in enumerate(normalized_headers)}

    def row_value(row: Sequence[str], key: str) -> str:
        col = selected.get(key)
        if not col:
            return ""
        idx = header_index[col]
        return row[idx].strip() if idx < len(row) else ""

    entries: list[Entry] = []
    for raw_row in data_rows:
        presenter = row_value(raw_row, "presenter")
        topic = row_value(raw_row, "topic")
        video_link = row_value(raw_row, "video_link")
        if not presenter and not topic and not video_link:
            continue
        if not video_link:
            continue

        raw_order = row_value(raw_row, "order")
        entries.append(
            Entry(
                raw_order=raw_order,
                order_num=parse_order(raw_order),
                presenter=presenter or "(Presenter missing)",
                topic=topic or "(Topic missing)",
                time_text=row_value(raw_row, "time"),
                video_link=video_link,
                secondary_links=parse_secondary_links(row_value(raw_row, "secondary_links")),
            )
        )

    if not entries:
        raise ValueError("No usable rows found (need at least presenter+video data)")

    with_order = [e for e in entries if e.order_num is not None]
    without_order = [e for e in entries if e.order_num is None]
    with_order.sort(key=lambda e: e.order_num)

    return with_order + without_order


def format_duration(total_seconds: int) -> str:
    hours, rem = divmod(total_seconds, 3600)
    minutes, seconds = divmod(rem, 60)
    if hours:
        return f"{hours}:{minutes:02d}:{seconds:02d}"
    return f"{minutes}:{seconds:02d}"


class _YtDlpNoopLogger:
    def debug(self, _msg: str) -> None:
        return

    def warning(self, _msg: str) -> None:
        return

    def error(self, _msg: str) -> None:
        return


def fetch_duration_text(url: str) -> str:
    try:
        import yt_dlp  # lazy import
    except ImportError as exc:
        raise RuntimeError("yt-dlp is required for --fetch-durations (pip install yt-dlp)") from exc

    options = {
        "quiet": True,
        "no_warnings": True,
        "noplaylist": True,
        "extract_flat": False,
        "logger": _YtDlpNoopLogger(),
    }
    with yt_dlp.YoutubeDL(options) as ydl:
        info = ydl.extract_info(url, download=False)

    duration = info.get("duration")
    if not duration:
        return ""
    return format_duration(int(duration))


def maybe_fill_missing_times(entries: Iterable[Entry], fetch_durations: bool) -> None:
    if not fetch_durations:
        return
    for entry in entries:
        if entry.time_text:
            continue
        try:
            entry.time_text = fetch_duration_text(entry.video_link)
        except Exception:
            # Keep blank if duration cannot be fetched (private video, unsupported host, etc.)
            entry.time_text = ""


def build_google_doc_text(entries: list[Entry], include_secondary: bool) -> tuple[str, int, int]:
    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M")
    lines = [
        "PDF",
        "",
        "SYMPOSIUM NOTES",
        f"Generated: {generated_at}",
        "",
    ]

    for i, entry in enumerate(entries, start=1):
        lines.append(f"{i:02d}  {entry.presenter.upper()}")
        lines.append(f"    {entry.topic}")
        lines.append(f"    TIME: {entry.time_text or '(missing)'}")
        lines.append(f"    VIDEO: {entry.video_link}")
        if include_secondary:
            if entry.secondary_links:
                lines.append("    SECONDARY:")
                for link in entry.secondary_links:
                    lines.append(f"      {link}")
            else:
                lines.append("    SECONDARY: (none)")
        lines.append("")

    text = "\n".join(lines) + "\n"
    pdf_end = 1 + len("PDF")
    body_start = text.find("SYMPOSIUM NOTES")
    body_start_index = 1 + (body_start if body_start >= 0 else len("PDF") + 2)
    return text, pdf_end, body_start_index


def create_google_doc(
    docs_service,
    drive_service,
    title: str,
    entries: list[Entry],
    include_secondary: bool,
    folder_id: str | None,
) -> str:
    create_body = {"name": title, "mimeType": "application/vnd.google-apps.document"}
    if folder_id:
        create_body["parents"] = [folder_id]
    created_file = (
        drive_service.files()
        .create(body=create_body, fields="id, webViewLink", supportsAllDrives=True)
        .execute()
    )
    document_id = created_file["id"]

    text, pdf_end, body_start = build_google_doc_text(entries, include_secondary)
    full_end = 1 + len(text)

    requests_payload = [
        {"insertText": {"location": {"index": 1}, "text": text}},
        {
            "updateTextStyle": {
                "range": {"startIndex": 1, "endIndex": full_end},
                "textStyle": {
                    "weightedFontFamily": {"fontFamily": "Arial"},
                    "fontSize": {"magnitude": 11, "unit": "PT"},
                    "foregroundColor": {"color": {"rgbColor": {"red": 0.67, "green": 0.67, "blue": 0.67}}},
                    "bold": False,
                },
                "fields": "weightedFontFamily,fontSize,foregroundColor,bold",
            }
        },
        {
            "updateParagraphStyle": {
                "range": {"startIndex": 1, "endIndex": pdf_end + 1},
                "paragraphStyle": {"alignment": "CENTER"},
                "fields": "alignment",
            }
        },
        {
            "updateTextStyle": {
                "range": {"startIndex": 1, "endIndex": pdf_end},
                "textStyle": {
                    "fontSize": {"magnitude": 72, "unit": "PT"},
                    "foregroundColor": {"color": {"rgbColor": {"red": 0.67, "green": 0.67, "blue": 0.67}}},
                },
                "fields": "fontSize,foregroundColor",
            }
        },
        {
            "updateTextStyle": {
                "range": {"startIndex": body_start, "endIndex": min(body_start + len("SYMPOSIUM NOTES"), full_end)},
                "textStyle": {"bold": True, "fontSize": {"magnitude": 14, "unit": "PT"}},
                "fields": "bold,fontSize",
            }
        },
    ]

    docs_service.documents().batchUpdate(documentId=document_id, body={"requests": requests_payload}).execute()

    return created_file.get("webViewLink") or f"https://docs.google.com/document/d/{document_id}/edit"


def validate_shared_drive_folder(drive_service, folder_id: str) -> None:
    folder = (
        drive_service.files()
        .get(
            fileId=folder_id,
            fields="id,mimeType,driveId,name",
            supportsAllDrives=True,
        )
        .execute()
    )
    if folder.get("mimeType") != "application/vnd.google-apps.folder":
        raise RuntimeError("The provided --google-doc-folder-id is not a folder.")
    if not folder.get("driveId"):
        raise RuntimeError(
            "The provided folder is not in a Shared Drive. "
            "Use a folder created inside a Shared Drive and pass that folder ID."
        )


def parse_sheet_id_from_url(maybe_url: str) -> str:
    if "/spreadsheets/d/" not in maybe_url:
        return maybe_url

    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", maybe_url)
    if not match:
        return maybe_url
    return match.group(1)


def main() -> int:
    args = parse_args()
    args.sheet_id = parse_sheet_id_from_url(args.sheet_id)

    creds = get_service_account_credentials(args.service_account_file, [SHEETS_READ_SCOPE, DOCS_SCOPE, DRIVE_SCOPE])

    if args.auth_mode == "public-csv":
        rows = load_public_csv(args.sheet_id, args.worksheet)
    else:
        rows = load_sheet_values_via_api(args.sheet_id, args.worksheet, creds)

    entries = detect_entries(rows, args)
    maybe_fill_missing_times(entries, not args.no_fetch_durations)
    docs_service = build("docs", "v1", credentials=creds)
    drive_service = build("drive", "v3", credentials=creds)
    if args.google_doc_folder_id:
        validate_shared_drive_folder(drive_service, args.google_doc_folder_id)

    def emit_for_phase(phase: str, include_secondary: bool):
        doc_title = f"{args.google_doc_title} - Phase {phase}"
        doc_url = create_google_doc(
            docs_service=docs_service,
            drive_service=drive_service,
            title=doc_title,
            entries=entries,
            include_secondary=include_secondary,
            folder_id=args.google_doc_folder_id,
        )
        print(f"Created Google Doc: {doc_url}")

    if args.phase in ("1", "both"):
        emit_for_phase("1", include_secondary=False)
    if args.phase in ("2", "both"):
        emit_for_phase("2", include_secondary=True)

    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except HttpError as exc:
        if "docs.googleapis.com" in str(exc) and "SERVICE_DISABLED" in str(exc):
            print(
                "Google Docs API is disabled for the service account project. "
                "Enable it in Google Cloud, wait a minute, then rerun.",
                file=sys.stderr,
            )
            raise SystemExit(1)
        if "storageQuotaExceeded" in str(exc) or "Drive storage quota has been exceeded" in str(exc):
            print(
                "Service accounts usually cannot store files in My Drive. "
                "Use a Shared Drive folder and rerun with --google-doc-folder-id <folder_id>.",
                file=sys.stderr,
            )
            raise SystemExit(1)
        if "The caller does not have permission" in str(exc):
            print(
                "Service account cannot create docs in its default Drive context. "
                "Create/use a shared Drive folder, share it with the service account as Content manager, "
                "then rerun with --google-doc-folder-id <folder_id>.",
                file=sys.stderr,
            )
            raise SystemExit(1)
        raise
    except Exception as exc:
        text = str(exc)
        if "storageQuotaExceeded" in text or "Drive storage quota has been exceeded" in text:
            print(
                "Service accounts usually cannot store files in My Drive. "
                "Use a Shared Drive folder and rerun with --google-doc-folder-id <folder_id>.",
                file=sys.stderr,
            )
            raise SystemExit(1)
        if "not in a Shared Drive" in text:
            print(text, file=sys.stderr)
            raise SystemExit(1)
        raise
    except KeyboardInterrupt:
        raise SystemExit(130)

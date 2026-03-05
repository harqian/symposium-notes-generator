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
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable, Sequence

import requests
from docx import Document
from google.oauth2 import service_account
from googleapiclient.discovery import build

SHEETS_READ_SCOPE = "https://www.googleapis.com/auth/spreadsheets.readonly"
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
    parser.add_argument("--output-dir", default="output")
    parser.add_argument("--base-name", default="symposium_notes")
    parser.add_argument("--include-docx", action="store_true", help="Also write .docx versions")
    parser.add_argument(
        "--fetch-durations",
        action="store_true",
        help="If time column is empty, try to fetch duration from the video URL using yt-dlp",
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


def get_service_account_credentials(service_account_file: str):
    return service_account.Credentials.from_service_account_file(service_account_file, scopes=[SHEETS_READ_SCOPE])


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


def write_markdown(entries: list[Entry], path: Path, include_secondary: bool) -> None:
    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M")
    lines = ["# Symposium Notes", "", f"Generated: {generated_at}", ""]

    for i, entry in enumerate(entries, start=1):
        title = f"{i}. {entry.presenter}"
        if entry.topic:
            title += f" - {entry.topic}"
        lines.append(title)
        lines.append(f"- Time: {entry.time_text or '(missing)'}")
        lines.append(f"- Video: {entry.video_link}")
        if include_secondary:
            if entry.secondary_links:
                lines.append("- Secondary links:")
                for link in entry.secondary_links:
                    lines.append(f"  - {link}")
            else:
                lines.append("- Secondary links: (none)")
        lines.append("")

    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines), encoding="utf-8")


def write_docx(entries: list[Entry], path: Path, include_secondary: bool) -> None:
    document = Document()
    document.add_heading("Symposium Notes", level=1)
    document.add_paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")

    for i, entry in enumerate(entries, start=1):
        header = f"{i}. {entry.presenter}"
        if entry.topic:
            header += f" - {entry.topic}"
        document.add_paragraph(header, style="Heading 2")
        document.add_paragraph(f"Time: {entry.time_text or '(missing)'}")
        document.add_paragraph(f"Video: {entry.video_link}")

        if include_secondary:
            document.add_paragraph("Secondary links:")
            if entry.secondary_links:
                for link in entry.secondary_links:
                    document.add_paragraph(link, style="List Bullet")
            else:
                document.add_paragraph("(none)", style="List Bullet")

    path.parent.mkdir(parents=True, exist_ok=True)
    document.save(path)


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

    if args.auth_mode == "public-csv":
        rows = load_public_csv(args.sheet_id, args.worksheet)
    else:
        creds = get_service_account_credentials(args.service_account_file)
        rows = load_sheet_values_via_api(args.sheet_id, args.worksheet, creds)

    entries = detect_entries(rows, args)
    maybe_fill_missing_times(entries, args.fetch_durations)

    output_dir = Path(args.output_dir)

    def emit_for_phase(phase: str, include_secondary: bool):
        md_path = output_dir / f"{args.base_name}_phase{phase}.md"
        write_markdown(entries, md_path, include_secondary=include_secondary)
        print(f"Wrote {md_path}")

        if args.include_docx:
            docx_path = output_dir / f"{args.base_name}_phase{phase}.docx"
            write_docx(entries, docx_path, include_secondary=include_secondary)
            print(f"Wrote {docx_path}")

    if args.phase in ("1", "both"):
        emit_for_phase("1", include_secondary=False)
    if args.phase in ("2", "both"):
        emit_for_phase("2", include_secondary=True)

    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        raise SystemExit(130)

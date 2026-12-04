#!/usr/bin/env python3
"""Daily Learning Progress Tracker & Excel Report Generator.

Maintains a structured JSON log (`entries.json`) and generates a formatted
4-column Excel report (`daily_learning_progress.xlsx`) with headings:
Date | Topic | Description | Link / What Practiced.
"""

from __future__ import annotations

import argparse
import ast
import datetime as dt
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter
from pathlib import Path
from typing import Any

import xlsxwriter

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_DATA_FILE = BASE_DIR / "entries.json"
DEFAULT_EXCEL_FILE = BASE_DIR / "daily_learning_progress.xlsx"
DEFAULT_PRACTICE_DIR = BASE_DIR / "practice"
DEFAULT_CONFIG_FILE = BASE_DIR / "config.json"

HEADERS = ["Date", "Topic", "Description", "Link / What Practiced"]
MAX_EXCEL_URL_LEN = 2079

PRACTICE_EXTENSIONS = {
    ".py",
    ".js",
    ".jsx",
    ".ts",
    ".tsx",
    ".sql",
    ".md",
    ".txt",
    ".html",
    ".css",
    ".java",
    ".c",
    ".cpp",
    ".go",
    ".rs",
    ".sh",
    ".ps1",
    ".json",
    ".yaml",
    ".yml",
}
IGNORED_FILENAMES = {"README.md", ".gitkeep", ".DS_Store"}
IGNORED_DIRS = {"__pycache__", ".git", "node_modules", ".venv", "venv"}

DATE_PREFIX_RE = re.compile(r"^(\d{4}-\d{2}-\d{2})[-_ ]+(.+)$")
META_TAG_RE = re.compile(
    r"^\s*(?:#|//|--|/\*|\*|<!--)?\s*"
    r"(date|topic|description|desc|practiced|what\s+practiced|link)\s*:\s*(.+?)\s*(?:\*/|-->)?\s*$",
    re.IGNORECASE,
)


def today_iso() -> str:
    """Return today's local date in YYYY-MM-DD format."""
    return dt.date.today().isoformat()


def normalize_date(date_str: str | None) -> str:
    """Validate and normalize a date string to YYYY-MM-DD."""
    if not date_str:
        return today_iso()
    cleaned = date_str.strip()
    try:
        return dt.date.fromisoformat(cleaned).isoformat()
    except ValueError as exc:
        raise ValueError(f"Invalid date '{date_str}'. Expected YYYY-MM-DD.") from exc


def load_entries(data_file: Path = DEFAULT_DATA_FILE) -> list[dict[str, Any]]:
    """Load learning log entries from JSON storage."""
    if not data_file.exists():
        return []
    raw = data_file.read_text(encoding="utf-8").strip()
    if not raw:
        return []
    data = json.loads(raw)
    if not isinstance(data, list):
        raise ValueError(f"Expected a JSON list in {data_file}")
    return data


def save_entries(entries: list[dict[str, Any]], data_file: Path = DEFAULT_DATA_FILE) -> None:
    """Persist learning log entries sorted by date and insertion order."""
    data_file.parent.mkdir(parents=True, exist_ok=True)
    ordered = sorted(entries, key=lambda item: (item.get("date", ""), item.get("created_at", "")))
    for idx, entry in enumerate(ordered, start=1):
        entry["id"] = idx
    data_file.write_text(json.dumps(ordered, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def format_fourth_column(practiced: str, link: str) -> tuple[str, str | None]:
    """Build display text and optional Excel hyperlink for 'Link / What Practiced'."""
    practiced_clean = practiced.strip()
    link_clean = link.strip()

    if practiced_clean and link_clean:
        display = f"{practiced_clean} — {link_clean}"
    elif link_clean:
        display = link_clean
    else:
        display = practiced_clean

    if not link_clean or len(link_clean) > MAX_EXCEL_URL_LEN:
        return display, None

    lower_link = link_clean.lower()
    if lower_link.startswith(("http://", "https://", "mailto:")):
        return display, link_clean

    # Treat non-URL link strings as relative workspace/practice paths for Excel.
    norm_path = link_clean.replace("\\", "/")
    if norm_path.startswith("file:///"):
        return display, norm_path
    return display, f"external:{norm_path}"


def load_config(config_file: Path = DEFAULT_CONFIG_FILE) -> dict[str, Any]:
    """Load optional Google Sheets configuration from JSON."""
    if not config_file.exists():
        return {}
    raw = config_file.read_text(encoding="utf-8").strip()
    if not raw:
        return {}
    data = json.loads(raw)
    if not isinstance(data, dict):
        raise ValueError(f"Expected a JSON object in {config_file}")
    return data


def _escape_gsheets_plain(text: str) -> str:
    """Prevent plain text starting with '=' from being parsed as a Google Sheets formula."""
    if text.startswith("="):
        return "'" + text
    return text


def format_gsheets_fourth_column(practiced: str, link: str) -> str:
    """Format 'Link / What Practiced' for Google Sheets (using =HYPERLINK for web URLs)."""
    display, _ = format_fourth_column(practiced, link)
    link_clean = link.strip()
    if link_clean.lower().startswith(("http://", "https://")) and len(link_clean) <= MAX_EXCEL_URL_LEN:
        escaped_url = link_clean.replace('"', '""')
        escaped_label = display.replace('"', '""')
        return f'=HYPERLINK("{escaped_url}", "{escaped_label}")'
    return _escape_gsheets_plain(display)


def sync_to_gsheets(
    entries: list[dict[str, Any]],
    spreadsheet_id: str,
    sheet_name: str = "Daily Progress",
) -> str:
    """Sync entries to Google Sheets via the gsheets CLI and return status detail."""
    gsheets_bin = shutil.which("gsheets")
    if not gsheets_bin:
        raise RuntimeError("gsheets CLI not found on PATH.")

    ordered = sorted(entries, key=lambda item: (item.get("date", ""), item.get("id", 0)))
    read_range = f"'{sheet_name}'!A2:D"
    read_res = subprocess.run(
        [gsheets_bin, "readonly", "read", spreadsheet_id, read_range, "--json"],
        capture_output=True,
        text=True,
        check=False,
    )
    if read_res.returncode != 0:
        err = (read_res.stderr or read_res.stdout).strip()
        raise RuntimeError(f"Failed reading Google Sheet: {err}")

    existing_rows = json.loads(read_res.stdout.strip() or "[]")
    existing_count = len(existing_rows) if isinstance(existing_rows, list) else 0

    rows = [
        [
            _escape_gsheets_plain(entry.get("date", "")),
            _escape_gsheets_plain(entry.get("topic", "")),
            _escape_gsheets_plain(entry.get("description", "")),
            format_gsheets_fourth_column(entry.get("practiced", ""), entry.get("link", "")),
        ]
        for entry in ordered
    ]

    ops: list[dict[str, Any]] = []
    if rows:
        ops.append(
            {
                "op": "write",
                "range": f"'{sheet_name}'!A2",
                "data": rows,
                "value_input": "USER_ENTERED",
            }
        )
    if existing_count > len(rows):
        ops.append(
            {
                "op": "clear",
                "range": f"'{sheet_name}'!A{len(rows) + 2}:D{existing_count + 1}",
            }
        )

    if not ops:
        return f"Google Sheet already up to date ({spreadsheet_id})"

    with tempfile.NamedTemporaryFile(
        mode="w", suffix=".json", encoding="utf-8", delete=False
    ) as tmp_file:
        json.dump(ops, tmp_file, ensure_ascii=False)
        tmp_path = Path(tmp_file.name)

    try:
        batch_res = subprocess.run(
            [gsheets_bin, "mutate", "batch", spreadsheet_id, "-f", str(tmp_path)],
            capture_output=True,
            text=True,
            check=False,
        )
        if batch_res.returncode != 0:
            err = (batch_res.stderr or batch_res.stdout).strip()
            raise RuntimeError(f"Failed syncing Google Sheet: {err}")
    finally:
        tmp_path.unlink(missing_ok=True)

    return f"Synced {len(rows)} row(s) to Google Sheet {spreadsheet_id}"


def _maybe_sync_gsheets(
    entries: list[dict[str, Any]],
    config_file: Path = DEFAULT_CONFIG_FILE,
    enabled: bool = True,
) -> str | None:
    """Sync to Google Sheets if configured and enabled; warn cleanly on non-fatal failure."""
    if not enabled:
        return None
    config = load_config(config_file)
    spreadsheet_id = str(config.get("spreadsheet_id", "")).strip()
    if not spreadsheet_id or not config.get("auto_sync_gsheets", True):
        return None
    sheet_name = str(config.get("sheet_name", "Daily Progress")).strip() or "Daily Progress"
    try:
        sync_to_gsheets(entries, spreadsheet_id=spreadsheet_id, sheet_name=sheet_name)
        return str(config.get("spreadsheet_url") or f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit")
    except Exception as exc:
        print(f"Warning: Google Sheets sync skipped ({exc})", file=sys.stderr)
        return None


def estimate_row_height(values: list[str]) -> float:
    """Estimate Excel row height in points based on wrapped line counts."""
    col_widths = [14, 24, 50, 44]
    max_lines = 1
    for text, width in zip(values, col_widths):
        if not text:
            continue
        lines = 0
        for paragraph in text.splitlines() or [""]:
            lines += max(1, math.ceil(len(paragraph) / max(1, width - 3)))
        max_lines = max(max_lines, lines)
    return max(24.0, min(220.0, max_lines * 15.5 + 8.0))


def build_excel(
    entries: list[dict[str, Any]],
    excel_file: Path = DEFAULT_EXCEL_FILE,
) -> Path:
    """Generate the formatted 4-column Excel progress report and summary sheet."""
    excel_file.parent.mkdir(parents=True, exist_ok=True)
    workbook = xlsxwriter.Workbook(str(excel_file))

    header_fmt = workbook.add_format(
        {
            "bold": True,
            "font_name": "Calibri",
            "font_size": 11,
            "font_color": "#FFFFFF",
            "bg_color": "#1B365D",
            "align": "left",
            "valign": "vcenter",
            "border": 1,
            "border_color": "#1B365D",
        }
    )
    header_center_fmt = workbook.add_format(
        {
            "bold": True,
            "font_name": "Calibri",
            "font_size": 11,
            "font_color": "#FFFFFF",
            "bg_color": "#1B365D",
            "align": "center",
            "valign": "vcenter",
            "border": 1,
            "border_color": "#1B365D",
        }
    )

    def make_row_formats(bg: str) -> dict[str, Any]:
        base = {
            "font_name": "Calibri",
            "font_size": 10.5,
            "font_color": "#1F2937",
            "bg_color": bg,
            "text_wrap": True,
            "valign": "top",
            "border": 1,
            "border_color": "#D0D7DE",
        }
        return {
            "date": workbook.add_format({**base, "align": "center"}),
            "topic": workbook.add_format({**base, "bold": True, "font_color": "#0F2942"}),
            "desc": workbook.add_format(base),
            "text": workbook.add_format(base),
            "link": workbook.add_format({**base, "font_color": "#0B57D0", "underline": True}),
        }

    even_fmts = make_row_formats("#FFFFFF")
    odd_fmts = make_row_formats("#F6F8FB")

    ws = workbook.add_worksheet("Daily Progress")
    ws.set_column(0, 0, 15)
    ws.set_column(1, 1, 26)
    ws.set_column(2, 2, 54)
    ws.set_column(3, 3, 48)
    ws.set_row(0, 28)
    ws.freeze_panes(1, 0)

    for col_idx, heading in enumerate(HEADERS):
        fmt = header_center_fmt if col_idx == 0 else header_fmt
        ws.write(0, col_idx, heading, fmt)

    ordered = sorted(entries, key=lambda item: (item.get("date", ""), item.get("id", 0)))
    for row_idx, entry in enumerate(ordered, start=1):
        fmts = even_fmts if row_idx % 2 == 1 else odd_fmts
        date_val = entry.get("date", "")
        topic_val = entry.get("topic", "")
        desc_val = entry.get("description", "")
        display_col4, url_target = format_fourth_column(
            entry.get("practiced", ""), entry.get("link", "")
        )

        ws.write_string(row_idx, 0, date_val, fmts["date"])
        ws.write_string(row_idx, 1, topic_val, fmts["topic"])
        ws.write_string(row_idx, 2, desc_val, fmts["desc"])

        if url_target:
            rc = ws.write_url(row_idx, 3, url_target, fmts["link"], string=display_col4)
            if rc != 0:
                ws.write_string(row_idx, 3, display_col4, fmts["text"])
        else:
            ws.write_string(row_idx, 3, display_col4, fmts["text"])

        ws.set_row(row_idx, estimate_row_height([date_val, topic_val, desc_val, display_col4]))

    last_row = max(1, len(ordered))
    ws.autofilter(0, 0, last_row, 3)

    _write_summary_sheet(workbook, ordered)
    workbook.close()
    return excel_file


def _write_summary_sheet(workbook: xlsxwriter.Workbook, entries: list[dict[str, Any]]) -> None:
    """Write a companion Manager Summary sheet without altering Daily Progress's 4 columns."""
    ws = workbook.add_worksheet("Manager Summary")
    ws.set_column(0, 0, 28)
    ws.set_column(1, 1, 32)
    ws.set_column(2, 2, 18)

    title_fmt = workbook.add_format(
        {
            "bold": True,
            "font_name": "Calibri",
            "font_size": 14,
            "font_color": "#1B365D",
        }
    )
    section_fmt = workbook.add_format(
        {
            "bold": True,
            "font_name": "Calibri",
            "font_size": 11,
            "font_color": "#FFFFFF",
            "bg_color": "#1B365D",
            "border": 1,
            "border_color": "#1B365D",
        }
    )
    label_fmt = workbook.add_format(
        {
            "bold": True,
            "font_name": "Calibri",
            "font_size": 10.5,
            "bg_color": "#F6F8FB",
            "border": 1,
            "border_color": "#D0D7DE",
        }
    )
    val_fmt = workbook.add_format(
        {
            "font_name": "Calibri",
            "font_size": 10.5,
            "border": 1,
            "border_color": "#D0D7DE",
        }
    )

    ws.write(0, 0, "Daily Learning Progress — Manager Summary", title_fmt)
    ws.set_row(0, 26)

    unique_days = len({e.get("date") for e in entries if e.get("date")})
    latest_date = entries[-1].get("date", "—") if entries else "—"
    latest_topic = entries[-1].get("topic", "—") if entries else "—"

    ws.write(2, 0, "Metric", section_fmt)
    ws.write(2, 1, "Value", section_fmt)

    kpis: list[tuple[str, Any]] = [
        ("Total Learning Entries", "=COUNTA('Daily Progress'!B2:B10000)"),
        ("Active Learning Days", unique_days),
        ("Latest Entry Date", latest_date),
        ("Most Recent Topic", latest_topic),
        ("Report Generated", dt.datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]
    for offset, (label, value) in enumerate(kpis, start=3):
        ws.write(offset, 0, label, label_fmt)
        if isinstance(value, str) and value.startswith("="):
            ws.write_formula(offset, 1, value, val_fmt)
        else:
            ws.write(offset, 1, value, val_fmt)

    start_row = 10
    ws.write(start_row, 0, "Topic Covered", section_fmt)
    ws.write(start_row, 1, "Entries Count", section_fmt)

    topic_counts = Counter(e.get("topic", "General") for e in entries if e.get("topic"))
    for idx, (topic, count) in enumerate(topic_counts.most_common(), start=start_row + 1):
        ws.write_string(idx, 0, topic, val_fmt)
        ws.write_number(idx, 1, count, val_fmt)


def add_or_update_entry(
    topic: str,
    description: str,
    practiced: str = "",
    link: str = "",
    date_str: str | None = None,
    source_file: str = "",
    upsert: bool = False,
    data_file: Path = DEFAULT_DATA_FILE,
    excel_file: Path = DEFAULT_EXCEL_FILE,
    config_file: Path = DEFAULT_CONFIG_FILE,
    sync_gsheets: bool = True,
) -> dict[str, Any]:
    """Add a learning log entry (or update matching date+topic/source_file) and rebuild Excel."""
    topic_clean = topic.strip()
    desc_clean = description.strip()
    practiced_clean = practiced.strip()
    link_clean = link.strip()

    if not topic_clean:
        raise ValueError("Topic cannot be empty.")
    if not desc_clean:
        raise ValueError("Description cannot be empty.")
    if not practiced_clean and not link_clean:
        practiced_clean = f"Practiced {topic_clean}"

    norm_date = normalize_date(date_str)
    entries = load_entries(data_file)
    now_ts = dt.datetime.now().isoformat(timespec="seconds")

    existing: dict[str, Any] | None = None
    if source_file:
        existing = next((e for e in entries if e.get("source_file") == source_file), None)
    elif upsert:
        existing = next(
            (
                e
                for e in entries
                if e.get("date") == norm_date and e.get("topic", "").lower() == topic_clean.lower()
            ),
            None,
        )

    if existing is not None:
        existing.update(
            {
                "date": norm_date,
                "topic": topic_clean,
                "description": desc_clean,
                "practiced": practiced_clean,
                "link": link_clean,
                "updated_at": now_ts,
            }
        )
        record = existing
    else:
        record = {
            "id": len(entries) + 1,
            "date": norm_date,
            "topic": topic_clean,
            "description": desc_clean,
            "practiced": practiced_clean,
            "link": link_clean,
            "source_file": source_file,
            "created_at": now_ts,
            "updated_at": now_ts,
        }
        entries.append(record)

    save_entries(entries, data_file)
    all_entries = load_entries(data_file)
    build_excel(all_entries, excel_file)
    sheet_url = _maybe_sync_gsheets(all_entries, config_file=config_file, enabled=sync_gsheets)
    if sheet_url:
        record = next((e for e in all_entries if e.get("id") == record.get("id")), record)
        record["google_sheet_url"] = sheet_url
    return record


def _extract_practice_metadata(file_path: Path, practice_root: Path) -> dict[str, str]:
    """Infer date, topic, description, practiced summary, and link from a practice file."""
    rel_from_tracker = os.path.relpath(file_path, practice_root.parent).replace("\\", "/")
    stem = file_path.stem
    file_date = dt.date.fromtimestamp(file_path.stat().st_mtime).isoformat()

    match = DATE_PREFIX_RE.match(stem)
    if match:
        try:
            file_date = normalize_date(match.group(1))
            stem = match.group(2)
        except ValueError:
            pass

    meta: dict[str, str] = {}
    lines: list[str] = []
    try:
        lines = file_path.read_text(encoding="utf-8", errors="ignore").splitlines()[:40]
    except OSError:
        lines = []

    for line in lines:
        m = META_TAG_RE.match(line)
        if m:
            key = m.group(1).lower()
            val = m.group(2).strip()
            if key in ("desc", "description"):
                meta["description"] = val
            elif key in ("practiced", "what practiced"):
                meta["practiced"] = val
            else:
                meta[key] = val

    inferred_topic = meta.get("topic") or stem.replace("_", " ").replace("-", " ").strip().title()
    inferred_desc = meta.get("description") or _infer_description(file_path, lines, inferred_topic)
    inferred_practiced = meta.get("practiced") or f"Completed {file_path.name}"
    inferred_link = meta.get("link") or rel_from_tracker
    inferred_date = normalize_date(meta.get("date")) if meta.get("date") else file_date

    return {
        "date": inferred_date,
        "topic": inferred_topic,
        "description": inferred_desc,
        "practiced": inferred_practiced,
        "link": inferred_link,
        "source_file": rel_from_tracker,
    }


def _infer_description(file_path: Path, lines: list[str], fallback_topic: str) -> str:
    """Extract a sensible description from Python docstrings, Markdown headings, or comments."""
    if file_path.suffix.lower() == ".py":
        try:
            tree = ast.parse("\n".join(lines))
            doc = ast.get_docstring(tree)
            if doc:
                return doc.splitlines()[0].strip()
        except SyntaxError:
            pass

    for line in lines:
        stripped = line.strip()
        if not stripped or META_TAG_RE.match(stripped):
            continue
        if stripped.startswith("#"):
            cleaned = stripped.lstrip("#").strip()
            if cleaned:
                return cleaned
        if stripped.startswith(("//", "--")):
            cleaned = stripped[2:].strip()
            if cleaned:
                return cleaned

    return f"Hands-on practice on {fallback_topic}"


def scan_practice_folder(
    practice_dir: Path = DEFAULT_PRACTICE_DIR,
    data_file: Path = DEFAULT_DATA_FILE,
    excel_file: Path = DEFAULT_EXCEL_FILE,
    date_override: str | None = None,
    config_file: Path = DEFAULT_CONFIG_FILE,
    sync_gsheets: bool = True,
) -> list[dict[str, Any]]:
    """Scan the practice folder and auto-fill unlogged or updated practice files into Excel."""
    practice_dir.mkdir(parents=True, exist_ok=True)
    updated: list[dict[str, Any]] = []

    for root, dirs, files in os.walk(practice_dir):
        dirs[:] = sorted(d for d in dirs if d not in IGNORED_DIRS and not d.startswith("."))
        for fname in sorted(files):
            if fname in IGNORED_FILENAMES or fname.startswith("."):
                continue
            fpath = Path(root) / fname
            if fpath.suffix.lower() not in PRACTICE_EXTENSIONS:
                continue

            info = _extract_practice_metadata(fpath, practice_dir)
            if date_override:
                info["date"] = normalize_date(date_override)

            rec = add_or_update_entry(
                topic=info["topic"],
                description=info["description"],
                practiced=info["practiced"],
                link=info["link"],
                date_str=info["date"],
                source_file=info["source_file"],
                upsert=True,
                data_file=data_file,
                excel_file=excel_file,
                config_file=config_file,
                sync_gsheets=False,
            )
            updated.append(rec)

    if updated:
        _maybe_sync_gsheets(load_entries(data_file), config_file=config_file, enabled=sync_gsheets)
    return updated


def delete_entry(
    entry_id: int,
    data_file: Path = DEFAULT_DATA_FILE,
    excel_file: Path = DEFAULT_EXCEL_FILE,
    config_file: Path = DEFAULT_CONFIG_FILE,
    sync_gsheets: bool = True,
) -> bool:
    """Remove an entry by 1-based ID and rebuild Excel."""
    entries = load_entries(data_file)
    remaining = [e for e in entries if e.get("id") != entry_id]
    if len(remaining) == len(entries):
        return False
    save_entries(remaining, data_file)
    all_entries = load_entries(data_file)
    build_excel(all_entries, excel_file)
    _maybe_sync_gsheets(all_entries, config_file=config_file, enabled=sync_gsheets)
    return True


def format_markdown_table(entries: list[dict[str, Any]]) -> str:
    """Render entries as a compact Markdown table for IDE chat/terminal viewing."""
    if not entries:
        return "No learning entries logged yet."
    lines = [
        "| # | Date | Topic | Description | Link / What Practiced |",
        "|---:|:-----|:------|:------------|:----------------------|",
    ]
    for e in entries:
        col4, _ = format_fourth_column(e.get("practiced", ""), e.get("link", ""))
        row = [
            str(e.get("id", "")),
            e.get("date", ""),
            e.get("topic", "").replace("|", "\\|"),
            e.get("description", "").replace("|", "\\|"),
            col4.replace("|", "\\|"),
        ]
        lines.append("| " + " | ".join(row) + " |")
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    """Build CLI argument parser."""
    parser = argparse.ArgumentParser(
        description="Daily Learning Progress Tracker & Excel Manager Report Builder"
    )
    parser.add_argument("--data-file", type=Path, default=DEFAULT_DATA_FILE)
    parser.add_argument("--excel-file", type=Path, default=DEFAULT_EXCEL_FILE)
    parser.add_argument("--practice-dir", type=Path, default=DEFAULT_PRACTICE_DIR)
    parser.add_argument("--config-file", type=Path, default=DEFAULT_CONFIG_FILE)
    parser.add_argument("--no-gsheets", action="store_true", help="Skip automatic Google Sheets sync")

    sub = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("init", help="Initialize JSON store, practice folder, and empty 4-column Excel")
    sub.add_parser("build", help="Rebuild the Excel report from entries.json")

    add_p = sub.add_parser("add", help="Log a new learning entry and auto-update Excel")
    add_p.add_argument("--date", default=None, help="Date in YYYY-MM-DD (default: today)")
    add_p.add_argument("--topic", required=True, help="Topic learned")
    add_p.add_argument("--description", required=True, help="Summary of what was learned")
    add_p.add_argument("--practiced", default="", help="What was practiced")
    add_p.add_argument("--link", default="", help="URL or local practice file path")
    add_p.add_argument(
        "--upsert",
        action="store_true",
        help="Update existing entry if same date and topic already exist",
    )

    scan_p = sub.add_parser("scan", help="Scan practice folder and auto-fill entries into Excel")
    scan_p.add_argument("--date", default=None, help="Override date (YYYY-MM-DD) for scanned files")

    list_p = sub.add_parser("list", help="Show logged progress in the IDE")
    list_p.add_argument("--limit", type=int, default=20, help="Show last N entries (0 for all)")
    list_p.add_argument("--topic", default=None, help="Filter by topic substring")
    list_p.add_argument(
        "--format",
        choices=("markdown", "json"),
        default="markdown",
        help="Output format",
    )

    del_p = sub.add_parser("delete", help="Delete an entry by ID and rebuild Excel")
    del_p.add_argument("--id", type=int, required=True, help="Entry ID to remove")

    sub.add_parser("open", help="Open the Excel workbook in the default spreadsheet app")
    sub.add_parser("sync-gsheets", help="Sync all logged entries to the configured Google Sheet")
    return parser


def main(argv: list[str] | None = None) -> int:
    """CLI entry point."""
    parser = build_parser()
    args = parser.parse_args(argv)

    data_file: Path = args.data_file
    excel_file: Path = args.excel_file
    practice_dir: Path = args.practice_dir
    config_file: Path = args.config_file
    sync_gsheets = not args.no_gsheets

    if args.command == "init":
        practice_dir.mkdir(parents=True, exist_ok=True)
        if not data_file.exists():
            save_entries([], data_file)
        build_excel(load_entries(data_file), excel_file)
        print(f"Initialized Excel report at: {excel_file}")
        return 0

    if args.command == "build":
        build_excel(load_entries(data_file), excel_file)
        print(f"Rebuilt Excel report at: {excel_file}")
        return 0

    if args.command == "add":
        rec = add_or_update_entry(
            topic=args.topic,
            description=args.description,
            practiced=args.practiced,
            link=args.link,
            date_str=args.date,
            upsert=args.upsert,
            data_file=data_file,
            excel_file=excel_file,
            config_file=config_file,
            sync_gsheets=sync_gsheets,
        )
        print(json.dumps(rec, indent=2, ensure_ascii=False))
        print(f"Excel updated: {excel_file}")
        return 0

    if args.command == "scan":
        updated = scan_practice_folder(
            practice_dir=practice_dir,
            data_file=data_file,
            excel_file=excel_file,
            date_override=args.date,
            config_file=config_file,
            sync_gsheets=sync_gsheets,
        )
        print(f"Synced {len(updated)} practice file(s) to: {excel_file}")
        return 0

    if args.command == "list":
        entries = load_entries(data_file)
        if args.topic:
            needle = args.topic.lower()
            entries = [e for e in entries if needle in e.get("topic", "").lower()]
        if args.limit > 0:
            entries = entries[-args.limit :]
        if args.format == "json":
            print(json.dumps(entries, indent=2, ensure_ascii=False))
        else:
            print(format_markdown_table(entries))
        return 0

    if args.command == "delete":
        ok = delete_entry(
            args.id,
            data_file=data_file,
            excel_file=excel_file,
            config_file=config_file,
            sync_gsheets=sync_gsheets,
        )
        if not ok:
            print(f"Entry ID {args.id} not found.", file=sys.stderr)
            return 1
        print(f"Deleted entry {args.id} and rebuilt: {excel_file}")
        return 0

    if args.command == "sync-gsheets":
        config = load_config(config_file)
        spreadsheet_id = str(config.get("spreadsheet_id", "")).strip()
        if not spreadsheet_id:
            print(f"No spreadsheet_id configured in {config_file}", file=sys.stderr)
            return 1
        sheet_name = str(config.get("sheet_name", "Daily Progress")).strip() or "Daily Progress"
        status = sync_to_gsheets(
            load_entries(data_file),
            spreadsheet_id=spreadsheet_id,
            sheet_name=sheet_name,
        )
        url = config.get("spreadsheet_url") or f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit"
        print(f"{status}\nGoogle Sheet URL: {url}")
        return 0

    if args.command == "open":
        if not excel_file.exists():
            build_excel(load_entries(data_file), excel_file)
        if hasattr(os, "startfile"):
            os.startfile(str(excel_file))  # type: ignore[attr-defined]
        print(f"Opened: {excel_file}")
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(main())

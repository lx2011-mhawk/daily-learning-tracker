#!/usr/bin/env python3
"""Unit tests for the Daily Learning Progress Tracker."""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from unittest import mock
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import tracker


def read_xlsx_sheet_names(xlsx_path: Path) -> list[str]:
    """Read worksheet tab names from an .xlsx archive."""
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
    ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    return [el.attrib["name"] for el in wb_xml.findall(".//main:sheet", ns)]


def read_xlsx_row_values(xlsx_path: Path, row_num: int, sheet_idx: int = 1) -> list[str]:
    """Read string cell values for a 1-based row number in an .xlsx worksheet."""
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            sst_xml = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            ns_sst = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            for si in sst_xml.findall("main:si", ns_sst):
                text_parts = [t.text or "" for t in si.findall(".//main:t", ns_sst)]
                shared_strings.append("".join(text_parts))

        sheet_xml = ET.fromstring(zf.read(f"xl/worksheets/sheet{sheet_idx}.xml"))
        ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        for row in sheet_xml.findall(".//main:row", ns):
            if row.attrib.get("r") == str(row_num):
                values: list[str] = []
                for cell in row.findall("main:c", ns):
                    cell_type = cell.attrib.get("t", "")
                    v_el = cell.find("main:v", ns)
                    is_el = cell.find("main:is/main:t", ns)
                    if cell_type == "s" and v_el is not None and v_el.text is not None:
                        values.append(shared_strings[int(v_el.text)])
                    elif cell_type == "inlineStr" and is_el is not None:
                        values.append(is_el.text or "")
                    elif v_el is not None and v_el.text is not None:
                        values.append(v_el.text)
                return values
    return []


class TrackerTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.data_file = self.root / "entries.json"
        self.excel_file = self.root / "daily_learning_progress.xlsx"
        self.practice_dir = self.root / "practice"
        self.config_file = self.root / "config.json"

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_init_creates_exact_four_headings(self) -> None:
        rc = tracker.main(
            [
                "--data-file",
                str(self.data_file),
                "--excel-file",
                str(self.excel_file),
                "--practice-dir",
                str(self.practice_dir),
                "--config-file",
                str(self.config_file),
                "init",
            ]
        )
        self.assertEqual(rc, 0)
        self.assertTrue(self.data_file.exists())
        self.assertTrue(self.excel_file.exists())
        self.assertTrue(self.practice_dir.is_dir())

        self.assertEqual(
            read_xlsx_sheet_names(self.excel_file),
            ["Daily Progress", "Manager Summary"],
        )
        self.assertEqual(
            read_xlsx_row_values(self.excel_file, row_num=1, sheet_idx=1),
            ["Date", "Topic", "Description", "Link / What Practiced"],
        )

    def test_add_upsert_and_delete(self) -> None:
        rec1 = tracker.add_or_update_entry(
            topic="Python Decorators",
            description="Learned how closures and functools.wraps preserve metadata.",
            practiced="Built retry and timing decorators",
            link="https://docs.python.org/3/glossary.html#term-decorator",
            date_str="2026-12-04",
            data_file=self.data_file,
            excel_file=self.excel_file,
            config_file=self.config_file,
        )
        self.assertEqual(rec1["id"], 1)

        # Upsert updates matching date + topic instead of duplicating
        tracker.add_or_update_entry(
            topic="Python Decorators",
            description="Learned closures, wraps, and parameterized decorators.",
            practiced="Built retry(max_attempts=3) decorator",
            link="https://docs.python.org/3/glossary.html#term-decorator",
            date_str="2026-12-04",
            upsert=True,
            data_file=self.data_file,
            excel_file=self.excel_file,
            config_file=self.config_file,
        )
        entries = tracker.load_entries(self.data_file)
        self.assertEqual(len(entries), 1)
        self.assertIn("parameterized decorators", entries[0]["description"])

        row2 = read_xlsx_row_values(self.excel_file, row_num=2, sheet_idx=1)
        self.assertEqual(row2[0], "2026-12-04")
        self.assertEqual(row2[1], "Python Decorators")
        self.assertIn("parameterized decorators", row2[2])
        self.assertIn("Built retry(max_attempts=3) decorator", row2[3])

        deleted = tracker.delete_entry(
            1,
            data_file=self.data_file,
            excel_file=self.excel_file,
            config_file=self.config_file,
        )
        self.assertTrue(deleted)
        self.assertEqual(tracker.load_entries(self.data_file), [])

    def test_scan_practice_folder_and_deduplicate(self) -> None:
        self.practice_dir.mkdir(parents=True, exist_ok=True)
        (self.practice_dir / "README.md").write_text("# Ignore me", encoding="utf-8")

        tagged = self.practice_dir / "2026-12-04_async_io.py"
        tagged.write_text(
            "# Topic: Python AsyncIO\n"
            "# Description: Learned event loops, gather, and task timeouts.\n"
            "# Practiced: Wrote concurrent API fetcher script\n"
            "# Link: https://docs.python.org/3/library/asyncio.html\n"
            "import asyncio\n",
            encoding="utf-8",
        )

        untagged = self.practice_dir / "2026-12-03_sql_window_functions.sql"
        untagged.write_text(
            "-- Practiced ROW_NUMBER and RANK partition queries\n"
            "SELECT id, ROW_NUMBER() OVER (ORDER BY id) FROM users;\n",
            encoding="utf-8",
        )

        first_scan = tracker.scan_practice_folder(
            practice_dir=self.practice_dir,
            data_file=self.data_file,
            excel_file=self.excel_file,
            config_file=self.config_file,
        )
        self.assertEqual(len(first_scan), 2)

        # Second scan should update in-place without adding duplicate rows
        second_scan = tracker.scan_practice_folder(
            practice_dir=self.practice_dir,
            data_file=self.data_file,
            excel_file=self.excel_file,
            config_file=self.config_file,
        )
        self.assertEqual(len(second_scan), 2)
        entries = tracker.load_entries(self.data_file)
        self.assertEqual(len(entries), 2)
        topics = [e["topic"] for e in entries]
        self.assertEqual(topics, ["Sql Window Functions", "Python AsyncIO"])
        self.assertEqual(entries[0]["date"], "2026-12-03")
        self.assertEqual(entries[0]["description"], "Practiced ROW_NUMBER and RANK partition queries")
        self.assertEqual(entries[1]["date"], "2026-12-04")

    def test_long_url_falls_back_cleanly(self) -> None:
        long_url = "https://example.com/" + ("a" * 2200)
        tracker.add_or_update_entry(
            topic="Edge Case",
            description="Verify very long links do not break Excel generation.",
            practiced="Long link check",
            link=long_url,
            date_str="2026-12-04",
            data_file=self.data_file,
            excel_file=self.excel_file,
            config_file=self.config_file,
        )
        self.assertTrue(self.excel_file.exists())

    def test_list_json_output(self) -> None:
        tracker.add_or_update_entry(
            topic="FastAPI",
            description="Built CRUD endpoints with Pydantic validation.",
            practiced="Created /items endpoint",
            date_str="2026-12-04",
            data_file=self.data_file,
            excel_file=self.excel_file,
            config_file=self.config_file,
        )
        entries = tracker.load_entries(self.data_file)
        md = tracker.format_markdown_table(entries)
        self.assertIn("| # | Date | Topic | Description | Link / What Practiced |", md)
        self.assertIn("FastAPI", md)
        self.assertEqual(json.loads(json.dumps(entries))[0]["topic"], "FastAPI")

    def test_sync_to_gsheets_mocked(self) -> None:
        self.assertEqual(
            tracker.format_gsheets_fourth_column("Built demo", "https://example.com/a"),
            '=HYPERLINK("https://example.com/a", "Built demo — https://example.com/a")',
        )
        self.assertEqual(
            tracker.format_gsheets_fourth_column("=Leading equals", ""),
            "'=Leading equals",
        )

        captured_ops: list[dict[str, object]] = []

        def fake_run(cmd: list[str], **_kwargs: object) -> subprocess.CompletedProcess[str]:
            if cmd[1:3] == ["readonly", "read"]:
                return subprocess.CompletedProcess(
                    cmd, 0, stdout='[["2026-12-01","Old","Old","Old"],["2026-12-02","Old2","Old2","Old2"]]', stderr=""
                )
            if cmd[1:3] == ["mutate", "batch"]:
                batch_file = Path(cmd[cmd.index("-f") + 1])
                captured_ops.extend(json.loads(batch_file.read_text(encoding="utf-8")))
                return subprocess.CompletedProcess(cmd, 0, stdout="Executed", stderr="")
            raise AssertionError(f"Unexpected command: {cmd}")

        entries = [
            {
                "id": 1,
                "date": "2026-12-04",
                "topic": "Google Sheets Sync",
                "description": "Synced daily tracker to Sheets.",
                "practiced": "Tested sync",
                "link": "https://docs.google.com",
            }
        ]
        with mock.patch("shutil.which", return_value="gsheets"), mock.patch(
            "subprocess.run", side_effect=fake_run
        ):
            status = tracker.sync_to_gsheets(entries, spreadsheet_id="sheet123")

        self.assertIn("Synced 1 row(s)", status)
        self.assertEqual(captured_ops[0]["op"], "write")
        self.assertEqual(captured_ops[0]["range"], "'Daily Progress'!A2")
        self.assertEqual(captured_ops[1]["op"], "clear")
        self.assertEqual(captured_ops[1]["range"], "'Daily Progress'!A3:D3")


if __name__ == "__main__":
    unittest.main()

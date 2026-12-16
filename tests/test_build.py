import csv
import json
import unittest
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook

from scripts.build import (
    discover_sheet_links,
    build,
    sheets_from_xlsx,
    tables_from_published_html,
    write_outputs,
)
from scripts.create_metadata import create_release_pointer


class BuildPageTests(unittest.TestCase):
    def make_workbook(self) -> bytes:
        workbook = Workbook()
        training = workbook.active
        training.title = "Strength & <Cardio>"
        training.append(["Date", "Weight", None, "Notes"])
        training.append([datetime(2025, 4, 12, 6, 30), 82.4, None, "<script>alert('&')</script>"])
        training.append([None, None, None, None])
        training.append([datetime(2025, 4, 13), 81, None, ""])
        training.append([datetime(2025, 4, 14), 80, None, 'Intervals, "fast"'])
        workbook.create_sheet("Empty Sheet")
        paddling = workbook.create_sheet("Paddling")
        paddling.append(["Date", "Distance", "Duration"])
        paddling.append([datetime(2025, 4, 15), 6.25, 95])
        hidden = workbook.create_sheet("Hidden")
        hidden.sheet_state = "hidden"

        output = BytesIO()
        workbook.save(output)
        workbook.close()
        return output.getvalue()

    def test_build_writes_all_outputs_from_the_same_workbook(self) -> None:
        with TemporaryDirectory() as directory:
            output_path = Path(directory) / "site" / "workouts" / "index.html"
            with patch("scripts.build.fetch_url", return_value=self.make_workbook()):
                build(output_path)

            self.assertTrue(output_path.is_file())
            self.assertTrue(output_path.with_name("workouts.json").is_file())
            self.assertTrue(output_path.with_name("workouts.csv").is_file())
            page = output_path.read_text(encoding="utf-8")
            worksheets = json.loads(
                output_path.with_name("workouts.json").read_text(encoding="utf-8")
            )
            self.assertIn("Paddling", page)
            self.assertEqual(len(worksheets), 3)

    def test_builds_tables_for_visible_sheets_and_preserves_values(self) -> None:
        sheets = sheets_from_xlsx(self.make_workbook())
        with TemporaryDirectory() as directory:
            output_directory = Path(directory) / "site" / "workouts"
            output_path = output_directory / "index.html"
            write_outputs(
                sheets,
                output_path,
                datetime(2025, 4, 14, 12, 0, tzinfo=timezone.utc),
                "run-123-attempt-1-abc123",
                "/workouts/releases/123-1/",
            )
            self.assertTrue(output_path.is_file())
            json_path = output_directory / "workouts.json"
            csv_path = output_directory / "workouts.csv"
            versioned_json_path = output_directory / "workouts-run-123-attempt-1-abc123.json"
            versioned_csv_path = output_directory / "workouts-run-123-attempt-1-abc123.csv"
            self.assertTrue(json_path.is_file())
            self.assertTrue(csv_path.is_file())
            self.assertTrue(versioned_json_path.is_file())
            self.assertTrue(versioned_csv_path.is_file())
            page = output_path.read_text(encoding="utf-8")
            versioned_page_path = output_directory / "releases" / "123-1" / "index.html"
            versioned_page_path.parent.mkdir(parents=True)
            versioned_page_path.write_text(page, encoding="utf-8")
            versioned_page = versioned_page_path.read_text(encoding="utf-8")
            json_content = json_path.read_text(encoding="utf-8")
            csv_content = csv_path.read_text(encoding="utf-8")
            self.assertEqual(versioned_json_path.read_text(encoding="utf-8"), json_content)
            self.assertEqual(versioned_csv_path.read_text(encoding="utf-8"), csv_content)
            json_data = json.loads(json_content)
            with csv_path.open(encoding="utf-8", newline="") as csv_file:
                csv_records = list(csv.DictReader(csv_file))
            pointer = create_release_pointer(
                json_path,
                output_path,
                "https://ssobkajr.github.io/workouts/releases/123-1/",
                123,
                1,
            )
            pointer_path = output_directory / "latest-release.json"
            pointer_path.write_text(json.dumps(pointer), encoding="utf-8")
            pointer = json.loads(pointer_path.read_text(encoding="utf-8"))

        self.assertIn(
            'href="/workouts/workouts-run-123-attempt-1-abc123.json"', page
        )
        self.assertIn(
            'href="/workouts/workouts-run-123-attempt-1-abc123.csv"', page
        )
        self.assertIn('href="/workouts/releases/123-1/"', page)
        self.assertIn('href="/workouts/latest-release.json"', page)
        self.assertEqual(page, versioned_page)
        self.assertEqual(page.count("<h2 id="), 3)
        self.assertEqual(versioned_page.count("<h2 id="), len(json_data))
        self.assertIn('datetime="2025-04-14T12:00:00Z"', versioned_page)
        self.assertNotIn("<script", versioned_page)
        self.assertIn("Strength &amp; &lt;Cardio&gt;", page)
        self.assertIn("<table", page)
        self.assertEqual(page.count("<table"), 3)
        self.assertIn("Empty Sheet", page)
        self.assertIn("No non-empty rows in Empty Sheet.", page)
        self.assertIn("2025-04-12T06:30:00", page)
        self.assertIn("82.4", page)
        self.assertIn("2025-04-13T00:00:00", page)
        self.assertIn("Last refreshed:", page)
        self.assertIn("2025-04-14 12:00:00 UTC", page)
        self.assertIn('datetime="2025-04-14T12:00:00Z"', page)
        self.assertIn("&lt;script&gt;alert(&#x27;&amp;&#x27;)&lt;/script&gt;", page)
        self.assertNotIn("<script>alert", page)
        self.assertNotIn("<iframe", page)
        self.assertNotIn("<script", page)
        self.assertNotIn("Hidden", page)
        self.assertEqual(
            [worksheet["name"] for worksheet in json_data],
            ["Strength & <Cardio>", "Empty Sheet", "Paddling"],
        )
        self.assertEqual(
            json_data[0]["headers"], ["Date", "Weight", "Notes"]
        )
        self.assertEqual(
            json_data[0]["rows"][0],
            [
                "2025-04-12T06:30:00",
                82.4,
                "<script>alert('&')</script>",
            ],
        )
        self.assertIsInstance(json_data[0]["rows"][0][1], float)
        self.assertEqual(json_data[0]["rows"][1][1], 81)
        self.assertEqual(json_data[0]["rows"][1][2], None)
        self.assertEqual(json_data[1], {"name": "Empty Sheet", "headers": [], "rows": []})
        self.assertEqual(json_data[2]["headers"], ["Date", "Distance", "Duration"])
        self.assertEqual(
            json_data[2]["rows"], [["2025-04-15T00:00:00", 6.25, 95]]
        )
        self.assertEqual(len(csv_records), 4)
        self.assertEqual(pointer["versioned_html_url"], "https://ssobkajr.github.io/workouts/releases/123-1/")
        self.assertEqual(pointer["workflow_run_id"], 123)
        self.assertEqual(pointer["workflow_run_attempt"], 1)
        self.assertEqual(pointer["generated_at_utc"], "2025-04-14T12:00:00Z")
        self.assertEqual(pointer["latest_workout_date"], "2025-04-15")
        self.assertEqual(
            csv_records[0],
            {
                "worksheet": "Strength & <Cardio>",
                "Date": "2025-04-12T06:30:00",
                "Weight": "82.4",
                "Notes": "<script>alert('&')</script>",
                "Distance": "",
                "Duration": "",
            },
        )
        self.assertEqual(csv_records[2]["Notes"], 'Intervals, "fast"')
        self.assertEqual(
            csv_records[3],
            {
                "worksheet": "Paddling",
                "Date": "2025-04-15T00:00:00",
                "Weight": "",
                "Notes": "",
                "Distance": "6.25",
                "Duration": "95",
            },
        )

    def test_published_html_fallback_discovers_sheets_and_reads_tables(self) -> None:
        base_url = (
            "https://docs.google.com/spreadsheets/d/e/example/pubhtml"
        )
        workbook_page = (
            b'<a href="/spreadsheets/d/e/example/pubhtml?gid=7&amp;single=true">'
            b'Paddle &amp; Strength</a>'
            b'<a href="/spreadsheets/d/e/example/pubhtml?gid=12&amp;single=true">'
            b'Weights</a>'
        )
        self.assertEqual(
            discover_sheet_links(base_url, workbook_page),
            [("7", "Paddle & Strength"), ("12", "Weights")],
        )
        sheet_page = (
            b'<table class="waffle"><tbody><tr><th>Date</th><th>Note</th></tr>'
            b'<tr><td>2025-04-12</td><td>A &amp; B</td></tr></tbody></table>'
        )
        self.assertEqual(
            tables_from_published_html(sheet_page),
            [[["Date", "Note"], ["2025-04-12", "A & B"]]],
        )

    def test_empty_workbook_data_fails_clearly(self) -> None:
        workbook = Workbook()
        workbook.active.title = "Only Empty"
        output = BytesIO()
        workbook.save(output)
        workbook.close()
        with self.assertRaisesRegex(ValueError, "no usable"):
            sheets_from_xlsx(output.getvalue())


if __name__ == "__main__":
    unittest.main()

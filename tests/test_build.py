import unittest
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook

from scripts.build import (
    discover_sheet_links,
    sheets_from_xlsx,
    tables_from_published_html,
    write_page,
)


class BuildPageTests(unittest.TestCase):
    def make_workbook(self) -> bytes:
        workbook = Workbook()
        training = workbook.active
        training.title = "Strength & <Cardio>"
        training.append(["Date", "Weight", None, "Notes"])
        training.append([datetime(2025, 4, 12, 6, 30), 82.4, None, "<script>alert('&')</script>"])
        training.append([None, None, None, None])
        training.append([datetime(2025, 4, 13), 81, None, ""])
        workbook.create_sheet("Empty Sheet")
        hidden = workbook.create_sheet("Hidden")
        hidden.sheet_state = "hidden"

        output = BytesIO()
        workbook.save(output)
        workbook.close()
        return output.getvalue()

    def test_builds_tables_for_visible_sheets_and_preserves_values(self) -> None:
        sheets = sheets_from_xlsx(self.make_workbook())
        with TemporaryDirectory() as directory:
            output_path = Path(directory) / "site" / "workouts" / "index.html"
            write_page(
                sheets,
                output_path,
                datetime(2025, 4, 14, 12, 0, tzinfo=timezone.utc),
            )
            self.assertTrue(output_path.is_file())
            page = output_path.read_text(encoding="utf-8")

        self.assertEqual(page.count("<h2 id="), 2)
        self.assertIn("Strength &amp; &lt;Cardio&gt;", page)
        self.assertIn("<table", page)
        self.assertEqual(page.count("<table"), 2)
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

import json
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from scripts.create_metadata import create_metadata, create_release_pointer


class CreateMetadataTests(unittest.TestCase):
    def test_metadata_describes_the_generated_dataset(self) -> None:
        with TemporaryDirectory() as directory:
            root = Path(directory)
            json_path = root / "workouts.json"
            html_path = root / "index.html"
            json_path.write_text(
                json.dumps(
                    [
                        {
                            "name": "Training",
                            "headers": ["Date", "Exercise"],
                            "rows": [
                                ["2025-03-11T00:00:00", "Run"],
                                ["2025-04-02", "Paddle"],
                            ],
                        }
                    ]
                ),
                encoding="utf-8",
            )
            html_path.write_text(
                '<time datetime="2025-04-03T12:30:45Z">generated</time>',
                encoding="utf-8",
            )

            metadata = create_metadata(json_path, html_path, "abc123", 987654)
            pointer = create_release_pointer(
                json_path,
                html_path,
                "https://ssobkajr.github.io/workouts/releases/987654-2/",
                987654,
                2,
            )

        self.assertEqual(
            metadata,
            {
                "generated_at_utc": "2025-04-03T12:30:45Z",
                "source_commit": "abc123",
                "workflow_run_id": 987654,
                "latest_workout_date": "2025-04-02",
                "record_count": 2,
            },
        )
        self.assertEqual(
            pointer,
            {
                "versioned_html_url": "https://ssobkajr.github.io/workouts/releases/987654-2/",
                "workflow_run_id": 987654,
                "workflow_run_attempt": 2,
                "generated_at_utc": "2025-04-03T12:30:45Z",
                "latest_workout_date": "2025-04-02",
            },
        )


if __name__ == "__main__":
    unittest.main()

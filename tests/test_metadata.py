import json
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from scripts.create_metadata import create_metadata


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


if __name__ == "__main__":
    unittest.main()

#!/usr/bin/env python3
"""Create metadata describing a generated workout data export."""

from __future__ import annotations

import argparse
from datetime import date, datetime, timezone
from html.parser import HTMLParser
import json
from pathlib import Path
import re


class GenerationTimeParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.generated_at: str | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag == "time":
            self.generated_at = dict(attrs).get("datetime")


def generated_at_utc(html_path: Path) -> str:
    parser = GenerationTimeParser()
    parser.feed(html_path.read_text(encoding="utf-8"))
    if not parser.generated_at:
        raise ValueError(f"No data generation timestamp found in {html_path}")
    timestamp = datetime.fromisoformat(parser.generated_at.replace("Z", "+00:00"))
    if timestamp.tzinfo is None:
        raise ValueError("Data generation timestamp must include a UTC timezone")
    return timestamp.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def latest_workout_date(worksheets: list[dict[str, object]]) -> str:
    dates: list[date] = []
    for worksheet in worksheets:
        headers = worksheet.get("headers", [])
        rows = worksheet.get("rows", [])
        values = [*headers, *(value for row in rows for value in row)]
        for value in values:
            if not isinstance(value, str) or not re.fullmatch(
                r"\d{4}-\d{2}-\d{2}(?:T.*)?", value
            ):
                continue
            try:
                dates.append(date.fromisoformat(value[:10]))
            except ValueError:
                continue
    if not dates:
        raise ValueError("No workout dates found in the generated JSON data")
    return max(dates).isoformat()


def create_metadata(
    json_path: Path,
    html_path: Path,
    source_commit: str,
    workflow_run_id: int,
) -> dict[str, object]:
    worksheets = json.loads(json_path.read_text(encoding="utf-8"))
    if not isinstance(worksheets, list):
        raise ValueError("Workout JSON must contain a worksheet list")
    record_count = sum(
        len(worksheet.get("rows", []))
        for worksheet in worksheets
        if isinstance(worksheet, dict)
    )
    if record_count == 0:
        raise ValueError("Workout JSON contains no records")
    return {
        "generated_at_utc": generated_at_utc(html_path),
        "source_commit": source_commit,
        "workflow_run_id": workflow_run_id,
        "latest_workout_date": latest_workout_date(worksheets),
        "record_count": record_count,
    }


def create_release_pointer(
    json_path: Path,
    html_path: Path,
    versioned_html_url: str,
    workflow_run_id: int,
    workflow_run_attempt: int,
) -> dict[str, object]:
    worksheets = json.loads(json_path.read_text(encoding="utf-8"))
    if not isinstance(worksheets, list):
        raise ValueError("Workout JSON must contain a worksheet list")
    return {
        "versioned_html_url": versioned_html_url,
        "workflow_run_id": workflow_run_id,
        "workflow_run_attempt": workflow_run_attempt,
        "generated_at_utc": generated_at_utc(html_path),
        "latest_workout_date": latest_workout_date(worksheets),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--json", type=Path, required=True, dest="json_path")
    parser.add_argument("--html", type=Path, required=True, dest="html_path")
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--source-commit", required=True)
    parser.add_argument("--workflow-run-id", type=int, required=True)
    parser.add_argument("--workflow-run-attempt", type=int)
    parser.add_argument("--versioned-html-url")
    parser.add_argument("--release-pointer", type=Path)
    args = parser.parse_args()
    try:
        metadata = create_metadata(
            args.json_path, args.html_path, args.source_commit, args.workflow_run_id
        )
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(
            json.dumps(metadata, indent=2) + "\n", encoding="utf-8"
        )
        pointer_args = (
            args.workflow_run_attempt,
            args.versioned_html_url,
            args.release_pointer,
        )
        if any(value is not None for value in pointer_args):
            if not all(value is not None for value in pointer_args):
                parser.error(
                    "--workflow-run-attempt, --versioned-html-url, and "
                    "--release-pointer must be provided together"
                )
            pointer = create_release_pointer(
                args.json_path,
                args.html_path,
                args.versioned_html_url,
                args.workflow_run_id,
                args.workflow_run_attempt,
            )
            args.release_pointer.parent.mkdir(parents=True, exist_ok=True)
            args.release_pointer.write_text(
                json.dumps(pointer, indent=2) + "\n", encoding="utf-8"
            )
    except (OSError, ValueError, json.JSONDecodeError) as error:
        parser.error(str(error))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

#!/usr/bin/env python3
"""Build a static HTML mirror of the published workout workbook."""

from __future__ import annotations

import argparse
import csv
import html
import io
import json
import os
import re
from datetime import date, datetime, time, timezone
from html.parser import HTMLParser
from io import BytesIO
from pathlib import Path
import re
import sys
import tempfile
from urllib.error import URLError
from urllib.parse import parse_qs, urlencode, urljoin, urlparse
from urllib.request import Request, urlopen

from openpyxl import load_workbook


WORKBOOK_XLSX_URL = (
    "https://docs.google.com/spreadsheets/d/e/"
    "2PACX-1vQ_0wPxGc2Kk_wzKh3Ax3K5--BiCxfBZP-gOpC3bZDWJcoJtVXSW-"
    "V9090UHQ71SCOHEKHYo9UrwH2G/pub?output=xlsx"
)
PUBLISHED_HTML_URL = (
    "https://docs.google.com/spreadsheets/d/e/"
    "2PACX-1vQ_0wPxGc2Kk_wzKh3Ax3K5--BiCxfBZP-gOpC3bZDWJcoJtVXSW-"
    "V9090UHQ71SCOHEKHYo9UrwH2G/pubhtml"
)
USER_AGENT = "WorkoutTrackerMirror/1.0 (+https://github.com/ssobkajr/ssobkajr.github.io)"
REQUEST_TIMEOUT_SECONDS = 30


def fetch_url(url: str) -> bytes:
    request = Request(url, headers={"User-Agent": USER_AGENT})
    with urlopen(request, timeout=REQUEST_TIMEOUT_SECONDS) as response:
        return response.read()


def cell_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    return str(value)


def is_empty_cell(value: object) -> bool:
    return value is None or value == ""


def compact_rows(rows: list[list[object]]) -> list[list[object]]:
    """Drop fully empty rows and columns while preserving cell types and order."""
    rows = [row for row in rows if any(not is_empty_cell(value) for value in row)]
    if not rows:
        return []

    width = max(map(len, rows))
    keep_columns = [
        column
        for column in range(width)
        if any(
            column < len(row) and not is_empty_cell(row[column])
            for row in rows
        )
    ]
    return [
        [row[column] if column < len(row) else None for column in keep_columns]
        for row in rows
    ]


def sheets_from_xlsx(data: bytes) -> list[tuple[str, list[list[object]]]]:
    workbook = load_workbook(BytesIO(data), data_only=True, read_only=True)
    try:
        sheets = [
            (worksheet.title, compact_rows([list(row) for row in worksheet.iter_rows(values_only=True)]))
            for worksheet in workbook.worksheets
            if worksheet.sheet_state == "visible"
        ]
    finally:
        workbook.close()
    validate_sheets(sheets)
    return sheets


def validate_sheets(sheets: list[tuple[str, list[list[object]]]]) -> None:
    if not sheets:
        raise ValueError("The published workbook has no visible worksheets.")
    if not any(rows for _, rows in sheets):
        raise ValueError("The published workbook contains no usable, non-empty rows.")


class PublishedWorkbookParser(HTMLParser):
    """Extract sheet links and table cells from Google's published HTML."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.sheet_links: list[tuple[str, str]] = []
        self.tables: list[dict[str, object]] = []
        self._anchor: tuple[str, list[str]] | None = None
        self._table_stack: list[dict[str, object]] = []
        self._row: list[str] | None = None
        self._cell: list[str] | None = None
        self._preferred_table_depth: int | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attributes = dict(attrs)
        if tag == "a":
            self._anchor = (attributes.get("href") or "", [])
        elif tag == "table":
            table: dict[str, object] = {
                "class": attributes.get("class", ""),
                "rows": [],
            }
            self.tables.append(table)
            self._table_stack.append(table)
            if "waffle" in str(table["class"]).split():
                self._preferred_table_depth = len(self._table_stack)
        elif tag == "tr" and self._table_stack:
            self._row = []
        elif tag in ("td", "th") and self._row is not None:
            self._cell = []
        elif tag == "br" and self._cell is not None:
            self._cell.append(" ")

    def handle_data(self, data: str) -> None:
        if self._cell is not None:
            self._cell.append(data)
        if self._anchor is not None:
            self._anchor[1].append(data)

    def handle_endtag(self, tag: str) -> None:
        if tag in ("td", "th") and self._cell is not None and self._row is not None:
            self._row.append(" ".join("".join(self._cell).split()))
            self._cell = None
        elif tag == "tr" and self._row is not None and self._table_stack:
            rows = self._table_stack[-1]["rows"]
            assert isinstance(rows, list)
            rows.append(self._row)
            self._row = None
        elif tag == "table" and self._table_stack:
            self._table_stack.pop()
            if self._preferred_table_depth is not None and len(self._table_stack) < self._preferred_table_depth:
                self._preferred_table_depth = None
        elif tag == "a" and self._anchor is not None:
            href, text = self._anchor
            self.sheet_links.append((href, " ".join("".join(text).split())))
            self._anchor = None


def discover_sheet_links(page_url: str, page: bytes) -> list[tuple[str, str]]:
    parser = PublishedWorkbookParser()
    parser.feed(page.decode("utf-8-sig", errors="replace"))
    discovered: dict[str, str] = {}

    page_gid = parse_qs(urlparse(page_url).query).get("gid", [None])[0]
    if page_gid is not None:
        discovered[page_gid] = ""

    for href, name in parser.sheet_links:
        absolute_url = urljoin(page_url, href)
        parsed = urlparse(absolute_url)
        if parsed.netloc.lower() not in ("docs.google.com", "www.docs.google.com"):
            continue
        if not parsed.path.endswith("/pubhtml"):
            continue
        gid = parse_qs(parsed.query).get("gid", [None])[0]
        if gid is not None:
            discovered.setdefault(gid, name)
            if not discovered[gid] and name:
                discovered[gid] = name

    if not discovered:
        discovered["0"] = ""

    return [(gid, name or f"Worksheet {index}") for index, (gid, name) in enumerate(discovered.items(), 1)]


def tables_from_published_html(page: bytes) -> list[list[list[str]]]:
    parser = PublishedWorkbookParser()
    parser.feed(page.decode("utf-8-sig", errors="replace"))
    waffle_tables = [
        table["rows"]
        for table in parser.tables
        if "waffle" in str(table["class"]).split() and table["rows"]
    ]
    candidates = waffle_tables or [
        table["rows"] for table in parser.tables if table["rows"]
    ]
    return [
        [[str(value) for value in row] for row in rows]
        for rows in candidates
        if isinstance(rows, list)
    ]


def sheets_from_published_html() -> list[tuple[str, list[list[object]]]]:
    workbook_page = fetch_url(PUBLISHED_HTML_URL)
    sheet_links = discover_sheet_links(PUBLISHED_HTML_URL, workbook_page)
    sheets: list[tuple[str, list[list[object]]]] = []
    for gid, name in sheet_links:
        query = urlencode({"gid": gid, "single": "true"})
        sheet_url = f"{PUBLISHED_HTML_URL}?{query}"
        try:
            page = fetch_url(sheet_url)
        except (OSError, URLError, TimeoutError) as error:
            raise RuntimeError(f"Could not download published worksheet {name!r} (gid {gid}): {error}") from error
        tables = tables_from_published_html(page)
        rows = compact_rows(tables[0]) if tables else []
        sheets.append((name, rows))
    validate_sheets(sheets)
    return sheets


def worksheet_id(name: str, index: int, used: set[str]) -> str:
    slug = re.sub(r"[^a-z0-9]+", "-", name.casefold()).strip("-") or "worksheet"
    candidate = slug
    if candidate in used:
        candidate = f"{slug}-{index}"
    suffix = 2
    while candidate in used:
        candidate = f"{slug}-{index}-{suffix}"
        suffix += 1
    used.add(candidate)
    return candidate


def render_table(rows: list[list[object]], worksheet_name: str) -> str:
    if not rows:
        return (
            '<table class="data-table"><caption>'
            f"No non-empty rows in {html.escape(worksheet_name)}."
            "</caption><tbody></tbody></table>"
        )

    width = max(map(len, rows))
    header = rows[0] + [""] * (width - len(rows[0]))
    parts = ['<table class="data-table"><thead><tr>']
    parts.extend(
        f'<th scope="col">{html.escape(cell_text(value))}</th>' for value in header
    )
    parts.append("</tr></thead><tbody>")
    for row in rows[1:]:
        padded = row + [""] * (width - len(row))
        parts.append("<tr>")
        parts.extend(
            f"<td>{html.escape(cell_text(value))}</td>" for value in padded
        )
        parts.append("</tr>")
    parts.append("</tbody></table>")
    return "".join(parts)


def render_page(
    sheets: list[tuple[str, list[list[object]]]],
    refreshed_at: datetime | None = None,
    data_version: str | None = None,
    release_url: str | None = None,
) -> str:
    validate_sheets(sheets)
    refreshed_at = refreshed_at or datetime.now(timezone.utc)
    if refreshed_at.tzinfo is None:
        refreshed_at = refreshed_at.replace(tzinfo=timezone.utc)
    refreshed_at = refreshed_at.astimezone(timezone.utc)
    data_version = data_version or refreshed_at.strftime("%Y%m%dT%H%M%SZ")
    if not re.fullmatch(r"[A-Za-z0-9._-]+", data_version):
        raise ValueError("Data version must contain only letters, numbers, dots, underscores, or hyphens.")
    timestamp = refreshed_at.strftime("%Y-%m-%d %H:%M:%S UTC")
    machine_timestamp = refreshed_at.strftime("%Y-%m-%dT%H:%M:%SZ")

    used_ids: set[str] = set()
    entries: list[tuple[str, str, list[list[object]]]] = []
    for index, (name, rows) in enumerate(sheets, 1):
        entries.append((worksheet_id(name, index, used_ids), name, rows))

    parts = [
        "<!doctype html>",
        '<html lang="en"><head><meta charset="utf-8">',
        '<meta name="viewport" content="width=device-width, initial-scale=1">',
        '<meta name="description" content="Read-only workout, paddling, body-weight, and training calendar">',
        f'<link rel="alternate" type="application/json" href="/workouts/workouts-{html.escape(data_version, quote=True)}.json">',
        f'<link rel="alternate" type="text/csv" href="/workouts/workouts-{html.escape(data_version, quote=True)}.csv">',
        "<title>Scott&#39;s Workout Tracker</title>",
        "<style>",
        ":root{color-scheme:light;--ink:#17202a;--muted:#52606d;--line:#cbd5df;--accent:#075985;--surface:#fff;--wash:#f2f6fa}",
        "*{box-sizing:border-box}",
        "body{margin:0;background:var(--wash);color:var(--ink);font:16px/1.55 system-ui,-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif}",
        "header,main{width:min(100% - 2rem,75rem);margin-inline:auto}",
        "header{padding:2rem 0 1rem}",
        "h1{font-size:clamp(1.8rem,5vw,2.7rem);line-height:1.15;margin:0 0 .4rem}",
        "h2{font-size:1.45rem;margin:2.5rem 0 .75rem;scroll-margin-top:1rem}",
        ".description,.refreshed{color:var(--muted);margin:.35rem 0}",
        "nav{background:var(--surface);border:1px solid var(--line);border-radius:.65rem;padding:1rem 1.25rem;margin:1.25rem 0}",
        "nav h2{font-size:1.1rem;margin:0 0 .5rem}",
        "nav ul{margin:0;padding-left:1.25rem;columns:2;column-gap:2rem}",
        "nav li{break-inside:avoid;margin:.2rem 0}",
        "a{color:var(--accent);text-underline-offset:.15em}",
        ".table-scroll{overflow-x:auto;background:var(--surface);border:1px solid var(--line);border-radius:.5rem}",
        ".data-table{border-collapse:separate;border-spacing:0;min-width:100%;width:max-content;max-width:100%}",
        ".data-table caption{text-align:left;padding:.8rem 1rem;color:var(--muted)}",
        ".data-table th,.data-table td{padding:.65rem .8rem;border-bottom:1px solid var(--line);border-right:1px solid var(--line);text-align:left;vertical-align:top;white-space:pre-wrap;overflow-wrap:anywhere;max-width:32rem}",
        ".data-table th{position:sticky;top:0;background:#e8f0f7;font-weight:650;z-index:1}",
        ".data-table tr:last-child td{border-bottom:0}",
        ".data-table th:last-child,.data-table td:last-child{border-right:0}",
        "section{margin-bottom:2.5rem}",
        "@media(max-width:40rem){header,main{width:min(100% - 1rem,75rem)}header{padding-top:1.25rem}nav ul{columns:1}.data-table th,.data-table td{padding:.55rem .65rem;max-width:16rem}}",
        "</style></head><body>",
        "<header><h1>Scott&#39;s Workout Tracker</h1>",
        '<p class="description">Read-only workout, paddling, body-weight, and training calendar</p>',
        f'<p class="refreshed"><strong>Last refreshed:</strong> <time datetime="{machine_timestamp}">{timestamp}</time></p></header>',
        f'<p class="description"><a href="{html.escape(release_url, quote=True)}">Open this versioned static snapshot</a> · <a href="/workouts/latest-release.json">Latest release details</a></p>'
        if release_url
        else "",
        "<main>",
        '<nav aria-label="Worksheet contents"><h2>Worksheets</h2><ul>',
    ]
    for sheet_id, name, _ in entries:
        parts.append(
            f'<li><a href="#{html.escape(sheet_id, quote=True)}">{html.escape(name)}</a></li>'
        )
    parts.append("</ul></nav>")
    for sheet_id, name, rows in entries:
        parts.append(
            f'<section aria-labelledby="{html.escape(sheet_id, quote=True)}">'
            f'<h2 id="{html.escape(sheet_id, quote=True)}">{html.escape(name)}</h2>'
            f'<div class="table-scroll">{render_table(rows, name)}</div></section>'
        )
    parts.extend(["</main></body></html>", ""])
    return "\n".join(parts)


def json_value(value: object) -> object:
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    return value


def render_json(sheets: list[tuple[str, list[list[object]]]]) -> str:
    validate_sheets(sheets)
    worksheets = []
    for name, rows in sheets:
        headers = [cell_text(value) for value in rows[0]] if rows else []
        data_rows = rows[1:] if rows else []
        worksheets.append(
            {
                "name": name,
                "headers": headers,
                "rows": [
                    [json_value(value) for value in row]
                    for row in data_rows
                ],
            }
        )
    return json.dumps(worksheets, ensure_ascii=False, indent=2) + "\n"


def csv_headers(headers: list[str]) -> list[str]:
    used = {"worksheet"}
    result = []
    for index, header in enumerate(headers, 1):
        base = header or f"Column {index}"
        candidate = base
        suffix = 2
        while candidate in used:
            candidate = f"{base} ({suffix})"
            suffix += 1
        used.add(candidate)
        result.append(candidate)
    return result


def render_csv(sheets: list[tuple[str, list[list[object]]]]) -> str:
    validate_sheets(sheets)
    normalized = []
    fieldnames = ["worksheet"]
    for name, rows in sheets:
        headers = csv_headers([cell_text(value) for value in rows[0]]) if rows else []
        for header in headers:
            if header not in fieldnames:
                fieldnames.append(header)
        normalized.append((name, headers, rows[1:] if rows else []))

    text_output = io.StringIO(newline="")
    writer = csv.DictWriter(text_output, fieldnames=fieldnames, lineterminator="\n")
    writer.writeheader()
    for name, headers, rows in normalized:
        for row in rows:
            record = {"worksheet": name}
            for index, header in enumerate(headers):
                value = row[index] if index < len(row) else None
                record[header] = cell_text(value) if value is not None else ""
            writer.writerow(record)
    return text_output.getvalue()


def write_outputs(
    sheets: list[tuple[str, list[list[object]]]],
    index_path: Path,
    refreshed_at: datetime | None = None,
    data_version: str | None = None,
    release_url: str | None = None,
) -> None:
    validate_sheets(sheets)
    refreshed_at = refreshed_at or datetime.now(timezone.utc)
    if refreshed_at.tzinfo is None:
        refreshed_at = refreshed_at.replace(tzinfo=timezone.utc)
    refreshed_at = refreshed_at.astimezone(timezone.utc)
    data_version = data_version or refreshed_at.strftime("%Y%m%dT%H%M%SZ")
    if not re.fullmatch(r"[A-Za-z0-9._-]+", data_version):
        raise ValueError("Data version must contain only letters, numbers, dots, underscores, or hyphens.")

    json_content = render_json(sheets)
    csv_content = render_csv(sheets)
    content = {
        index_path.name: render_page(sheets, refreshed_at, data_version, release_url),
        "workouts.json": json_content,
        "workouts.csv": csv_content,
        f"workouts-{data_version}.json": json_content,
        f"workouts-{data_version}.csv": csv_content,
    }
    output_directory = index_path.parent
    output_directory.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".workouts-", dir=output_directory) as staging:
        staging_path = Path(staging)
        for filename, text in content.items():
            (staging_path / filename).write_text(text, encoding="utf-8", newline="")
        for filename in content:
            os.replace(staging_path / filename, output_directory / filename)


def build(
    output_path: Path,
    data_version: str | None = None,
    release_url: str | None = None,
) -> None:
    try:
        workbook_data = fetch_url(WORKBOOK_XLSX_URL)
        sheets = sheets_from_xlsx(workbook_data)
        print(f"Built from published XLSX with {len(sheets)} visible worksheets.")
    except Exception as xlsx_error:
        print(f"XLSX download or parsing failed; trying published HTML: {xlsx_error}", file=sys.stderr)
        try:
            sheets = sheets_from_published_html()
        except Exception as html_error:
            raise RuntimeError(
                "Could not retrieve usable worksheet data from either the published XLSX "
                f"({xlsx_error}) or published HTML ({html_error})."
            ) from html_error
        print(f"Built from published HTML with {len(sheets)} visible worksheets.")
    write_outputs(
        sheets,
        output_path,
        data_version=data_version,
        release_url=release_url,
    )
    print(f"Wrote {output_path}, {output_path.parent / 'workouts.json'}, and {output_path.parent / 'workouts.csv'}")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).resolve().parents[1] / "site" / "workouts" / "index.html",
        help="HTML output path (defaults to site/workouts/index.html)",
    )
    parser.add_argument(
        "--version",
        help="Version identifier for immutable JSON and CSV filenames",
    )
    parser.add_argument(
        "--release-url",
        help="Public URL of this deployment's versioned HTML snapshot",
    )
    args = parser.parse_args()
    try:
        build(args.output, args.version, args.release_url)
    except Exception as error:
        print(f"Build failed: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

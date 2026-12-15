# Workout tracker mirror

This repository builds a static, searchable HTML mirror of the publicly published Google Sheets workbook. It also publishes `workouts.json` and `workouts.csv` from the same refresh; the CSV identifies each record's source worksheet. The page and data files contain every visible worksheet's published data and do not embed Google Sheets or load workbook content in the browser.

The public page is [https://ssobkajr.github.io/workouts/](https://ssobkajr.github.io/workouts/). Every worksheet and all of its published data are public.

The scheduled GitHub Actions workflow refreshes the page every 15 minutes. To run it immediately, open **Actions → Publish workouts → Run workflow** and select the `main` branch.

To enable deployment, open **Settings → Pages → Build and deployment → Source** and select **GitHub Actions**.

## Troubleshooting

- **Download failure:** Confirm the workbook is still published to the web and that its published XLSX or HTML URL is reachable. The builder uses XLSX first and falls back to the published worksheet HTML.
- **Parsing failure:** Check that the workbook still has visible worksheets and non-empty data. The build log reports whether XLSX or HTML parsing failed.
- **Test failure:** Run `python -m pip install -r requirements.txt` and `python -m unittest discover -s tests -v` locally.
- **Deployment failure:** Inspect the failed run under **Actions**. Confirm Pages uses **GitHub Actions** as its source and that the workflow's `github-pages` environment is available.

For a local test build, run `python scripts/build.py`. It writes `site/workouts/index.html`.

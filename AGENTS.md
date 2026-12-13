# AGENTS.md — Facebook Ad Scrapper

## What this repo is

A local toolkit for **Facebook ads in Cambodia** and creative review. It is **Facebook-only and Cambodia-only**, and the live collector is a rolling sample, not a nationwide census. Do not broaden it to other platforms, countries, or historical ads without explicit approval.

The repo has three separate jobs:

- `collect_kh.py` — live Cambodia Facebook ad collection through SearchApi's Meta Ad Library.
- `ads.py` — audit local creative samples, or pull ads from an ad account you manage via the Meta Marketing API. Optional AI review uses Codex.
- `links.py` — manually watch saved Facebook Ad Library pages. It makes no network calls.

## Read first

- `README.md` is the human quick start.
- This file is for agent working rules and environment setup.

## Layout

```text
facebook-ad-scrapper/
  README.md
  AGENTS.md
  requirements.txt
  .env.example
  ads.py
  collect_kh.py
  links.py
  organize_kh.py
  make_doc.py
  make_pdf.py
  Watch Ads.cmd
  examples/
    ads.json
    assets/
  tests/
  collected/         # runtime data, gitignored
  dist/              # generated reports, gitignored
```

`collected/` holds the SQLite database, cumulative CSV, and raw SearchApi batches. `dist/` holds generated Word/PDF reports. Both are local runtime output and must not be committed.

## Environment

- Python 3.10+ and `uv`.
- Google Chrome at its standard Windows path is required for `make_pdf.py`.
- No API key is needed for tests, the bundled example audit, or the link watcher.
- `SEARCHAPI_API_KEY` is needed only for live `collect_kh.py` runs.
- `META_ACCESS_TOKEN` and `META_AD_ACCOUNT_ID` are needed only for `ads.py pull` against an ad account you manage.

Run everything with the project requirements:

```sh
uv run --with-requirements requirements.txt <command>
```

## Where the SearchApi key lives

1. Sign in or sign up at `https://www.searchapi.io`.
2. Open the **Dashboard**.
3. Copy the API key. If it is not visible there, check the account/settings area or ask the account owner; key labels and menus can change.
4. Put it in the environment, not in the repository:

   PowerShell:

   ```powershell
   $env:SEARCHAPI_API_KEY = "paste-key-here"
   ```

   macOS/Linux:

   ```sh
   export SEARCHAPI_API_KEY="paste-key-here"
   ```

5. Run the collector:

   ```sh
   uv run --with-requirements requirements.txt python collect_kh.py --max-requests 6
   ```

Important:

- The repo does **not** auto-load `.env`. `.env.example` is only a template. If you create `.env`, export or load the variables yourself.
- Never commit, print, or paste the key. It is a bearer credential. Rotate/revoke it in SearchApi if it leaks.
- The SearchApi key is separate from Meta's `META_ACCESS_TOKEN`; do not mix them.
- Every SearchApi call consumes a request/search. Check plan/usage in the dashboard before running large sweeps.
- If the key is missing or invalid, `collect_kh.py` exits nonzero with a key/request error. Keep existing data intact.

## Common commands

Run the offline suite:

```sh
uv run --with-requirements requirements.txt python -m unittest discover -s tests -v
```

Audit the bundled examples:

```sh
uv run --with-requirements requirements.txt python ads.py audit examples/ads.json --out dist/example-audit.xlsx
```

## Recommended data workflow: search -> organize -> report

Short version: **collect/search -> organize (CSV/workbook) -> review -> PDF**. The PDF is generated from SQLite, not directly from the CSV; run `organize_kh.py` after collection before the report.

| Stage | Command | Output | What to check |
|---|---|---|---|
| 1. Search/collect | `python collect_kh.py --max-requests 6` | `collected/ads.sqlite3`, `collected/ads.csv`, `collected/raw/` | counts, exit code, partial/failure |
| 2. Organize | `python organize_kh.py` | `collected/Cambodia_Ad_Overview.xlsx`, `collected/ads_organized.csv` | counts, date range, missing captions, data quality |
| 3. Review | open the workbook or filter the CSV | — | easy-to-read view; do not hand-edit generated files |
| 4. Report | `python make_doc.py` (optional DOCX), `python make_pdf.py` | `dist/Cambodia_Ad_Research_Document.docx` / `.pdf` | pages/links, all ads present, Khmer text |

Commands:

```sh
uv run --with-requirements requirements.txt python collect_kh.py --max-requests 6
uv run --with-requirements requirements.txt python organize_kh.py
uv run --with-requirements requirements.txt python make_doc.py
uv run --with-requirements requirements.txt python make_pdf.py
```

Notes:

- `collected/ads.csv` is the collector's cumulative export; `collected/ads_organized.csv` is the cleaner organized view for Excel/filtering. The PDF and DOCX read `collected/ads.sqlite3`, not either CSV.
- The workbook is the first thing to open after organizing: Dashboard, Ads, Full captions, Advertisers, and Data quality sheets.
- If collection is partial or exits nonzero, do not treat the data as complete. Fix/rerun collection, then re-run organize and the report.
- If you rerun collection, re-run organize before generating the PDF; otherwise the report can be stale relative to the new data.
- `collect_kh.py --max-requests 6` is a request budget, not a guarantee of complete coverage.

Link watcher: double-click `Watch Ads.cmd` on Windows, or run `python links.py`. It reads only the top level of `inbox`; no key, login, or network calls.

## Data and output rules

- The SQLite database is canonical. Deduplicate by Ad Library ID.
- `last_seen` means the last observation, not proof the ad is live now.
- The Cambodia dataset is a sample, not a census. Do not describe it as complete.
- Spend, impressions, conversions, and ROI are not available. Do not invent performance claims.
- Creative URLs can expire; the collector does not download images or videos.
- Keep CSV exports formula-safe and UTF-8/BOM for Excel. Preserve Khmer text.
- Generated reports should be regenerated from the database, not hand-edited.
- `ad-links.csv`, `collected/`, `dist/`, `.env`, and credentials are gitignored.

## Code rules

- Prefer small, reviewable diffs. Do not rewrite working paths without a reason.
- Tests must be offline: no SearchApi, Meta, or Facebook network calls, and no secrets.
- `collect_kh.py` should keep active Facebook ads in Cambodia, validate IDs, and never fabricate data. Provider errors must not overwrite good data; exit nonzero after saving safe partial results.
- `ads.py` should keep images local and inside the input directory, limit to two images, and not download remote URLs. AI results are suggestions, not measured lift.
- `links.py` should parse only Facebook Ad Library IDs and make no network calls.
- When behavior changes, update `README.md` and this file if the agent workflow or setup changes.

## Git and security

- Use a feature branch, commit, push, and open a PR when the workflow requires it.
- Use concise commit messages with context.
- Check `git status` and `git diff --check` before committing.
- Never commit `.env`, SearchApi/Meta credentials, collected data, or generated reports. Do not force-add ignored files.
- If a secret enters Git or a commit, rotate it; deleting the file is not enough.
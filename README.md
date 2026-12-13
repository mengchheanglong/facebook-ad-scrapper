# Facebook Ad Scrapper

A local toolkit for **Facebook ads in Cambodia** and creative review. It is not a general-purpose ad scraper: the live collector is Facebook-only and Cambodia-only, and it collects a rolling sample, not a census.

## What it does

- `collect_kh.py` — queries SearchApi's Meta Ad Library for active Cambodia Facebook ads, deduplicates by Ad Library ID, and stores raw responses plus a SQLite/CSV dataset.
- `organize_kh.py` — rebuilds a clean overview workbook and a compact CSV from the SQLite data.
- `make_doc.py` — builds a Word research report.
- `make_pdf.py` — builds a landscape PDF research report.
- `ads.py` — audits local creative samples, or pulls ads from an ad account you manage via the Meta Marketing API. Optional AI review uses Codex vision.
- `links.py` — manually watches saved Facebook Ad Library pages for ad IDs. It makes no network calls.

## Quick start

Requirements: Python 3.10+, `uv`, and Google Chrome for PDF export. Install dependencies with:

```sh
uv run --with-requirements requirements.txt python -m unittest discover -s tests -v
```

Audit the two bundled examples offline:

```sh
uv run --with-requirements requirements.txt python ads.py audit examples/ads.json --out dist/example-audit.xlsx
```

For live Cambodia collection, set `SEARCHAPI_API_KEY` in your environment (never commit it), then:

```sh
uv run --with-requirements requirements.txt python collect_kh.py --max-requests 6
uv run --with-requirements requirements.txt python organize_kh.py
uv run --with-requirements requirements.txt python make_pdf.py
```

Generated data goes to `collected/` and generated reports go to `dist/`. Both are gitignored. See `.env.example` for the variable names. For agent/contributor setup and where the SearchApi key is found, see [AGENTS.md](AGENTS.md). The repo does not auto-load `.env`; export the variables in your shell.

## Data workflow

Use this order after collecting; there is no automatic chain:

1. **Search/collect:** `python collect_kh.py --max-requests 6` writes `collected/ads.sqlite3`, `collected/ads.csv`, and raw batches.
2. **Organize:** `python organize_kh.py` rebuilds `collected/Cambodia_Ad_Overview.xlsx` and `collected/ads_organized.csv`.
3. **Review:** open the workbook (Dashboard, Ads, Full captions, Advertisers, Data quality) or filter the CSV. Do not hand-edit generated files.
4. **Report:** run `python make_pdf.py` for `dist/Cambodia_Ad_Research_Document.pdf`; `make_doc.py` writes the optional DOCX.

The reports read the SQLite database, not the CSVs. If you collect more data, rerun organize before generating the PDF. If collection is partial or exits nonzero, do not treat the data as complete. `--max-requests 6` is a budget, not a coverage guarantee.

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
    assets/          # bundled sample images
  tests/
  collected/         # runtime: SQLite, CSV, raw API batches (ignored)
  dist/              # generated reports (ignored)
```

## Cambodia collector

`collect_kh.py` uses six default Khmer/English searches and up to six SearchApi requests per run. It keeps active Facebook placements, deduplicates by Ad Library ID, and writes cumulative outputs. `--query` replaces the default sweep; `--max-requests` controls the budget (1–20). Use `--key-stdin` to read the key without putting it in a shell command.

Important limits:

- This is a rolling keyword/advertiser sample, not a nationwide census.
- `status_as_last_seen` means the source reported the ad active at the last observation; it is not live verification now.
- Creative URLs can expire. The collector does not download images or videos.
- Spend, impressions, conversions and ROI are not available.
- Close the CSV in Excel before replacing it; the exporter writes atomically but Excel can hold a file lock.

## Creative audit

`ads.py audit` reads a JSON list of ads and writes an Excel review. Each record needs `business`; optional fields include `caption`, `brief`, `cta`, `url`, `id` and `images` (up to two local PNG/JPEG files). Images must stay inside the input directory; remote image URLs are not downloaded.

The bundled `examples/ads.json` uses supplied screenshots and research notes, not live Facebook results. The dental caption is an English summary. Verify Khmer wording, medical claims, prices and final terms with the advertiser.

Without `--ai`, the audit is local and deterministic. With `--ai`, it calls the Codex CLI (`gpt-6-astra` by default; override with `AD_MODEL`) and consumes usage. Results are creative suggestions, not measured lift.

For an account you manage:

```sh
# Set META_ACCESS_TOKEN (ads_read) and META_AD_ACCOUNT_ID in your environment.
uv run --with-requirements requirements.txt python ads.py pull --business "Restaurant name" --query "omakase" --out account.json
uv run --with-requirements requirements.txt python ads.py audit account.json --out account.xlsx
```

This is account data, not global competitor search. It returns up to five pages of 50 account ads, including non-active statuses; `--query` filters locally. IDs are account ad IDs; creative links may expire. Treat exports as private.

## Link watcher

Double-click `Watch Ads.cmd` on Windows. It opens the `inbox` folder and the Facebook Ad Library, then runs `links.py`. Confirm Cambodia, Facebook and Active filters. Save the page as HTML (Ctrl+S) into `inbox`, or copy the results including "Library ID" lines into a UTF-8 `.txt` file there. Keep the console open.

Only the top level of `inbox` is watched. `ad-links.csv` gains one canonical URL per ID; repeats are skipped even across restarts. No login is needed and the script never visits Facebook by itself. Scripts and image-only screenshots are not parsed. Only saved content is read, so country, placement, current status and full coverage cannot be confirmed.

## Tests

```sh
uv run --with-requirements requirements.txt python -m unittest discover -s tests -v
```

The suite covers creative mapping and formula safety, path guards, bundled examples, link parsing/watcher behaviour, and CSV export/office handoff. It does not call Facebook, SearchApi or the Meta API.

## Privacy and limits

- Facebook-only and Cambodia-only. Instagram, TikTok, other countries and historical ads are not covered.
- This is ad research, not an analytics guarantee. Do not treat it as performance data.
- Use permitted sources and follow Meta's terms. Do not collect private profiles, posts or comments.
- Keep `.env` and `collected/` out of Git; generated reports in `dist/` are also ignored. The sample images are local demo assets.
- If PDF export fails, check that Chrome is installed at its standard Windows path. Close any workbook holding a CSV before regenerating it.

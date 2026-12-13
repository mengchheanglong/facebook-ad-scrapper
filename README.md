# Ad research • Cambodia

## On-demand Cambodia collection

`collect_kh.py` queries SearchApi, not Facebook directly. It sweeps six Khmer/English searches across categories and keeps active Facebook placements. SearchApi requires a keyword, advertiser or location query, so this is a rolling sample, not nationwide census coverage. Across runs, listings are deduplicated by Ad Library ID. Last-seen status is not a guarantee a historical row is still active. Creative URLs can expire; the collector does not copy images or videos. If a value exceeds Excel’s cell limit, the CSV points to the full value in SQLite rather than truncating it.

Outputs under `collected/`: `ads.csv` (UTF-8 Excel import; set ID columns to Text to preserve long identifiers), `ads.sqlite3` and immutable `raw/` search batches. The Windows task `CambodiaAdCollector` is disabled; the collector runs only on request. It uses up to six SearchApi requests per run. Logs and Windows-user-encrypted credentials are under `%LOCALAPPDATA%\CambodiaAdCollector`, outside Git. Close the CSV in Excel if it prevents replacement; SQLite and raw batches are retained. No AI is used.

Run on demand in PowerShell using the configured credential:

```powershell
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy RemoteSigned -File "$env:LOCALAPPDATA\CambodiaAdCollector\Run.ps1"
```

Add `-MaxRequests 1` for a quick check. With `SEARCHAPI_API_KEY` set locally, you can instead run `python collect_kh.py --max-requests 6` from the project and use repeatable `--query` flags to replace the default searches.

## Clean overview and document

After collection, run:

```sh
uv run --with-requirements requirements.txt python organize_kh.py
uv run --with-requirements requirements.txt python make_doc.py
```

The organizer rebuilds `collected/Cambodia_Ad_Overview.xlsx` and `collected/ads_organized.csv` from the database. The workbook has a dashboard, a review-ready Ads view with caption previews, full captions, advertiser groups and a data-quality sheet. The CSV has URL arrays and asset counts rather than large embedded JSON.

`make_pdf.py` exports a landscape PDF, `Cambodia_Ad_Research_Document.pdf`, using Google Chrome’s headless print-to-PDF. It uses the same ad database and includes the cover, scope, at-a-glance metrics, format split, top advertisers, all ads grouped by advertiser with full captions and sources, data-quality notes and reproduction instructions. Chrome must be available at its standard Windows path.

`make_doc.py` writes `Cambodia_Ad_Research_Document.docx`: a cover, scope and coverage limits, at-a-glance metrics, format split, top advertisers, all ads grouped by advertiser with full captions and sources, data-quality notes and reproduction instructions. If Excel holds `ads.csv`, close it before rerunning the organizer or replacing the CSV.

## Collect links only (no API or AI)

Double-click **Watch Ads.cmd** on Windows with Python 3.10+. It opens the inbox and Meta Ad Library. Confirm Cambodia, Facebook and Active filters, search a business or keyword, and scroll to load results. Save the page into `inbox` as HTML (Ctrl+S), or copy the results including “Library ID” lines into a UTF-8 `.txt` file there. Keep the console open. No login information is needed by this script.

Only the top level of `inbox` is watched. Within a few seconds `ad-links.csv` updates with one canonical URL per ID. Close Excel while collecting. Repeats are skipped even across restarts. Keep the CSV for history. Remove saved pages after processing if desired; these files may contain private page data. Stop with Ctrl+C. Terminal alternative: `python links.py` or `python links.py --once`.

Zero matches? Use English interface text with Library ID labels or copy direct ad URLs. Scripts and image-only screenshots are not parsed. Only saved content is read; the script cannot confirm country, placement, current status or full coverage. It never visits Facebook by itself. Use only permitted data.

## Creative audits

Local CLI, no server. Open **Research.xlsx** for the generated review. These two examples use the supplied Word screenshots, abridged captions and spreadsheet brief, not live Facebook results. The dental caption is a summary. Verify Khmer, medical claims and final terms with the advertiser.

## Run from this folder (uv, Python 3.10+)

```sh
uv run --with-requirements requirements.txt python ads.py audit examples/ads.json --out checklist.xlsx
uv run --with-requirements requirements.txt python ads.py audit examples/ads.json --ai --out Research.xlsx
uv run --with-requirements requirements.txt python -m unittest -v
```

Without `--ai` you get a local checklist only. With `--ai`, the signed-in Codex CLI (npm install, tested with 0.163.0, model `gpt-6-astra`, override via `AD_MODEL`) sends business, headline, caption, CTA, brief and attached images to OpenAI, once per record. This consumes usage. Only process authorized, reviewed inputs. Close the workbook before overwriting it. Results are suggestions, not measured lift.

## New research

For Cambodian competitor ads, use permitted exports or screenshots from [Meta Ad Library](https://www.facebook.com/ads/library/?active_status=active&ad_type=all&country=KH). Copy the JSON format in examples. Use a nonempty list of objects with business and optional string fields caption, source, id, url, headline, cta, brief. `images` holds local filenames under the JSON directory: original first, optional revision second. No profiles, posts or comments are crawled. The three sample images stay local, excluded from Git; restore image1.png, image2.jpg, image3.jpeg from the supplied Word document's word/media folder if moving the code without them.

For an account you manage, supply META_ACCESS_TOKEN (ads_read) and META_AD_ACCOUNT_ID in your environment, never in a file or chat. Then:

```sh
uv run --with-requirements requirements.txt python ads.py pull --business "Restaurant name" --query "omakase" --out account.json
uv run --with-requirements requirements.txt python ads.py audit account.json --out account.xlsx
```

This is not global competitor search. `--business` labels the account, optional `--query` filters name, caption and headline locally across up to five pages of 50 account ads (all returned statuses). IDs are account ad IDs; URL is the destination when available. Dynamic creatives may lack fields. Remote image URLs may expire and are not downloaded; attach permitted local screenshots via `images` before using vision. Treat exports as private. No messaging, spending, posting, booking or campaign changes.

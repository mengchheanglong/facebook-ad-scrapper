"""Build a landscape PDF research report from the collected Facebook ad database."""
import argparse
import collections
import datetime as dt
import html
import json
import os
import pathlib
from pathlib import Path
import shutil
import sqlite3
import subprocess
import tempfile

CHROME = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
GREEN = "#123831"
LIGHT = "#f2f6f4"
ACCENT = "#fff1cd"
GREY = "#5b6770"
DARK = "#1f2937"
LINK = "#0563c1"


def esc(value):
    return html.escape("" if value is None else str(value), quote=True)


def fmt_date(value):
    return (value or "Not provided").replace("T", " ").replace("+00:00", " UTC")


def source_text(row):
    seen, result = set(), []
    for event in row.get("provenance") or []:
        query = event.get("query") or "Unknown query"
        if query not in seen:
            seen.add(query)
            result.append(query)
    return "; ".join(result)


def load(db_path):
    db = sqlite3.connect(db_path)
    rows = []
    for payload, first, last, provenance in db.execute(
            "SELECT payload,first_seen,last_seen,provenance FROM ads ORDER BY id"):
        row = json.loads(payload)
        row["first_seen_utc"] = first
        row["last_seen_utc"] = last
        row["provenance"] = json.loads(provenance)
        rows.append(row)
    db.close()
    return rows


def css():
    return """
    @page { size: A4 landscape; margin: 12mm 12mm 16mm 12mm; }
    * { box-sizing: border-box; }
    html { font-size: 10pt; }
    body {
      margin: 0;
      color: #1f2937;
      font-family: "Segoe UI", "Khmer UI", "Noto Sans", sans-serif;
      line-height: 1.35;
      -webkit-print-color-adjust: exact;
      print-color-adjust: exact;
    }
    h1 { color: #123831; font-size: 24pt; margin: 0 0 6mm; }
    h2 { color: #123831; font-size: 17pt; margin: 0 0 2mm; }
    h3 { color: #123831; font-size: 13pt; margin: 6mm 0 2mm; }
    p { margin: 0 0 3mm; }
    .muted, .source { color: #5b6770; }
    .small { font-size: 8pt; }
    .tiny { font-size: 7pt; }
    .page { break-before: page; page-break-before: always; }
    .cover { min-height: 175mm; display: flex; flex-direction: column; justify-content: center; }
    .cover-kicker { color: #5b6770; font-size: 11pt; letter-spacing: 1.2px; font-weight: 700; }
    .cover h1 { color: #123831; font-size: 36pt; line-height: 1.08; margin: 6mm 0 4mm; max-width: 220mm; }
    .cover-meta { font-size: 15pt; color: #5b6770; margin: 0 0 12mm; }
    .cover-box { background: #123831; color: #fff; padding: 10mm 12mm; max-width: 240mm; }
    .cover-box strong { display: block; font-size: 14pt; margin-bottom: 2mm; }
    .cover-note { margin-top: 8mm; color: #5b6770; max-width: 220mm; }
    .callout { background: #fff1cd; border-left: 5px solid #123831; padding: 5mm 6mm; margin: 5mm 0; }
    .grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 4mm; margin: 4mm 0 6mm; }
    .card { border: 0.6pt solid #d0d7d2; padding: 4mm; min-height: 24mm; }
    .card .value { font-size: 20pt; color: #123831; font-weight: 700; line-height: 1.1; }
    .card .label { font-size: 8.5pt; color: #5b6770; }
    table { width: 100%; border-collapse: collapse; margin: 3mm 0 5mm; }
    th { background: #123831; color: #fff; text-align: left; font-size: 8pt; padding: 2.2mm 2mm; }
    td { border: 0.5pt solid #d0d7d2; padding: 2mm; vertical-align: top; font-size: 8pt; }
    tbody tr:nth-child(even) td { background: #f2f6f4; }
    thead { display: table-header-group; }
    tr { break-inside: avoid; page-break-inside: avoid; }
    a { color: #0563c1; text-decoration: none; }
    .id { color: #5b6770; font-size: 7pt; }
    .caption { white-space: pre-wrap; overflow-wrap: anywhere; }
    .source { color: #5b6770; font-size: 7pt; margin-top: 2mm; }
    .advertiser { margin-top: 10mm; }
    .advertiser h2 { break-after: avoid; page-break-after: avoid; }
    .advertiser .meta { color: #5b6770; font-size: 8.5pt; margin: 0 0 2mm; }
    .register { table-layout: fixed; }
    .register col.c1 { width: 4%; }
    .register col.c2 { width: 17%; }
    .register col.c3 { width: 15%; }
    .register col.c4 { width: 12%; }
    .register col.c5 { width: 19%; }
    .register col.c6 { width: 53%; }
    .register td { font-size: 7.5pt; }
    .register th { font-size: 7.5pt; }
    ul { margin: 0 0 3mm 5mm; padding: 0; }
    li { margin: 0 0 1.5mm; }
    .two { display: grid; grid-template-columns: 1fr 1fr; gap: 6mm; }
    .rule { border-top: 1pt solid #d0d7d2; margin: 6mm 0; }
    .code { background: #f2f6f4; border: 0.5pt solid #d0d7d2; padding: 3mm; font-size: 8pt; white-space: pre-wrap; }
    """


def build(rows, groups, now, date_min, date_max, formats, media_by_format, top, generated, db_path):
    parts = ['<!doctype html>', '<html lang="en">', '<head>', '<meta charset="utf-8">',
             '<title>Cambodia Facebook Ad Research</title>', f'<style>{css()}</style>', '</head>', '<body>']

    parts.append('<section class="cover">')
    parts.append('<div class="cover-kicker">CAMBODIA FACEBOOK AD RESEARCH</div>')
    parts.append('<h1>Active ads, organized</h1>')
    parts.append(f'<p class="cover-meta">{len(rows):,} ads  ·  {len(groups):,} advertisers  ·  {generated}</p>')
    parts.append('<div class="cover-box"><strong>Rolling sample from keyword searches</strong>'
                 'Not a census of every Facebook ad in Cambodia. Coverage depends on the searches used and may change on refresh.</div>')
    parts.append('<p class="cover-note">This document is a research and review aid. It records what was observed, not campaign performance. '
                 'No spend, impressions, conversions, ROI or performance conclusions are included.</p>')
    parts.append('</section>')

    parts.append('<section class="page"><h1>Contents</h1><table>')
    parts.append('<thead><tr><th>Section</th><th>Purpose</th></tr></thead><tbody>')
    for a, b in [
        ("1. Scope and coverage", "What this document includes and what it cannot claim."),
        ("2. At a glance", "Totals, format split, media coverage and date range."),
        ("3. Top advertisers", "The pages with the most ads in this sample."),
        ("4. How to read the ad register", "Columns, labels and source handling."),
        ("5. Ad register by advertiser", f"All {len(rows):,} ads, grouped by page and ordered by activity in this sample."),
        ("6. Data quality and limits", "Missing fields, coverage limits and what is not included."),
        ("7. Files and reproduction", "Where the data lives and how to rebuild it."),
    ]:
        parts.append(f'<tr><td><strong>{esc(a)}</strong></td><td>{esc(b)}</td></tr>')
    parts.append('</tbody></table></section>')

    parts.append('<section class="page"><h1>1. Scope and coverage</h1>')
    parts.append(f'<p>This document covers {len(rows):,} active Facebook ads shown in Cambodia, collected through a permitted Ad Library API sample. '
                 f'It includes {len(groups):,} advertiser pages across multiple formats and industries. The sample was built from a fixed set of Khmer and English searches, with a request cap and pagination limits.</p>')
    parts.append('<p>The source is an authorized third-party Ad Library API, not Facebook’s own commercial-ad feed. '
                 'SearchApi requires a keyword, advertiser or location query, so the result is a rolling sample rather than a complete inventory. '
                 'Coverage depends on the searches used and may change when the sample is refreshed.</p>')
    parts.append('<ul>'
                 '<li>Ads only. No ordinary posts, profiles, comments or private account data were collected.</li>'
                 '<li>Active placements are included as last observed. Last-seen status is not live verification at the time this document was opened.</li>'
                 '<li>Creative URLs can expire. Media URLs are in the database and CSV; this document records asset counts and links to the live ads.</li>'
                 '<li>No spend, impressions, conversions, ROI or performance conclusions are included.</li>'
                 '</ul>')
    parts.append('<div class="callout"><strong>Coverage limit:</strong> “all kinds of ads” here means formats, industries and sources in the sample. '
                 'It does not mean every ad that exists in Cambodia.</div>')
    parts.append('</section>')

    parts.append('<section class="page"><h1>2. At a glance</h1>')
    parts.append('<div class="grid">')
    cards = [
        (f"{len(rows):,}", "Ads in sample"),
        (f"{len(groups):,}", "Advertisers"),
        (f"{formats.get('video_assets (derived)', 0):,}", "Video-asset ads"),
        (f"{formats.get('image_assets (derived)', 0):,}", "Image-asset ads"),
        (f"{sum(len(r.get('images') or []) for r in rows):,}", "Image assets"),
        (f"{sum(len(r.get('videos') or []) for r in rows):,}", "Video assets"),
        (f"{sum(bool(r.get('images')) for r in rows):,}", "Ads with an image"),
        (f"{sum(bool(r.get('videos')) for r in rows):,}", "Ads with a video"),
        (f"{sum(not (r.get('caption') or '').strip() for r in rows):,}", "Missing captions"),
        (f"{sum(len(r.get('caption') or '') > 1000 for r in rows):,}", "Captions over 1,000 characters"),
        (f"{len(rows) - len({r.get('ad_archive_id') for r in rows}):,}", "Duplicate ad IDs"),
        (fmt_date(max(r.get('last_seen_utc') or '' for r in rows)), "Last refreshed"),
    ]
    for value, label in cards:
        parts.append(f'<div class="card"><div class="value">{esc(value)}</div><div class="label">{esc(label)}</div></div>')
    parts.append('</div>')
    parts.append(f'<p class="small">Date range: {esc(fmt_date(date_min))} to {esc(fmt_date(date_max))}. '
                 f'The top 15 pages account for {sum(len(g) for _, g in top):,} of {len(rows):,} ads. '
                 f'The remaining {len(groups) - 15:,} pages have five or fewer ads in this sample.</p>')

    parts.append('<h2>Format split</h2><table><thead><tr><th>Creative format</th><th>Ads</th><th>Share</th><th>Image assets</th><th>Video assets</th></tr></thead><tbody>')
    for label in ["video_assets (derived)", "image_assets (derived)", "multiple_cards (derived)"]:
        count = formats.get(label, 0)
        images, videos = media_by_format[label]
        parts.append(f'<tr><td>{esc(label)}</td><td>{count:,}</td><td>{count / len(rows):.1%}</td><td>{images:,}</td><td>{videos:,}</td></tr>')
    parts.append('</tbody></table>')
    parts.append('<p class="small muted">Format labels are the provider’s value when available; otherwise they are derived from the presence of image, video or card assets. '
                 '“Derived” labels are not provider-confirmed creative taxonomy.</p>')
    parts.append('</section>')

    parts.append('<section class="page"><h1>3. Top advertisers</h1>')
    parts.append('<p>The table ranks pages by the number of ads in this sample. It shows where the sample is concentrated, not how much a business spends or performs.</p>')
    parts.append('<table><thead><tr><th>#</th><th>Advertiser</th><th>Ads</th><th>Video-format</th><th>Image-format</th><th>Last seen</th></tr></thead><tbody>')
    for idx, ((page_id, name), group) in enumerate(top, 1):
        video = sum((r.get("creative_format") or "").startswith("video") for r in group)
        image = sum((r.get("creative_format") or "").startswith("image") for r in group)
        parts.append(f'<tr><td>{idx}</td><td>{esc(name)}</td><td>{len(group):,}</td><td>{video:,}</td><td>{image:,}</td><td>{esc(fmt_date(max(r.get("last_seen_utc") or "" for r in group)))}</td></tr>')
    parts.append('</tbody></table>')
    parts.append('</section>')

    parts.append('<section class="page"><h1>4. How to read the ad register</h1>')
    parts.append('<p>The register is grouped by advertiser. Each advertiser heading includes the page ID, number of ads and a simple format mix. '
                 'Each ad row includes a live Ad Library link, the ad ID, creative format, media counts, observed dates, the full caption and the search source(s) that surfaced it.</p>')
    parts.append('<ul>'
                 '<li><strong>Ad link:</strong> opens the live Facebook Ad Library entry. The link is the stable reference; the ad ID is the deduplication key.</li>'
                 '<li><strong>Format:</strong> “derived” means the label was inferred from image, video or card assets, not confirmed by the provider.</li>'
                 '<li><strong>Media:</strong> counts are assets in the record, not guaranteed unique creatives or impressions.</li>'
                 '<li><strong>Dates:</strong> start and last-seen values are strings supplied by the data source; they are not recalculated.</li>'
                 '<li><strong>Caption:</strong> shown in full. Long captions are not truncated; the database remains the source of truth.</li>'
                 '<li><strong>Source:</strong> one or more keyword queries that returned the ad in this sample.</li>'
                 '</ul>')
    parts.append('</section>')

    parts.append('<section class="page"><h1>5. Ad register by advertiser</h1>')
    parts.append(f'<p>All {len(rows):,} ads are listed below, grouped by advertiser. The ordering follows ad count and then advertiser name. '
                 'This is a research view; it does not rank advertisers by performance.</p>')
    for idx, ((page_id, name), group) in enumerate(groups, 1):
        video = sum((r.get("creative_format") or "").startswith("video") for r in group)
        image = sum((r.get("creative_format") or "").startswith("image") for r in group)
        parts.append('<section class="advertiser">')
        parts.append(f'<h2>{idx}. {esc(name)}</h2>')
        parts.append(f'<p class="meta">Page ID: {esc(page_id or "Not provided")}  ·  Ads: {len(group)}  ·  '
                     f'Video-format: {video}  ·  Image-format: {image}</p>')
        parts.append('<table class="register"><colgroup>'
                     '<col class="c1"><col class="c2"><col class="c3"><col class="c4"><col class="c5"><col class="c6">'
                     '</colgroup><thead><tr><th>#</th><th>Ad</th><th>Format</th><th>Media</th><th>Observed dates</th><th>Caption and source</th></tr></thead><tbody>')
        for offset, row in enumerate(group, 1):
            parts.append('<tr>')
            parts.append(f'<td>{offset}</td>')
            parts.append(f'<td><a href="{esc(row.get("canonical_url") or "")}">Open ad</a><br><span class="id">{esc(row.get("ad_archive_id") or "")}</span></td>')
            parts.append(f'<td>{esc(row.get("creative_format") or "Unknown")}</td>')
            parts.append(f'<td>{len(row.get("images") or [])} images / {len(row.get("videos") or [])} videos</td>')
            parts.append(f'<td>Start: {esc(fmt_date(row.get("start_date")))}<br>Last seen: {esc(fmt_date(row.get("last_seen_utc")))}</td>')
            parts.append('<td><div class="caption">' + esc(row.get("caption") or "No caption text.") + '</div>'
                         f'<div class="source">Source: {esc(source_text(row) or "Unknown query")}</div></td>')
            parts.append('</tr>')
        parts.append('</tbody></table></section>')

    parts.append('<section class="page"><h1>6. Data quality and limits</h1>')
    checks = [
        ("Ads in database", f"{len(rows):,}", "One row per active Facebook ad ID retained."),
        ("Advertisers", f"{len(groups):,}", "Distinct page IDs or page names."),
        ("Missing caption", f"{sum(not (r.get('caption') or '').strip() for r in rows):,}", "No caption text returned."),
        ("Captions over 1,000 characters", f"{sum(len(r.get('caption') or '') > 1000 for r in rows):,}", "Full text retained in this document."),
        ("No image assets", f"{sum(not r.get('images') for r in rows):,}", "Record contains no image asset."),
        ("No video assets", f"{sum(not r.get('videos') for r in rows):,}", "Record contains no video asset."),
        ("Duplicate ad IDs", f"{len(rows) - len({r.get('ad_archive_id') for r in rows}):,}", "Collection should produce zero."),
        ("Last refreshed", fmt_date(max(r.get('last_seen_utc') or '' for r in rows)), "Latest observation in the database."),
    ]
    parts.append('<table><thead><tr><th>Check</th><th>Count</th><th>Meaning</th></tr></thead><tbody>')
    for label, count, meaning in checks:
        parts.append(f'<tr><td>{esc(label)}</td><td>{esc(count)}</td><td>{esc(meaning)}</td></tr>')
    parts.append('</tbody></table>')
    parts.append('<h2>Coverage notes</h2><ul>'
                 '<li>This is a rolling sample from keyword and advertiser searches. It is not a complete census of Facebook ads shown in Cambodia.</li>'
                 '<li>Active status is the last observation recorded by the source. It is not live verification at the time this document was opened.</li>'
                 '<li>Creative URLs can expire. The document records asset counts and live ad links; the database retains the original payloads.</li>'
                 '<li>The sample describes observed advertising only. Spend, impressions, conversion, ROI and causality are not available.</li>'
                 '<li>Images and videos are not embedded. Review the live ad links for current creative and audience context.</li>'
                 '</ul>')
    parts.append('</section>')

    parts.append('<section class="page"><h1>7. Files and reproduction</h1>')
    parts.append(f'<p>Source database: <code>{esc(db_path)}</code>. The document was generated from that database at {generated}. '
                 f'The clean workbook and CSV are in the same folder.</p>')
    parts.append('<ul>'
                 '<li>Collect: <code>python collect_kh.py --max-requests 6</code> (on demand; the Windows task is disabled).</li>'
                 '<li>Organize: <code>uv run --with-requirements requirements.txt python organize_kh.py</code>.</li>'
                 '<li>Document: <code>uv run --with-requirements requirements.txt python make_doc.py</code>.</li>'
                 '<li>PDF: <code>uv run --with-requirements requirements.txt python make_pdf.py</code>.</li>'
                 '<li>The document and PDF are snapshots. Re-run collection and generation when the dataset changes; do not treat them as live status.</li>'
                 '</ul>')
    parts.append('<div class="rule"></div>')
    parts.append(f'<p class="tiny muted">Generated {esc(generated)} from {esc(len(rows))} ads and {len(groups)} advertisers. '
                 f'Coverage is a rolling keyword-search sample, not a complete census.</p>')
    parts.append('</section>')

    parts.append('</body></html>')
    return "\n".join(parts)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--database", type=Path, default=Path("collected/ads.sqlite3"))
    parser.add_argument("--output", type=Path, default=Path("Cambodia_Ad_Research_Document.pdf"))
    args = parser.parse_args()

    rows = load(args.database)
    groups = collections.defaultdict(list)
    for row in rows:
        groups[(row.get("page_id") or "", row.get("page_name") or "Unknown")].append(row)
    ordered_groups = sorted(groups.items(), key=lambda item: (-len(item[1]), item[0][1]))
    top = ordered_groups[:15]
    now = dt.datetime.now(dt.timezone.utc)
    generated = now.strftime("%d %B %Y %H:%M UTC")
    date_min = min((r.get("start_date") or "") for r in rows)
    date_max = max((r.get("start_date") or "") for r in rows)
    formats = collections.Counter(r.get("creative_format") or "Unknown" for r in rows)
    media_by_format = collections.defaultdict(lambda: [0, 0])
    for row in rows:
        media_by_format[row.get("creative_format") or "Unknown"][0] += len(row.get("images") or [])
        media_by_format[row.get("creative_format") or "Unknown"][1] += len(row.get("videos") or [])

    document = build(rows, ordered_groups, now, date_min, date_max, formats, media_by_format, top, generated, args.database)
    args.output = args.output.resolve()
    chrome = pathlib.Path(CHROME)
    if not chrome.exists():
        raise SystemExit(f"Chrome not found at {CHROME}")

    args.output.parent.mkdir(parents=True, exist_ok=True)
    temp_root = pathlib.Path(os.environ.get("TEMP") or r"C:\Users\User\AppData\Local\Temp")
    with tempfile.TemporaryDirectory(prefix="cambodia-pdf-", dir=temp_root) as tmp:
        tmp = pathlib.Path(tmp)
        html_path = tmp / "report.html"
        html_path.write_text(document, encoding="utf-8")
        process = subprocess.run(
            [str(chrome), "--headless=new", "--no-pdf-header-footer", f"--print-to-pdf={args.output}", html_path.as_uri()],
            capture_output=True, text=True, timeout=180,
        )
        if process.returncode != 0 or not args.output.exists() or args.output.stat().st_size == 0:
            detail = (process.stderr or process.stdout)[-2000:]
            raise SystemExit(f"Chrome PDF export failed:\n{detail}")
    print(f"Wrote {len(rows):,} ads across {len(groups):,} advertisers to {args.output}")


if __name__ == "__main__":
    main()

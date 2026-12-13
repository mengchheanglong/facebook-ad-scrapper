"""Build a clean overview workbook and CSV from the collected ad database."""
import argparse, csv, json, sqlite3, datetime as dt
from collections import Counter
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

GREEN = "123831"; LIGHT = "F2F6F4"; ACCENT = "FFF1CD"; GREY = "667085"
FONT = "Segoe UI"
HEADERS = {
    "Ads": ["#", "Ad ID", "Ad link", "Advertiser", "Page ID", "Format", "Images", "Videos",
            "Start date", "Last seen", "Caption (preview)", "Search source(s)"],
    "Full captions": ["Ad ID", "Advertiser", "Full caption", "Images", "Videos"],
    "Advertisers": ["Advertiser", "Page ID", "Ads", "Video ads", "Image ads", "Last seen"],
}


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


def fmt_date(value):
    if not value:
        return "Not provided"
    return value.replace("T", " ").replace("+00:00", " UTC")


def preview(text, limit=600):
    text = " ".join((text or "").split())
    return text if len(text) <= limit else text[:limit].rstrip() + "…"


def sources(row):
    seen, result = set(), []
    for event in row.get("provenance") or []:
        query = event.get("query") or "Unknown query"
        if query not in seen:
            seen.add(query)
            result.append(query)
    return "; ".join(result)


def url_count(items):
    return len(items) if isinstance(items, list) else 0


def workbook(rows, out, generated):
    wb = Workbook()
    wb.remove(wb.active)
    thin = Side(style="thin", color="D0D7D2")
    border = Border(bottom=thin)

    def title(ws, text, subtitle=None, width=8):
        ws.sheet_view.showGridLines = False
        ws["A1"] = text
        ws["A1"].font = Font(name=FONT, size=22, bold=True, color=GREEN)
        if subtitle:
            ws["A2"] = subtitle
            ws["A2"].font = Font(name=FONT, size=11, color=GREY)
        ws.freeze_panes = "A4"

    def header(ws, row, names, widths=None):
        for col, name in enumerate(names, 1):
            cell = ws.cell(row=row, column=col, value=name)
            cell.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor=GREEN)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = border
        ws.row_dimensions[row].height = 30
        if widths:
            for col, width in enumerate(widths, 1):
                ws.column_dimensions[get_column_letter(col)].width = width

    def style_body(ws, first, last, height=30):
        for row in ws.iter_rows(min_row=first, max_row=last, max_col=ws.max_column):
            for cell in row:
                cell.font = Font(name=FONT, size=10)
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = border

    # Dashboard
    ws = wb.create_sheet("Dashboard")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    for col, width in zip("BCDEFG", [34, 18, 18, 18, 18, 42]):
        ws.column_dimensions[col].width = width
    ws["B2"] = "Cambodia Facebook ads"
    ws["B2"].font = Font(name=FONT, size=28, bold=True, color=GREEN)
    ws["B3"] = f"Clean overview generated {generated} · {len(rows):,} active Facebook ads · data last refreshed "
    ws["B3"].font = Font(name=FONT, size=11, color=GREY)
    ws["B5"] = "Snapshot"
    ws["B5"].font = Font(name=FONT, size=13, bold=True, color=GREEN)
    metrics = [
        ("Active Facebook ads", len(rows)),
        ("Advertisers", len({r.get("page_id") or r.get("page_name") for r in rows})),
        ("Date range", f"{fmt_date(min((r.get('start_date') or '') for r in rows))} to {fmt_date(max((r.get('start_date') or '') for r in rows))}"),
        ("Video-asset ads", sum((r.get("creative_format") or "").startswith("video") for r in rows)),
        ("Image-asset ads", sum((r.get("creative_format") or "").startswith("image") for r in rows)),
        ("Multiple-card ads", sum("multiple_cards" in (r.get("creative_format") or "") for r in rows)),
        ("Ads with an image", sum(bool(r.get("images")) for r in rows)),
        ("Ads with a video", sum(bool(r.get("videos")) for r in rows)),
        ("Missing caption", sum(not (r.get("caption") or "").strip() for r in rows)),
        ("Captions over 1,000 characters", sum(len(r.get("caption") or "") > 1000 for r in rows)),
    ]
    row = 6
    for label, value in metrics:
        ws.cell(row=row, column=2, value=label).font = Font(name=FONT, size=11, bold=True)
        ws.cell(row=row, column=3, value=value).font = Font(name=FONT, size=11)
        row += 1
    row += 1
    ws.cell(row=row, column=2, value="Creative format").font = Font(name=FONT, size=13, bold=True, color=GREEN)
    row += 1
    for label, count in Counter(r.get("creative_format") or "Unknown" for r in rows).most_common():
        ws.cell(row=row, column=2, value=label).font = Font(name=FONT, size=11)
        ws.cell(row=row, column=3, value=count).font = Font(name=FONT, size=11)
        row += 1
    row += 1
    ws.cell(row=row, column=2, value="Top advertisers").font = Font(name=FONT, size=13, bold=True, color=GREEN)
    row += 1
    header(ws, row, ["Advertiser", "Ads"], widths=[60, 14])
    row += 1
    for name, count in Counter(r.get("page_name") or "Unknown" for r in rows).most_common(15):
        ws.cell(row=row, column=2, value=name).font = Font(name=FONT, size=11)
        ws.cell(row=row, column=3, value=count).font = Font(name=FONT, size=11)
        row += 1
    row += 1
    ws.cell(row=row, column=2, value="How to use this workbook").font = Font(name=FONT, size=13, bold=True, color=GREEN)
    row += 1
    guidance = [
        "Ads is the review view: a 600-character caption preview and counts for images and videos.",
        "Full captions keeps the complete text; the source database retains all creative metadata.",
        "Advertisers groups ads by page so you can compare one business's activity.",
        "Data quality records coverage and completeness limits before any conclusion is drawn.",
        "Coverage is a rolling sample from keyword searches, not a census of every Cambodian ad.",
    ]
    for line in guidance:
        ws.cell(row=row, column=2, value="•").font = Font(name=FONT, size=11)
        ws.cell(row=row, column=3, value=line).font = Font(name=FONT, size=11)
        ws.cell(row=row, column=3).alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=7)
        row += 1

    # Ads
    ws = wb.create_sheet("Ads")
    title(ws, "Ads to review", "Latest snapshot · active Facebook placements in Cambodia · one row per Ad Library ID",
          width=13)
    header(ws, 4, HEADERS["Ads"], [6, 20, 38, 42, 20, 30, 10, 10, 24, 24, 100, 40])
    for offset, row in enumerate(rows, 1):
        values = [offset, row.get("ad_archive_id"), row.get("canonical_url"), row.get("page_name"),
                 row.get("page_id"), row.get("creative_format") or "Unknown", url_count(row.get("images")),
                 url_count(row.get("videos")), fmt_date(row.get("start_date")), fmt_date(row.get("last_seen_utc")),
                 preview(row.get("caption")), sources(row)]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=4 + offset, column=col, value=value)
            cell.font = Font(name=FONT, size=10)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
        link = ws.cell(row=4 + offset, column=3)
        link.hyperlink = row.get("canonical_url")
        link.font = Font(name=FONT, size=10, color="0563C1", underline="single")
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:L{4 + len(rows)}"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"

    # Full captions
    ws = wb.create_sheet("Full captions")
    title(ws, "Full captions", "Complete text for evidence and copy review", width=8)
    header(ws, 4, HEADERS["Full captions"], [22, 42, 160, 18, 18])
    for offset, row in enumerate(rows, 1):
        values = [row.get("ad_archive_id"), row.get("page_name"), row.get("caption") or "",
                 url_count(row.get("images")), url_count(row.get("videos"))]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=4 + offset, column=col, value=value)
            cell.font = Font(name=FONT, size=10)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:E{4 + len(rows)}"

    # Advertisers
    ws = wb.create_sheet("Advertisers")
    title(ws, "Advertisers", "Grouped by page ID · ads seen in this snapshot", width=8)
    header(ws, 4, HEADERS["Advertisers"], [60, 24, 14, 16, 16, 24])
    groups = {}
    for row in rows:
        key = (row.get("page_id") or "", row.get("page_name") or "Unknown")
        item = groups.setdefault(key, {"ads": 0, "video": 0, "image": 0, "last": row.get("last_seen_utc")})
        item["ads"] += 1
        fmt = row.get("creative_format") or ""
        if fmt.startswith("video"):
            item["video"] += 1
        elif fmt.startswith("image"):
            item["image"] += 1
        item["last"] = max(item["last"] or "", row.get("last_seen_utc") or "")
    for offset, ((page_id, name), item) in enumerate(sorted(groups.items(), key=lambda x: (-x[1]["ads"], x[0][1])), 1):
        values = [name, page_id, item["ads"], item["video"], item["image"], fmt_date(item["last"])]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=4 + offset, column=col, value=value)
            cell.font = Font(name=FONT, size=10)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:F{4 + len(groups)}"

    # Data quality
    ws = wb.create_sheet("Data quality")
    title(ws, "Data quality", "What is known, what is missing, and what this sample can and cannot support", width=8)
    header(ws, 4, ["Check", "Count", "Meaning"], [48, 14, 110])
    checks = [
        ("Ads in database", len(rows), "Unique active Facebook ad IDs retained."),
        ("Missing caption", sum(not (r.get("caption") or "").strip() for r in rows), "No caption text was returned."),
        ("Captions over 1,000 characters", sum(len(r.get("caption") or "") > 1000 for r in rows), "Long text; full text is kept in Full captions."),
        ("No image assets", sum(not r.get("images") for r in rows), "The record contains no image asset; video or other media may still apply."),
        ("No video assets", sum(not r.get("videos") for r in rows), "The record contains no video asset; image or other media may still apply."),
        ("Duplicate ad IDs", len(rows) - len({r.get("ad_archive_id") for r in rows}), "Collection should produce zero."),
        ("Last refreshed", 1, f"Latest observation in the database: {fmt_date(max(r.get('last_seen_utc') or '' for r in rows))}."),
    ]
    for offset, (label, count, meaning) in enumerate(checks, 1):
        for col, value in enumerate([label, count, meaning], 1):
            cell = ws.cell(row=4 + offset, column=col, value=value)
            cell.font = Font(name=FONT, size=11 if col != 2 else 11, bold=(col == 1))
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
    ws.column_dimensions["C"].width = 110
    row = 4 + len(checks) + 2
    ws.cell(row=row, column=1, value="Coverage notes").font = Font(name=FONT, size=14, bold=True, color=GREEN)
    row += 1
    notes = [
        "The data is a rolling sample from keyword and advertiser searches. It is not a complete census of Facebook ads shown in Cambodia.",
        "Active status is the last observation recorded by the data source; it is not live verification at the time this workbook was opened.",
        "Creative URLs can expire. The workbook stores asset counts and metadata; the source database retains the original payloads.",
        "This workbook describes observed advertising, not campaign performance. Spend, impressions, conversion and ROI are not available.",
        "Images and videos are not embedded. Review the live ad links for current creative and audience context.",
    ]
    for note in notes:
        ws.cell(row=row, column=1, value="• " + note).font = Font(name=FONT, size=11)
        ws.cell(row=row, column=1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        ws.row_dimensions[row].height = 34
        row += 1

    wb.properties.creator = "Ad research workspace"
    wb.properties.title = "Cambodia Facebook ads — clean overview"
    wb.active = 0
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_suffix(".xlsx.tmp")
    wb.save(tmp)
    tmp.replace(out)


def organized_csv(rows, path):
    fields = ["ad_archive_id", "canonical_url", "page_id", "page_name", "caption",
             "start_date", "last_seen_utc", "creative_format", "image_urls", "video_urls",
             "image_count", "video_count", "sources"]
    tmp = path.with_suffix(".csv.tmp")
    with tmp.open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=fields)
        writer.writeheader()
        for row in rows:
            writer.writerow({
                "ad_archive_id": row.get("ad_archive_id"),
                "canonical_url": row.get("canonical_url"),
                "page_id": row.get("page_id") or "",
                "page_name": row.get("page_name") or "",
                "caption": row.get("caption") or "",
                "start_date": row.get("start_date") or "",
                "last_seen_utc": row.get("last_seen_utc") or "",
                "creative_format": row.get("creative_format") or "",
                "image_urls": json.dumps(url_values(row.get("images")), ensure_ascii=False),
                "video_urls": json.dumps(url_values(row.get("videos")), ensure_ascii=False),
                "image_count": url_count(row.get("images")),
                "video_count": url_count(row.get("videos")),
                "sources": sources(row),
            })
    tmp.replace(path)


def url_values(items):
    result = []
    for item in items or []:
        if isinstance(item, str):
            result.append(item)
        elif isinstance(item, dict):
            for key in ("original_image_url", "resized_image_url", "image_url", "url",
                        "video_hd_url", "video_sd_url", "video_url"):
                if item.get(key):
                    result.append(str(item[key]))
                    break
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--database", type=Path, default=Path("collected/ads.sqlite3"))
    parser.add_argument("--output-dir", type=Path, default=Path("collected"))
    args = parser.parse_args()
    rows = load(args.database)
    generated = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    workbook(rows, args.output_dir / "Cambodia_Ad_Overview.xlsx", generated)
    organized_csv(rows, args.output_dir / "ads_organized.csv")
    print(f"Wrote {len(rows):,} ads to {args.output_dir}")

"""Build a readable research document from the collected Facebook ad database."""
import argparse
import collections
import datetime as dt
import json
import sqlite3
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

GREEN = "123831"
LIGHT = "F2F6F4"
ACCENT = "FFF1CD"
GREY = "5B6770"
DARK = "1F2937"
LINK = "0563C1"


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def cell_margins(cell, top=70, start=90, bottom=70, end=90):
    tc_pr = cell._tc.get_or_add_tcPr()
    mar = tc_pr.first_child_found_in("w:tcMar")
    if mar is None:
        mar = OxmlElement("w:tcMar")
        tc_pr.append(mar)
    for tag, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = mar.find(qn(f"w:{tag}"))
        if node is None:
            node = OxmlElement(f"w:{tag}")
            mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def fixed_layout(table):
    tbl_pr = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tbl_pr.append(layout)


def widths(table, values):
    table.autofit = False
    fixed_layout(table)
    for row in table.rows:
        for idx, width in enumerate(values, 1):
            row.cells[idx - 1].width = Inches(width)


def run(paragraph, text="", size=9, bold=False, italic=False, color=DARK, font="Segoe UI"):
    item = paragraph.add_run(text)
    item.font.name = font
    item.font.size = Pt(size)
    item.bold = bold
    item.italic = italic
    item.font.color.rgb = RGBColor.from_string(color)
    return item


def para(doc, text="", size=10, bold=False, italic=False, color=DARK, space_after=6, align=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    if align is not None:
        p.alignment = align
    if text:
        run(p, text, size=size, bold=bold, italic=italic, color=color)
    return p


def bullet(doc, text, size=10):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    run(p, text, size=size)
    return p


def hyperlink(paragraph, url, text, size=8, bold=False):
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), LINK)
    r_pr.append(color)
    if bold:
        r_pr.append(OxmlElement("w:b"))
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(u)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    r_pr.append(sz)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink


def table(doc, headers, rows, widths_in, font_size=8, header_size=8):
    tbl = doc.add_table(rows=1, cols=len(headers))
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = tbl.rows[0]
    repeat_header(hdr)
    for i, (name, width) in enumerate(zip(headers, widths_in), 1):
        cell = hdr.cells[i - 1]
        cell.width = Inches(width)
        shade(cell, GREEN)
        cell_margins(cell)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        run(p, name, size=header_size, bold=True, color="FFFFFF")
    for r_idx, values in enumerate(rows):
        row = tbl.add_row()
        for c_idx, value in enumerate(values, 1):
            cell = row.cells[c_idx - 1]
            cell.width = Inches(widths_in[c_idx - 1])
            cell_margins(cell)
            if r_idx % 2 == 1:
                shade(cell, LIGHT)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            if isinstance(value, tuple):
                text, opts = value
                run(p, text, size=opts.get("size", font_size), bold=opts.get("bold", False), italic=opts.get("italic", False))
            else:
                run(p, str(value), size=font_size)
    widths(tbl, widths_in)
    return tbl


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


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--database", type=Path, default=Path("collected/ads.sqlite3"))
    parser.add_argument("--output", type=Path, default=Path("Cambodia_Ad_Research_Document.docx"))
    args = parser.parse_args()

    db = sqlite3.connect(args.database)
    rows = []
    for payload, first, last, provenance in db.execute(
            "SELECT payload,first_seen,last_seen,provenance FROM ads ORDER BY id"):
        row = json.loads(payload)
        row["first_seen_utc"] = first
        row["last_seen_utc"] = last
        row["provenance"] = json.loads(provenance)
        rows.append(row)
    db.close()

    now = dt.datetime.now(dt.timezone.utc)
    generated = now.strftime("%d %B %Y %H:%M UTC")
    date_min = min((r.get("start_date") or "") for r in rows)
    date_max = max((r.get("start_date") or "") for r in rows)
    formats = collections.Counter(r.get("creative_format") or "Unknown" for r in rows)
    media_by_format = collections.defaultdict(lambda: [0, 0])
    for row in rows:
        media_by_format[row.get("creative_format") or "Unknown"][0] += len(row.get("images") or [])
        media_by_format[row.get("creative_format") or "Unknown"][1] += len(row.get("videos") or [])
    groups = collections.defaultdict(list)
    for row in rows:
        groups[(row.get("page_id") or "", row.get("page_name") or "Unknown")].append(row)
    ordered_groups = sorted(groups.items(), key=lambda item: (-len(item[1]), item[0][1]))
    top = ordered_groups[:15]

    doc = Document()
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = Inches(11.69), Inches(8.27)
    section.top_margin = section.bottom_margin = Inches(0.55)
    section.left_margin = section.right_margin = Inches(0.6)
    style = doc.styles["Normal"]
    style.font.name = "Segoe UI"
    style.font.size = Pt(10)
    style.paragraph_format.space_after = Pt(6)

    # Cover
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(110)
    run(p, "CAMBODIA FACEBOOK AD RESEARCH", size=12, bold=True, color=GREY)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(18)
    run(p, "Active ads, organized", size=34, bold=True, color=GREEN)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(p, f"{len(rows):,} ads  ·  {len(groups):,} advertisers  ·  {generated}", size=14, color=GREY)
    box = doc.add_table(rows=1, cols=1)
    box.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = box.rows[0].cells[0]
    cell.width = Inches(7.2)
    shade(cell, GREEN)
    cell_margins(cell, 220, 220, 220, 220)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(p, "Rolling sample from keyword searches\nNot a census of every Facebook ad in Cambodia", size=12, bold=True, color="FFFFFF")
    para(doc, "This document is a research and review aid. It records what was observed, not campaign performance.", size=10, italic=True, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0)
    doc.add_page_break()

    # Contents
    doc.add_heading("Contents", level=1)
    contents = [
        ("1. Scope and coverage", "What this document includes and what it cannot claim."),
        ("2. At a glance", "Totals, format split, media coverage and date range."),
        ("3. Top advertisers", "The pages with the most ads in this sample."),
        ("4. How to read the ad register", "Columns, labels and source handling."),
        ("5. Ad register by advertiser", "All 202 ads, grouped by page and ordered by activity in this sample."),
        ("6. Data quality and limits", "Missing fields, coverage limits and what is not included."),
        ("7. Files and reproduction", "Where the data lives and how to rebuild it."),
    ]
    table(doc, ["Section", "Purpose"], [(a, b) for a, b in contents], [3.4, 7.2], font_size=10)

    # 1 Scope
    doc.add_heading("1. Scope and coverage", level=1)
    para(doc, f"This document covers {len(rows):,} active Facebook ads shown in Cambodia, collected through a permitted Ad Library API sample. It includes {len(groups):,} advertiser pages across multiple formats and industries. The sample was built from a fixed set of Khmer and English searches, with a request cap and pagination limits.")
    para(doc, "The source is an authorized third-party Ad Library API, not Facebook’s own commercial-ad feed. SearchApi requires a keyword, advertiser or location query, so the result is a rolling sample rather than a complete inventory. Coverage depends on the searches used and may change when the sample is refreshed.")
    bullet(doc, "Ads only. No ordinary posts, profiles, comments or private account data were collected.")
    bullet(doc, "Active placements are included as last observed. Last-seen status is not live verification at the time this document was opened.")
    bullet(doc, "Creative URLs can expire. Media URLs are in the database and CSV; this document records asset counts and links to the live ads.")
    bullet(doc, "No spend, impressions, conversions, ROI or performance conclusions are included.")

    # 2 At a glance
    doc.add_heading("2. At a glance", level=1)
    metrics = [
        ("Ads in sample", f"{len(rows):,}"),
        ("Advertisers", f"{len(groups):,}"),
        ("Date range", f"{fmt_date(date_min)} to {fmt_date(date_max)}"),
        ("Video-asset ads", f"{formats.get('video_assets (derived)', 0):,}"),
        ("Image-asset ads", f"{formats.get('image_assets (derived)', 0):,}"),
        ("Multiple-card ads", f"{formats.get('multiple_cards (derived)', 0):,}"),
        ("Image assets", f"{sum(len(r.get('images') or []) for r in rows):,}"),
        ("Video assets", f"{sum(len(r.get('videos') or []) for r in rows):,}"),
        ("Ads with an image", f"{sum(bool(r.get('images')) for r in rows):,}"),
        ("Ads with a video", f"{sum(bool(r.get('videos')) for r in rows):,}"),
        ("Missing captions", f"{sum(not (r.get('caption') or '').strip() for r in rows):,}"),
        ("Captions over 1,000 characters", f"{sum(len(r.get('caption') or '') > 1000 for r in rows):,}"),
        ("Duplicate ad IDs", f"{len(rows) - len({r.get('ad_archive_id') for r in rows}):,}"),
        ("Last refreshed", fmt_date(max(r.get('last_seen_utc') or '' for r in rows))),
    ]
    table(doc, ["Metric", "Value"], metrics, [5.2, 5.4], font_size=10)

    doc.add_heading("Format split", level=2)
    format_rows = []
    for label in ["video_assets (derived)", "image_assets (derived)", "multiple_cards (derived)"]:
        count = formats.get(label, 0)
        images, videos = media_by_format[label]
        format_rows.append((label, str(count), f"{count / len(rows):.1%}", str(images), str(videos)))
    table(doc, ["Creative format", "Ads", "Share", "Image assets", "Video assets"], format_rows, [3.4, 1.4, 1.7, 2.2, 2.2], font_size=10)
    para(doc, "Format labels are the provider’s value when available; otherwise they are derived from the presence of image, video or card assets. “Derived” labels are not provider-confirmed creative taxonomy.", size=9, italic=True, color=GREY)

    # 3 Top advertisers
    doc.add_heading("3. Top advertisers", level=1)
    para(doc, "The table ranks pages by the number of ads in this sample. It shows where the sample is concentrated, not how much a business spends or performs.")
    top_rows = []
    for idx, ((page_id, name), group) in enumerate(top, 1):
        video = sum((r.get("creative_format") or "").startswith("video") for r in group)
        image = sum((r.get("creative_format") or "").startswith("image") for r in group)
        top_rows.append((str(idx), name, str(len(group)), str(video), str(image), fmt_date(max(r.get("last_seen_utc") or "" for r in group))))
    table(doc, ["#", "Advertiser", "Ads", "Video-format", "Image-format", "Last seen"], top_rows, [0.7, 4.6, 1.1, 1.8, 1.8, 3.0], font_size=9)
    para(doc, f"The top 15 pages account for {sum(len(g) for _, g in top):,} of {len(rows):,} ads. The remaining {len(groups) - 15:,} pages have 5 or fewer ads in this sample.", size=9, italic=True, color=GREY)

    # 4 How to read
    doc.add_heading("4. How to read the ad register", level=1)
    para(doc, "The register is grouped by advertiser. Each advertiser heading includes the page ID, number of ads and a simple format mix. Each ad row includes a live Ad Library link, the ad ID, creative format, media counts, observed dates, the full caption and the search source(s) that surfaced it.")
    bullet(doc, "Ad link: opens the live Facebook Ad Library entry. The link is the stable reference; the ad ID is the deduplication key.")
    bullet(doc, "Format: “derived” means the label was inferred from image, video or card assets, not confirmed by the provider.")
    bullet(doc, "Media: counts are assets in the record, not guaranteed unique creatives or impressions.")
    bullet(doc, "Dates: start and last-seen values are strings supplied by the data source; they are not recalculated.")
    bullet(doc, "Caption: shown in full here. Long captions are not truncated; the database remains the source of truth.")
    bullet(doc, "Source: one or more keyword queries that returned the ad in this sample.")

    # 5 Register
    doc.add_heading("5. Ad register by advertiser", level=1)
    para(doc, f"All {len(rows):,} ads are listed below, grouped by advertiser. The ordering follows ad count and then advertiser name. This is a research view; it does not rank advertisers by effectiveness.")
    for idx, ((page_id, name), group) in enumerate(ordered_groups, 1):
        heading = doc.add_heading(level=2)
        run(heading, f"{idx}. {name}", size=16, bold=True, color=GREEN)
        heading.paragraph_format.keep_with_next = True
        video = sum((r.get("creative_format") or "").startswith("video") for r in group)
        image = sum((r.get("creative_format") or "").startswith("image") for r in group)
        para(doc, f"Page ID: {page_id or 'Not provided'}  ·  Ads: {len(group)}  ·  Video-format: {video}  ·  Image-format: {image}", size=9, color=GREY, space_after=4)
        tbl = doc.add_table(rows=1, cols=6)
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        headers = ["#", "Ad", "Format", "Media", "Observed dates", "Caption and source"]
        widths_in = [0.55, 2.05, 1.85, 1.45, 2.25, 4.54]
        hdr = tbl.rows[0]
        repeat_header(hdr)
        for i, (name, width) in enumerate(zip(headers, widths_in), 1):
            cell = hdr.cells[i - 1]
            cell.width = Inches(width)
            shade(cell, GREEN)
            cell_margins(cell)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run(p, name, size=8, bold=True, color="FFFFFF")
        for offset, row in enumerate(group, 1):
            cells = tbl.add_row().cells
            for c_idx, cell in enumerate(cells, 1):
                cell.width = Inches(widths_in[c_idx - 1])
                cell_margins(cell)
                if offset % 2 == 0:
                    shade(cell, LIGHT)
            p = cells[0].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run(p, str(offset), size=8)
            p = cells[1].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            hyperlink(p, row.get("canonical_url") or "", "Open ad", size=8, bold=True)
            p2 = cells[1].add_paragraph()
            p2.paragraph_format.space_after = Pt(0)
            run(p2, str(row.get("ad_archive_id") or ""), size=7.5, color=GREY)
            p = cells[2].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run(p, row.get("creative_format") or "Unknown", size=8)
            p = cells[3].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run(p, f"{len(row.get('images') or [])} images / {len(row.get('videos') or [])} videos", size=8)
            p = cells[4].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run(p, f"Start: {fmt_date(row.get('start_date'))}\nLast seen: {fmt_date(row.get('last_seen_utc'))}", size=7.5)
            p = cells[5].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run(p, row.get("caption") or "No caption text.", size=8)
            p2 = cells[5].add_paragraph()
            p2.paragraph_format.space_after = Pt(0)
            run(p2, f"Source: {source_text(row) or 'Unknown query'}", size=7, italic=True, color=GREY)
        widths(tbl, widths_in)
        doc.add_paragraph().paragraph_format.space_after = Pt(2)

    # 6 Data quality
    doc.add_heading("6. Data quality and limits", level=1)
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
    table(doc, ["Check", "Count", "Meaning"], checks, [4.4, 1.6, 4.6], font_size=9)
    doc.add_heading("Coverage notes", level=2)
    bullet(doc, "This is a rolling sample from keyword and advertiser searches. It is not a complete census of Facebook ads shown in Cambodia.")
    bullet(doc, "Active status is the last observation recorded by the source. It is not live verification at the time this document was opened.")
    bullet(doc, "Creative URLs can expire. The document records asset counts and live ad links; the database retains the original payloads.")
    bullet(doc, "The sample describes observed advertising only. Spend, impressions, conversion, ROI and causality are not available.")
    bullet(doc, "Images and videos are not embedded. Review the live ad links for current creative and audience context.")

    # 7 Files
    doc.add_heading("7. Files and reproduction", level=1)
    para(doc, f"Source database: `{args.database}`. The document was generated from that database at {generated}. The clean workbook and CSV are in the same folder.")
    bullet(doc, "Collect: `python collect_kh.py --max-requests 6` (on demand; the Windows task is disabled).")
    bullet(doc, "Organize: `uv run --with-requirements requirements.txt python organize_kh.py`.")
    bullet(doc, "This document: `uv run --with-requirements requirements.txt python make_doc.py`.")
    bullet(doc, "The document is a snapshot. Re-run collection and generation when the dataset changes; do not treat it as live status.")

    doc.core_properties.title = "Cambodia Facebook Ad Research"
    doc.core_properties.subject = "Organized sample of active Facebook ads in Cambodia"
    doc.core_properties.author = "Ad research workspace"
    args.output.parent.mkdir(parents=True, exist_ok=True)
    tmp = args.output.with_suffix(".docx.tmp")
    doc.save(tmp)
    tmp.replace(args.output)
    print(f"Wrote {len(rows):,} ads across {len(groups):,} advertisers to {args.output}")


if __name__ == "__main__":
    main()

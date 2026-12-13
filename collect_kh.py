import argparse
import csv
import datetime as dt
import io
import json
import os
from pathlib import Path
import re
import sqlite3
import sys
import tempfile
import uuid
from collections import deque
from urllib import error, request

ENDPOINT = "https://www.searchapi.io/api/v1/search"
DEFAULT_QUERIES = ["ភ្នំពេញ", "សៀមរាប", "អាហារ", "Cambodia property",
                   "Cambodia shopping", "Cambodia jobs"]
FIELDS = ["ad_archive_id", "canonical_url", "page_id", "page_name", "caption",
          "start_date", "status_as_last_seen", "placement", "image_urls", "video_urls",
          "image_count", "video_count", "creative_format", "first_seen_utc",
          "last_seen_utc", "provenance"]


class NoRedirect(request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def utcnow():
    return dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds")


def dumps(value):
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"))


def atomic_text(path, writer, encoding="utf-8"):
    fd, name = tempfile.mkstemp(prefix=".tmp-", dir=path.parent)
    try:
        with os.fdopen(fd, "w", encoding=encoding, newline="") as stream:
            writer(stream)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(name, path)
    finally:
        if os.path.exists(name):
            os.unlink(name)


def scalar(value):
    return "" if value is None else (value if isinstance(value, str) else dumps(value))


def safe_cell(value):
    text = scalar(value)
    if len(text.encode("utf-16-le", errors="replace")) > 64_000:
        return "[Full value in ads.sqlite3; exceeds Excel cell limit]"
    stripped = text.lstrip()
    if stripped.startswith(("=", "+", "-", "@")) or text.startswith(("\t", "\r", "\n")):
        return "'" + text
    return text


def url_values(items, keys):
    result = []
    for item in items or []:
        if isinstance(item, str):
            result.append(item)
        elif isinstance(item, dict):
            for key in keys:
                value = item.get(key)
                if value:
                    result.append(str(value))
                    break
    return result


def assets(snapshot, name):
    value = snapshot.get(name)
    result = list(value) if isinstance(value, list) else ([value] if value else [])
    cards = snapshot.get("cards")
    if isinstance(cards, list):
        keys = (("original_image_url", "resized_image_url", "image_url")
                if name == "images" else ("video_hd_url", "video_sd_url", "video_url"))
        for card in cards:
            if isinstance(card, dict):
                found = {k: card[k] for k in keys if card.get(k)}
                if found:
                    result.append(found)
    return result


def normalize(ad):
    archive_id = ad.get("ad_archive_id")
    if isinstance(archive_id, int) and not isinstance(archive_id, bool):
        archive_id = str(archive_id)
    platforms = ad.get("publisher_platform")
    if (ad.get("is_active") is not True or not isinstance(platforms, list)
            or "FACEBOOK" not in platforms or not isinstance(archive_id, str)
            or re.fullmatch(r"[0-9]+", archive_id) is None):
        return None
    snapshot = ad.get("snapshot")
    snapshot = snapshot if isinstance(snapshot, dict) else {}
    body = snapshot.get("body")
    caption = body.get("text", "") if isinstance(body, dict) else ""
    images, videos = assets(snapshot, "images"), assets(snapshot, "videos")
    explicit = ad.get("creative_format") or snapshot.get("creative_format")
    cards = snapshot.get("cards")
    creative = explicit if isinstance(explicit, str) else ""
    if not creative:
        if isinstance(cards, list) and len(cards) > 1:
            creative = "multiple_cards (derived)"
        elif images and videos:
            creative = "image_and_video_assets (derived)"
        elif videos:
            creative = "video_assets (derived)"
        elif images:
            creative = "image_assets (derived)"
    return dict(ad_archive_id=archive_id,
                canonical_url="https://www.facebook.com/ads/library/?id=" + archive_id,
                page_id=ad.get("page_id"), page_name=ad.get("page_name"),
                caption=caption, start_date=ad.get("start_date"),
                status_as_last_seen="active", placement=platforms,
                images=images, videos=videos, creative_format=creative)


def export_csv(db, path):
    def write(stream):
        writer = csv.DictWriter(stream, fieldnames=FIELDS)
        writer.writeheader()
        for payload, first, last, provenance in db.execute(
                "SELECT payload,first_seen,last_seen,provenance FROM ads ORDER BY id"):
            row = json.loads(payload)
            row.update(first_seen_utc=first, last_seen_utc=last,
                       provenance=json.loads(provenance))
            image_urls = url_values(row.get("images"), ("original_image_url", "resized_image_url", "image_url", "url"))
            video_urls = url_values(row.get("videos"), ("video_hd_url", "video_sd_url", "video_url"))
            row.update(image_urls=image_urls, video_urls=video_urls,
                       image_count=len(image_urls), video_count=len(video_urls))
            writer.writerow({k: safe_cell(row.get(k, "")) for k in FIELDS})
    atomic_text(path, write, "utf-8-sig")


def main():
    parser = argparse.ArgumentParser(description="Collect active Cambodia Facebook ads.")
    parser.add_argument("--query", action="append", help="Repeat to replace default sweep.")
    parser.add_argument("--max-requests", type=int, default=6, choices=range(1, 21),
                        metavar="1..20")
    parser.add_argument("--key-stdin", action="store_true")
    parser.add_argument("--output-dir", type=Path,
                        default=Path(__file__).resolve().parent / "collected")
    args = parser.parse_args()
    queries = list(dict.fromkeys(q.strip() for q in (args.query or DEFAULT_QUERIES)))
    if not all(queries):
        parser.error("--query must contain non-whitespace text")
    key = sys.stdin.readline().strip() if args.key_stdin else os.environ.get(
        "SEARCHAPI_API_KEY", "").strip()
    if not key or any(ord(c) < 33 or ord(c) > 126 for c in key):
        print("A valid API key is required.", file=sys.stderr)
        return 2
    counts = dict(requests=0, successful_batches=0, raw_rows=0, kept_rows=0)
    failed, db = False, None
    try:
        out = args.output_dir.resolve()
        out.mkdir(parents=True, exist_ok=True)
        run_id = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ") + "-" + uuid.uuid4().hex
        raw_dir = out / "raw" / run_id
        raw_dir.mkdir(parents=True)
        db = sqlite3.connect(out / "ads.sqlite3")
        db.execute("""CREATE TABLE IF NOT EXISTS ads (
            id TEXT PRIMARY KEY, payload TEXT NOT NULL, first_seen TEXT NOT NULL,
            last_seen TEXT NOT NULL, provenance TEXT NOT NULL)""")
        db.commit()
        queue = deque((q, None) for q in queries)
        seen = {q: set() for q in queries}
        opener = request.build_opener(NoRedirect())
        while queue and counts["requests"] < args.max_requests:
            query, token = queue.popleft()
            params = dict(engine="meta_ad_library", country="KH", platforms="facebook",
                          ad_type="all", active_status="active", media_type="all",
                          q=query, sort_by="most_recent")
            if token is not None:
                params["next_page_token"] = token
            counts["requests"] += 1
            req = request.Request(ENDPOINT, data=dumps(params).encode("utf-8"),
                                  headers={"Authorization": "Bearer " + key,
                                           "Content-Type": "application/json",
                                           "Accept": "application/json"}, method="POST")
            try:
                with opener.open(req, timeout=35) as response:
                    data = json.load(response)
                if not isinstance(data, dict) or data.get("error") or data.get("errors"):
                    raise ValueError()
                ads = data.get("ads")
                if not isinstance(ads, list) or any(not isinstance(a, dict) for a in ads):
                    raise ValueError()
            except error.HTTPError as exc:
                print("Request failed: HTTP " + str(exc.code), file=sys.stderr)
                exc.close()
                failed = True
                continue
            except Exception:
                print("Request failed: transport or response error.", file=sys.stderr)
                failed = True
                continue
            stamp = utcnow()
            raw_path = raw_dir / ("%03d.json" % counts["requests"])
            atomic_text(raw_path, lambda stream: stream.write(dumps(ads)))
            counts["successful_batches"] += 1
            counts["raw_rows"] += len(ads)
            with db:
                for ad in ads:
                    row = normalize(ad)
                    if row is None:
                        continue
                    previous = db.execute("SELECT provenance FROM ads WHERE id=?",
                                          (row["ad_archive_id"],)).fetchone()
                    provenance = json.loads(previous[0]) if previous else []
                    event = dict(source=ENDPOINT, query=query, country="KH",
                                 platform="facebook", observed_utc=stamp, run_id=run_id,
                                 raw_file=raw_path.relative_to(out).as_posix())
                    if event not in provenance:
                        provenance.append(event)
                    db.execute("""INSERT INTO ads VALUES (?,?,?,?,?)
                        ON CONFLICT(id) DO UPDATE SET payload=excluded.payload,
                        last_seen=excluded.last_seen, provenance=excluded.provenance""",
                               (row["ad_archive_id"], dumps(row), stamp, stamp,
                                dumps(provenance)))
                    counts["kept_rows"] += 1
            pagination = data.get("pagination") or {}
            next_token = pagination.get("next_page_token") if isinstance(pagination, dict) else None
            if next_token:
                if not isinstance(next_token, str) or next_token in seen[query]:
                    print("Pagination failed: invalid or repeated token.", file=sys.stderr)
                    failed = True
                else:
                    seen[query].add(next_token)
                    queue.append((query, next_token))
    except (Exception, KeyboardInterrupt):
        print("Run failed: collection or storage error.", file=sys.stderr)
        failed = True
    finally:
        if db is not None:
            try:
                export_csv(db, out / "ads.csv")
                counts["cumulative_rows"] = db.execute("SELECT COUNT(*) FROM ads").fetchone()[0]
            except Exception:
                print("CSV export failed.", file=sys.stderr)
                failed = True
            db.close()
        print(dumps(counts))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())

import csv
import json
import sqlite3
import tempfile
import unittest
from pathlib import Path

import collect_kh
import organize_kh


class TestData(unittest.TestCase):
    def test_safe_cell_blocks_formula_prefixes(self):
        self.assertEqual(collect_kh.safe_cell("=1+1"), "'=1+1")
        self.assertEqual(collect_kh.safe_cell("@SUM(A1)"), "'@SUM(A1)")

    def test_normalize_requires_active_facebook_numeric_id(self):
        base = {
            "ad_archive_id": "123",
            "is_active": True,
            "publisher_platform": ["FACEBOOK"],
        }
        self.assertIsNone(collect_kh.normalize({**base, "is_active": False}))
        self.assertIsNone(collect_kh.normalize({**base, "publisher_platform": ["INSTAGRAM"]}))
        self.assertIsNone(collect_kh.normalize({**base, "ad_archive_id": "12a"}))

        row = collect_kh.normalize({
            **base,
            "snapshot": {
                "body": {"text": "Hello"},
                "images": [{"original_image_url": "https://example.test/a.jpg"}],
            },
        })
        self.assertIsNotNone(row)
        self.assertEqual(row["ad_archive_id"], "123")
        self.assertEqual(row["caption"], "Hello")
        self.assertEqual(len(row["images"]), 1)

    def test_export_csv_is_formula_safe_and_counts_assets(self):
        payload = {
            "ad_archive_id": "123",
            "canonical_url": "https://www.facebook.com/ads/library/?id=123",
            "page_id": "p1",
            "page_name": "Test",
            "caption": "=SUM(A1:A2)",
            "start_date": "2026-01-01T00:00:00Z",
            "status_as_last_seen": "active",
            "placement": ["FACEBOOK"],
            "images": [{"original_image_url": "https://example.test/a.jpg"}],
            "videos": [],
            "creative_format": "image_assets (derived)",
        }
        with tempfile.TemporaryDirectory() as tmp:
            db = sqlite3.connect(Path(tmp) / "ads.sqlite3")
            db.execute(
                "CREATE TABLE ads (id TEXT PRIMARY KEY, payload TEXT NOT NULL, "
                "first_seen TEXT NOT NULL, last_seen TEXT NOT NULL, provenance TEXT NOT NULL)"
            )
            db.execute(
                "INSERT INTO ads VALUES (?,?,?,?,?)",
                (
                    "123",
                    json.dumps(payload),
                    "2026-01-01T00:00:00Z",
                    "2026-01-02T00:00:00Z",
                    "[]",
                ),
            )
            out = Path(tmp) / "ads.csv"
            collect_kh.export_csv(db, out)
            db.close()

            with out.open(encoding="utf-8-sig", newline="") as stream:
                rows = list(csv.DictReader(stream))

        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["caption"], "'=SUM(A1:A2)")
        self.assertEqual(rows[0]["image_count"], "1")
        self.assertIn("https://example.test/a.jpg", rows[0]["image_urls"])

    def test_organized_csv_counts_assets_and_sources(self):
        row = {
            "ad_archive_id": "123",
            "page_id": "p1",
            "page_name": "Test",
            "caption": "Hello",
            "start_date": "2026-01-01T00:00:00Z",
            "images": [{"original_image_url": "https://example.test/a.jpg"}],
            "videos": [],
            "provenance": [{"query": "test"}],
        }
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "ads_organized.csv"
            organize_kh.organized_csv([row], out)
            with out.open(encoding="utf-8-sig", newline="") as stream:
                rows = list(csv.DictReader(stream))

        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["image_count"], "1")
        self.assertEqual(rows[0]["sources"], "test")


if __name__ == "__main__":
    unittest.main()
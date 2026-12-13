import unittest, tempfile, json, csv
from pathlib import Path
from links import extract, Watcher


class TestLinks(unittest.TestCase):
    def test_html(self):
        html = """<script>Library ID: 987654321</script>
          <a href="/ads/library/?country=KH&amp;id=123456789">Details</a>
          <div>Library ID: <span>២៣៤៥៦៧៨៩០</span></div>"""
        self.assertEqual(extract(html, True), {'123456789','234567890'})

    def test_other_links(self):
        for url in ['https://notfacebook.com/ads/library/?id=123456789',
                    'https://www.facebook.com/posts/?id=123456789',
                    'https://www.facebook.com/ads/library/?view_all_page_id=123456789',
                    'https://facebook.com/ads/library/?id=123456789xyz']:
            self.assertFalse(extract(url,False))

    def test_saved_example(self):
        example = json.loads(Path('examples/ads.json').read_bytes())[0]
        self.assertEqual(extract(example['url'],False),{example['id']})

    def test_restart_and_changes(self):
        with tempfile.TemporaryDirectory() as root:
            w = Watcher(Path(root))
            f = w.inbox/'test.txt'
            f.write_text('Library ID: 123456789')
            w.scan(); w.scan()
            f.write_text('Library ID: 123456789\nLibrary ID: 987654321')
            w.scan(); w.scan()
            f.unlink()
            w = Watcher(Path(root))
            w.scan(); w.scan()
            with w.output.open(encoding='utf-8-sig') as stream:
                self.assertEqual(list(csv.reader(stream)),[['ad_url'],
                    ['https://www.facebook.com/ads/library/?id=123456789'],
                    ['https://www.facebook.com/ads/library/?id=987654321']])

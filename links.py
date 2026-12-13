"""Local, link-only Facebook Ad Library collector. No network calls."""
import argparse
import csv
import re
import time
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

PREFIX = 'https://www.facebook.com/ads/library/?id='
LABEL = re.compile(r'(?:\bLibrary\s+ID|លេខសម្គាល់បណ្ណាល័យ)\s*[:៖#]?\s*(\d{6,24})(?!\w)', re.I)
URL = re.compile(r"https?://[^\s<>\"']+", re.I)


class Page(HTMLParser):
    def __init__(self):
        super().__init__()
        self.text, self.links = [], []
        self.skip = False

    def handle_starttag(self, tag, attrs):
        if tag in ('script','style'):
            self.skip = True
        if tag == 'a' and not self.skip:
            self.links.append(dict(attrs).get('href') or '')

    def handle_endtag(self, tag):
        if tag in ('script','style'):
            self.skip = False

    def handle_data(self, data):
        if not self.skip:
            self.text.append(data)


def extract(text, html=False):
    links = []
    if html:
        page = Page()
        page.feed(text)
        page.close()
        links = page.links
        text = ' '.join(page.text)
    ids = {''.join(str(int(d)) for d in n) for n in LABEL.findall(text)}
    for raw in links + URL.findall(text):
        try:
            url = urlsplit(raw.rstrip('.,);'))
            if not (raw.startswith('/ads/library/') or url.hostname in
                    ('facebook.com','www.facebook.com','m.facebook.com')):
                continue
            if url.path.rstrip('/') != '/ads/library':
                continue
            values = parse_qs(url.query).get('id', [])
            if len(values)==1 and re.fullmatch('[0-9]{6,24}', values[0]):
                ids.add(values[0])
        except ValueError:
            continue
    return ids


class Watcher:
    def __init__(self, root):
        self.inbox = root/'inbox'
        self.inbox.mkdir(parents=True, exist_ok=True)
        self.output = root/'ad-links.csv'
        self.seen, self.done = {}, {}
        self.ids = set()
        if self.output.exists():
            with self.output.open(encoding='utf-8-sig', newline='') as f:
                rows = csv.reader(f)
                if next(rows, None) != ['ad_url']:
                    raise ValueError('Unexpected CSV header; back up ad-links.csv before restarting.')
                for row in rows:
                    if len(row)!=1 or not row[0].startswith(PREFIX) or not extract(row[0]):
                        raise ValueError('Unexpected CSV data; refusing to overwrite.')
                    self.ids.update(extract(row[0]))
        else:
            self.publish(self.ids)

    def publish(self, ids):
        tmp = self.output.with_suffix('.csv.tmp')
        with tmp.open('w', encoding='utf-8-sig', newline='') as f:
            writer = csv.writer(f)
            writer.writerow(['ad_url'])
            writer.writerows([PREFIX+n] for n in sorted(ids))
        tmp.replace(self.output)

    def scan(self):
        current = {}
        for file in self.inbox.iterdir():
            suffix = file.suffix.lower()
            if suffix not in ('.txt','.html','.htm') or file.is_symlink() or not file.is_file():
                continue
            try:
                stat = file.stat()
                stamp = current[file] = (stat.st_size, stat.st_mtime_ns)
                if self.seen.get(file)!=stamp or self.done.get(file)==stamp:
                    continue
                raw = file.read_bytes()
                if file.stat().st_mtime_ns != stamp[1] or len(raw)!=stamp[0]:
                    continue
                encoding = 'utf-16' if raw.startswith((b'\xff\xfe',b'\xfe\xff')) else 'utf-8-sig'
                ids = extract(raw.decode(encoding, errors='replace'), suffix!='.txt')
                new = ids - self.ids
                if new:
                    self.publish(self.ids | new)
                    self.ids.update(new)
                self.done[file] = stamp
                print(f'{file.name}: {len(ids)} found, {len(new)} new, {len(self.ids)} total',flush=True)
            except OSError as error:
                print(f'Retrying: {error}. Close Excel if the CSV is locked.',flush=True)
        self.seen = current
        self.done = {p:s for p,s in self.done.items() if p in current}


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--once',action='store_true',help='Check current files once and exit')
    parser.add_argument('--root',type=Path,default=Path(__file__).resolve().parent)
    args = parser.parse_args()
    args.root.mkdir(parents=True,exist_ok=True)
    lock = (args.root/'.watch.lock').open('a+b')
    try:
        if __import__('os').name == 'nt':
            import msvcrt
            msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        parser.exit(1, 'Another watcher may already be running.\n')
    watcher = Watcher(args.root.resolve())
    print(f'Watching: {watcher.inbox}\nOutput: {watcher.output}\nCtrl+C to stop.',flush=True)
    try:
        watcher.scan()
        while True:
            time.sleep(1)
            watcher.scan()
            if args.once:
                break
    except KeyboardInterrupt:
        pass

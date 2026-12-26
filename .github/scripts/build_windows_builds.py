#!/usr/bin/env python3
"""Builds windows-builds.json: the newest build number of every Windows 10 / Windows 11 version, read from
Microsoft's release-health pages. The setup downloads this small file, so a PC is compared with the newest build
without the PC having to read those big pages. If a page cannot be read, the old file is kept as it is."""
import json, re, sys, datetime, urllib.request
from html.parser import HTMLParser

PAGES = [
    'https://learn.microsoft.com/en-us/windows/release-health/windows11-release-information',
    'https://learn.microsoft.com/en-us/windows/release-health/release-information',
]
NAMES = {
    '17763': 'Windows 10 1809 (LTSC 2019)', '19044': 'Windows 10 21H2 (LTSC 2021)', '19045': 'Windows 10 22H2',
    '22621': 'Windows 11 22H2', '22631': 'Windows 11 23H2', '26100': 'Windows 11 24H2',
    '26200': 'Windows 11 25H2', '26300': 'Windows 11 26H2', '28000': 'Windows 11 26H1',
}
# 26H1 (28000) only ships on new hardware: it is listed, but it is never "the newest Windows 11" for an older PC.
NOT_AN_UPGRADE = {'28000'}
OUT = 'windows-builds.json'

class Rows(HTMLParser):
    def __init__(self):
        super().__init__()
        self.rows, self.row, self.cell, self.in_cell = [], None, [], False
    def handle_starttag(self, tag, attrs):
        if tag == 'tr': self.row = []
        elif tag in ('td', 'th') and self.row is not None: self.in_cell, self.cell = True, []
    def handle_endtag(self, tag):
        if tag in ('td', 'th') and self.in_cell:
            self.row.append(' '.join(''.join(self.cell).split())); self.in_cell = False
        elif tag == 'tr' and self.row is not None:
            self.rows.append(self.row); self.row = None
    def handle_data(self, data):
        if self.in_cell: self.cell.append(data)

def fetch(url):
    req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0 (Setup build list)'})
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read().decode('utf-8', 'replace')

def parse(html):
    p = Rows(); p.feed(html)
    found = {}
    for row in p.rows:
        build = next((c for c in row if re.fullmatch(r'\d{5}\.\d{3,6}', c)), None)
        if not build: continue
        major, rev = build.split('.'); rev = int(rev)
        kb = next((c for c in row if re.fullmatch(r'KB\d{6,8}', c)), '')
        date = next((c for c in row if re.fullmatch(r'\d{4}-\d{2}-\d{2}', c)), '')
        if major in NAMES and (major not in found or rev > found[major][0]):
            found[major] = (rev, kb, date)
    return found

def main():
    try: old = json.load(open(OUT, encoding='utf-8'))
    except Exception: old = {'Builds': {}}
    builds = dict(old.get('Builds', {}))
    seen = 0
    for url in PAGES:
        try: found = parse(fetch(url))
        except Exception as e:
            print('Could not read', url, e); continue
        for major, (rev, kb, date) in found.items():
            seen += 1
            have = builds.get(major)
            if have and int(have['Build'].split('.')[1]) > rev: continue          # never go backwards
            builds[major] = {'Name': NAMES[major], 'Build': f'{major}.{rev}', 'Kb': kb or (have or {}).get('Kb', ''), 'Date': date or (have or {}).get('Date', '')}
    if seen == 0:
        print('Nothing could be read; the old list is kept.'); return 0
    def rev_of(m): return int(builds[m]['Build'].split('.')[1])
    w10 = [m for m in builds if m.startswith('190')]
    w11 = [m for m in builds if int(m) >= 22000 and m not in NOT_AN_UPGRADE]
    latest = {}
    if w10: latest['10'] = builds[max(w10, key=int)]['Build']
    if w11: latest['11'] = builds[max(w11, key=int)]['Build']
    new = {'Updated': old.get('Updated', ''), 'Latest': latest, 'Builds': dict(sorted(builds.items()))}
    if {k: v for k, v in new.items() if k != 'Updated'} != {k: v for k, v in old.items() if k != 'Updated'}:
        new['Updated'] = datetime.date.today().isoformat()
        with open(OUT, 'w', encoding='utf-8', newline='\n') as f:
            json.dump(new, f, indent=2); f.write('\n')
        print('Updated', OUT, latest)
    else:
        print('No change.', latest)
    return 0

if __name__ == '__main__':
    sys.exit(main())

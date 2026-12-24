#!/usr/bin/env python3
"""Builds apps-index.tsv: the list of apps winget knows (id, name, website), for the Apps tab of Blue's Setup.

Runs on GitHub (see .github/workflows/apps-index.yml), never on a customer PC. The PCs just download the finished file,
so a search there needs no winget call. Needs nothing but Python 3 (standard library only).

Each line:  Id <TAB> Name <TAB> website      (website '-' = looked up, none usable)
"""
import concurrent.futures as cf
import datetime
import io
import json
import os
import re
import sqlite3
import sys
import tempfile
import urllib.error
import urllib.parse
import urllib.request
import zipfile

SOURCES = ['https://cdn.winget.microsoft.com/cache/source2.msix',
           'https://cdn.winget.microsoft.com/cache/source.msix']
MANIFESTS = 'https://raw.githubusercontent.com/microsoft/winget-pkgs/master/manifests/'
OUT = os.environ.get('OUT_FILE', 'apps-index.tsv')
LIMIT = int(os.environ.get('LOOKUPS_PER_RUN', '3000'))       # new website look-ups per run (the list fills up over a few runs)
BAD_HOSTS = re.compile(r'(^|\.)(github\.com|gitlab\.com|sourceforge\.net|bitbucket\.org|codeberg\.org)$')


def log(*a):
    print(*a, flush=True)


def fetch(url, tries=3, timeout=60):
    """Returns bytes, or None for a 404. Raises for any other problem after a few tries."""
    last = None
    for _ in range(tries):
        try:
            req = urllib.request.Request(url, headers={'User-Agent': 'BlueSetup-apps-index'})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return r.read()
        except urllib.error.HTTPError as e:
            if e.code == 404:
                return None
            last = e
        except Exception as e:                                  # network hiccup: try again
            last = e
    raise last


def version_key(v):
    return [(0, int(p)) if p.isdigit() else (1, p) for p in re.split(r'[.\-+_]', str(v))]


def read_rows(msix_bytes):
    """[(id, name, version)] from the winget source package (a zip that holds Public/index.db)."""
    with zipfile.ZipFile(io.BytesIO(msix_bytes)) as z:
        member = next((n for n in z.namelist() if n.lower().endswith('index.db')), None)
        if not member:
            raise RuntimeError('no index.db inside the package: ' + ', '.join(z.namelist()[:10]))
        tmp = tempfile.NamedTemporaryFile(suffix='.db', delete=False)
        tmp.write(z.read(member))
        tmp.close()
    try:
        con = sqlite3.connect(tmp.name)
        tables = {r[0] for r in con.execute("select name from sqlite_master where type='table'")}
        rows = None
        if {'manifest', 'ids', 'names', 'versions'} <= tables:           # the classic index
            rows = con.execute('select ids.id, names.name, versions.version from manifest '
                               'join ids on ids.rowid = manifest.id '
                               'join names on names.rowid = manifest.name '
                               'join versions on versions.rowid = manifest.version').fetchall()
        elif 'packages' in tables:                                       # the newer index: look for the columns we need
            cols = [r[1] for r in con.execute('pragma table_info(packages)')]
            log('packages columns:', cols)
            ver = next((c for c in ('latest_version', 'version') if c in cols), None)
            if 'id' in cols and 'name' in cols:
                rows = con.execute('select id, name, %s from packages' % (ver if ver else "''")).fetchall()
        if not rows:
            for t in sorted(tables):
                log('table', t, [r[1] for r in con.execute('pragma table_info("%s")' % t)])
            raise RuntimeError('this index layout is not known (the tables are listed above)')
        con.close()
    finally:
        os.unlink(tmp.name)
    best = {}
    for i, n, v in rows:
        if not i or not n:
            continue
        if i not in best or version_key(v) > version_key(best[i][1]):
            best[i] = (n, v)
    return [(i, best[i][0], best[i][1]) for i in sorted(best)]


def load_old(path):
    old = {}
    if os.path.exists(path):
        with open(path, encoding='utf-8') as f:
            for line in f:
                p = line.rstrip('\n').split('\t')
                if len(p) >= 3 and p[2] and not line.startswith('#'):          # an empty website = not looked up yet
                    old[p[0]] = p[2]
    return old


def wanted_first(rows):
    """Ids from your own lists (winget-apps.json, my-apps.json) get their websites looked up first."""
    mine = []
    for name in ('winget-apps.json', 'my-apps.json'):
        if os.path.exists(name):
            try:
                with open(name, encoding='utf-8-sig') as f:
                    text = f.read()
                mine += re.findall(r'"Id"\s*:\s*"([^"]+)"', text)
            except Exception as e:
                log('could not read', name, e)
    rank = {i: n for n, i in enumerate(mine)}
    return sorted(rows, key=lambda r: (rank.get(r[0], 10 ** 9), r[0]))


def host_of(url):
    h = (urllib.parse.urlparse(url).hostname or '').lower()
    return re.sub(r'^www\.', '', h)


def website(app_id, version):
    """The app's website from its manifest in winget-pkgs. Returns a host, '-' (none usable) or None (could not tell: try again later)."""
    path = '%s/%s/%s/%s.locale.en-US.yaml' % (app_id[0].lower(), '/'.join(app_id.split('.')), urllib.parse.quote(str(version)), app_id)
    try:
        data = fetch(MANIFESTS + path, tries=2, timeout=30)
    except Exception:
        return None
    if data is None:
        return '-'
    text = data.decode('utf-8', 'replace')
    for key in ('PackageUrl', 'PublisherUrl'):
        m = re.search(r'^' + key + r':\s*[\'"]?(https?://[^\s\'"]+)', text, re.M)
        if m:
            h = host_of(m.group(1))
            if h and not BAD_HOSTS.search(h):
                return h
    return '-'


def main():
    rows = None
    for url in SOURCES:
        try:
            log('downloading', url)
            data = fetch(url, timeout=180)
            if data is None:
                continue
            rows = read_rows(data)
            log('apps found:', len(rows))
            if len(rows) > 1000:
                break
        except Exception as e:
            log('failed:', url, e)
    if not rows or len(rows) < 1000:
        log('::error::could not read a sensible app list from winget; the old file is kept')
        return 1

    old = load_old(OUT)
    todo = [r for r in wanted_first(rows) if r[0] not in old][:LIMIT]
    log('websites already known: %d, to look up now: %d' % (len(old), len(todo)))
    found = {}
    with cf.ThreadPoolExecutor(max_workers=16) as ex:
        for (i, _n, _v), res in zip(todo, ex.map(lambda r: website(r[0], r[2]), todo)):
            if res is not None:
                found[i] = res
    log('looked up: %d (with a website: %d)' % (len(found), sum(1 for v in found.values() if v != '-')))

    ids = {r[0] for r in rows}
    lines = []
    for i, n, v in rows:
        d = found.get(i, old.get(i, ''))
        lines.append('%s\t%s\t%s' % (i, re.sub(r'[\t\r\n]+', ' ', n).strip(), d))
    header = '# Blue\'s Setup app list - built %s - %d apps. Id, name, website. Made by .github/scripts/build_apps_index.py' % (
        datetime.date.today().isoformat(), len(lines))
    with open(OUT, 'w', encoding='utf-8', newline='\n') as f:
        f.write(header + '\n' + '\n'.join(lines) + '\n')
    log('written', OUT, len(lines), 'apps')
    return 0


if __name__ == '__main__':
    sys.exit(main())

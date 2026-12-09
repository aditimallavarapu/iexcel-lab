#!/usr/bin/env python3
"""
iEXCEL Lab website — content sync.

    Google Sheet  ──►  data/*.json  ──►  data/site-data.js  ──►  index.html

The website never reads the Sheet directly. This script (run by the GitHub Action in
.github/workflows/sync-content.yml, or by hand) downloads the Sheet, checks every row,
writes the JSON files in data/, and bundles them into data/site-data.js, which the page loads.

Usage
  python scripts/sync_content.py --sheet <GOOGLE_SHEET_ID>   # Sheet -> JSON -> bundle
  python scripts/sync_content.py --xlsx content.xlsx          # same, from a downloaded .xlsx
  python scripts/sync_content.py                              # JSON -> bundle only (after hand-editing data/*.json)
  python scripts/sync_content.py --export-xlsx out.xlsx       # JSON -> a fresh Sheet template (.xlsx)

Rules
  * Rows with problems are skipped and reported as warnings; the rest of the content still updates.
  * Structural problems (a tab or required column missing, a tab that suddenly became empty)
    stop the sync with an error, so a broken Sheet can never wipe the live site.
  * Text cells support a little Markdown: **bold**, *italic*, [link text](https://...).
  * Cells that hold lists take one item per line. Links are written "Label | https://...".
  * Long text with several paragraphs: leave a blank line between paragraphs.

Needs Python 3.9+ and, for Sheet/.xlsx work, `pip install openpyxl`.
"""
import argparse, io, json, os, re, sys, urllib.request
from datetime import datetime, timezone

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data')

WARNINGS, ERRORS = [], []
def warn(tab, row, msg): WARNINGS.append(f'[{tab}{" row " + str(row) if row else ""}] {msg}')
def fail(msg): ERRORS.append(msg)

MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
NEWS_CATS = {'event': 'EVT', 'publication': 'PUB', 'award': 'AWD', 'people': 'PPL', 'teaching': 'TCH'}
NEWS_CATS_REV = {v: k.capitalize() for k, v in NEWS_CATS.items()}
PUB_TYPES = ['journal', 'conference', 'book', 'poster']
URL_RE = re.compile(r'^(https?://|mailto:)\S+$', re.I)

# ───────────────────────── Sheet layout (tab → columns) ─────────────────────────
# Column headers are matched case-insensitively; extra columns are ignored; order doesn't matter.
TABS = {
    'People': ['Name', 'Status', 'Group', 'Role', 'Year', 'With lab since', 'Photo', 'Bio', 'Skills',
               'Research interests', 'Projects', 'What I work on', 'Education', 'Links', 'Alumni note', 'Show'],
    'Projects': ['ID', 'Name', 'Short name', 'Category', 'Status', 'Status note', 'Description', 'Image',
                 'Image alt text', 'Image caption', 'Collaborators', 'Grants', 'Links', 'In the news',
                 'Publication IDs', 'Publications note', 'Looking for', 'Show'],
    'Project People': ['Project ID', 'Name', 'Role', 'Type'],
    'Project Sections': ['Project ID', 'Section', 'Item'],
    'News': ['Date', 'Category', 'Text', 'Show'],
    'Publications': ['ID', 'Type', 'Year', 'Short title', 'Citation', 'Link', 'Link label', 'Status note', 'Show'],
    'Awards': ['Title', 'Detail', 'Link'],
    'Talks': ['Type', 'Title', 'Details', 'Link'],
    'Press': ['Outlet', 'URL'],
    'Reports': ['Title', 'URL'],
    'Courses': ['Code', 'Name', 'Term', 'Year', 'Description'],
    'Settings': ['Key', 'Value'],
}
REQUIRED = {'People': ['Name', 'Status', 'Group'], 'Projects': ['ID', 'Name', 'Category'],
            'Project People': ['Project ID', 'Name'], 'Project Sections': ['Project ID', 'Section', 'Item'],
            'News': ['Date', 'Category', 'Text'], 'Publications': ['ID', 'Type', 'Year', 'Citation'],
            'Awards': ['Title'], 'Talks': ['Title'], 'Press': ['Outlet', 'URL'], 'Reports': ['Title', 'URL'],
            'Courses': ['Code', 'Name'], 'Settings': ['Key']}

# ───────────────────────── small helpers ─────────────────────────
def s(v):
    if v is None: return ''
    if isinstance(v, float) and v.is_integer(): v = int(v)
    if isinstance(v, datetime): return v.strftime('%b %Y')
    return str(v).replace('\r\n', '\n').replace('\r', '\n').strip()

def lines(v): return [x.strip() for x in s(v).split('\n') if x.strip()]

def paragraphs(v): return [re.sub(r'\s*\n\s*', ' ', p).strip() for p in re.split(r'\n\s*\n', s(v)) if p.strip()]

def shown(v): return s(v).lower() not in ('no', 'n', 'false', 'hide', 'hidden', '0')

def link_list(v, tab, row, field):
    out = []
    for ln in lines(v):
        if '|' in ln:
            label, url = [x.strip() for x in ln.split('|', 1)]
        else:
            label, url = ln, ln
        if not URL_RE.match(url):
            warn(tab, row, f'{field}: "{ln}" is not "Label | https://..." — skipped'); continue
        out.append({'label': label or url, 'url': url})
    return out

def url_or_blank(v, tab, row, field):
    u = s(v)
    if u and not URL_RE.match(u):
        warn(tab, row, f'{field}: "{u}" is not a web link (must start with https://) — left blank'); return ''
    return u

def asset_path(v, tab, row, field):
    p = s(v)
    if not p: return ''
    if re.match(r'^https?://', p):
        warn(tab, row, f'{field}: use a file in the repo (e.g. "Team - Name.webp"), not a web link — left blank'); return ''
    if not p.startswith('Assets/'): p = 'Assets/' + p
    if not os.path.exists(os.path.join(ROOT, p)):
        warn(tab, row, f'{field}: "{p}" is not in the repository yet — upload it to the Assets folder (left blank for now)'); return ''
    return p

def slug_ok(v): return bool(re.match(r'^[a-z0-9][a-z0-9-]*$', v))

# ───────────────────────── reading the Sheet ─────────────────────────
def load_workbook_bytes(sheet_id):
    url = f'https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx'
    req = urllib.request.Request(url, headers={'User-Agent': 'iexcel-content-sync'})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            data = r.read()
    except Exception as e:
        fail(f'Could not download the Google Sheet ({e}). Check SHEET_ID and that the Sheet is shared as '
             f'"Anyone with the link — Viewer".'); return None
    if not data.startswith(b'PK'):
        fail('Google returned a web page instead of a spreadsheet — the Sheet is probably not shared as '
             '"Anyone with the link — Viewer".'); return None
    return data

def read_tabs(xlsx_bytes):
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(xlsx_bytes), data_only=True, read_only=True)
    names = {n.lower().strip(): n for n in wb.sheetnames}
    tabs = {}
    for tab, cols in TABS.items():
        real = names.get(tab.lower())
        if not real:
            fail(f'Tab "{tab}" is missing from the Sheet.'); continue
        rows = list(wb[real].iter_rows(values_only=True))
        if not rows: tabs[tab] = []; continue
        header = [s(h).lower() for h in rows[0]]
        idx = {}
        for c in cols:
            if c.lower() in header: idx[c] = header.index(c.lower())
        missing = [c for c in REQUIRED[tab] if c not in idx]
        if missing:
            fail(f'Tab "{tab}" is missing required column(s): {", ".join(missing)}.'); continue
        out = []
        for n, r in enumerate(rows[1:], start=2):
            rec = {c: (r[i] if i < len(r) else None) for c, i in idx.items()}
            if not any(s(v) for v in rec.values()): continue          # blank row
            rec['_row'] = n
            out.append(rec)
        tabs[tab] = out
    return tabs

# ───────────────────────── Sheet rows → JSON ─────────────────────────
def build_people(rows):
    out, seen = [], set()
    for r in rows:
        row = r['_row']; name = s(r.get('Name'))
        if not shown(r.get('Show')): continue
        if not name: warn('People', row, 'no name — skipped'); continue
        if name in seen: warn('People', row, f'"{name}" appears twice — kept the first'); continue
        status = s(r.get('Status')).lower(); group = s(r.get('Group')).lower()
        if status not in ('current', 'alumni'): warn('People', row, f'{name}: Status must be "current" or "alumni" — skipped'); continue
        if group not in ('grad', 'undergrad'): warn('People', row, f'{name}: Group must be "grad" or "undergrad" — skipped'); continue
        seen.add(name)
        out.append({
            'name': name, 'status': status, 'group': group,
            'role': s(r.get('Role')), 'year': s(r.get('Year')), 'since': s(r.get('With lab since')),
            'photo': asset_path(r.get('Photo'), 'People', row, f'{name} / Photo'),
            'bio': ' '.join(paragraphs(r.get('Bio'))), 'skills': lines(r.get('Skills')),
            'interests': s(r.get('Research interests')), 'projects': s(r.get('Projects')),
            'projectDescription': paragraphs(r.get('What I work on')),
            'education': s(r.get('Education')),
            'links': link_list(r.get('Links'), 'People', row, f'{name} / Links'),
            'alumniNote': s(r.get('Alumni note')),
        })
    return out

def build_publications(rows):
    out, seen = [], set()
    for r in rows:
        row = r['_row']; pid = s(r.get('ID'))
        if not shown(r.get('Show')): continue
        if not pid.startswith('pub-') or not slug_ok(pid):
            warn('Publications', row, f'ID "{pid}" must look like "pub-something" (lowercase, dashes) — skipped'); continue
        if pid in seen: warn('Publications', row, f'ID "{pid}" used twice — kept the first'); continue
        typ = s(r.get('Type')).lower()
        if typ not in PUB_TYPES: warn('Publications', row, f'{pid}: Type must be one of {", ".join(PUB_TYPES)} — skipped'); continue
        year = s(r.get('Year'))
        if not re.match(r'^(19|20)\d\d$', year): warn('Publications', row, f'{pid}: Year "{year}" is not a year — skipped'); continue
        seen.add(pid)
        link = url_or_blank(r.get('Link'), 'Publications', row, f'{pid} / Link')
        out.append({'id': pid, 'type': typ, 'year': year, 'title': s(r.get('Short title')),
                    'citation': s(r.get('Citation')), 'link': link,
                    'linkLabel': s(r.get('Link label')) or ('DOI' if 'doi.org' in link else 'Link') if link else '',
                    'note': s(r.get('Status note'))})
    return out

def build_projects(rows, people_rows, section_rows, pub_ids):
    out, seen = [], set()
    for r in rows:
        row = r['_row']; pid = s(r.get('ID'))
        if not shown(r.get('Show')): continue
        if not slug_ok(pid): warn('Projects', row, f'ID "{pid}" must be lowercase letters, numbers and dashes — skipped'); continue
        if pid in seen: warn('Projects', row, f'ID "{pid}" used twice — kept the first'); continue
        cat = s(r.get('Category')).lower()
        if cat not in ('lab', 'legacy', 'other'): warn('Projects', row, f'{pid}: Category must be lab, legacy or other — skipped'); continue
        status = s(r.get('Status')).lower() or 'active'
        if status not in ('active', 'retired', 'stub'): warn('Projects', row, f'{pid}: Status "{status}" unknown — using "active"'); status = 'active'
        pubs = []
        for p in lines(r.get('Publication IDs')):
            if p in pub_ids: pubs.append(p)
            else: warn('Projects', row, f'{pid}: publication "{p}" is not in the Publications tab — skipped')
        grants = []
        for ln in lines(r.get('Grants')):
            t, _, ppl = ln.partition('|'); grants.append({'title': t.strip(), 'people': ppl.strip()})
        seen.add(pid)
        out.append({
            'id': pid, 'category': cat, 'status': status, 'statusNote': s(r.get('Status note')),
            'name': s(r.get('Name')), 'shortName': s(r.get('Short name')) or s(r.get('Name')),
            'description': paragraphs(r.get('Description')),
            'image': asset_path(r.get('Image'), 'Projects', row, f'{pid} / Image'),
            'imageAlt': s(r.get('Image alt text')), 'imageCaption': s(r.get('Image caption')),
            'collaborators': lines(r.get('Collaborators')), 'grants': grants,
            'links': link_list(r.get('Links'), 'Projects', row, f'{pid} / Links'),
            'press': link_list(r.get('In the news'), 'Projects', row, f'{pid} / In the news'),
            'publications': pubs, 'publicationsNote': s(r.get('Publications note')),
            'lookingFor': lines(r.get('Looking for')),
            'team': [], 'alumni': [], 'sections': [],
        })
        if status != 'stub' and not out[-1]['description']:
            warn('Projects', row, f'{pid}: no description yet — shows "Description coming soon"')
    by_id = {p['id']: p for p in out}
    for r in people_rows:
        pid = s(r.get('Project ID')); p = by_id.get(pid)
        if not p: warn('Project People', r['_row'], f'project "{pid}" not found — skipped'); continue
        typ = (s(r.get('Type')) or 'team').lower()
        if typ not in ('team', 'alumni'): warn('Project People', r['_row'], f'Type must be "team" or "alumni" — using team'); typ = 'team'
        p['team' if typ == 'team' else 'alumni'].append({'name': s(r.get('Name')), 'role': s(r.get('Role'))})
    for r in section_rows:
        pid = s(r.get('Project ID')); p = by_id.get(pid)
        if not p: warn('Project Sections', r['_row'], f'project "{pid}" not found — skipped'); continue
        title = s(r.get('Section')); item = s(r.get('Item'))
        sec = next((x for x in p['sections'] if x['title'] == title), None)
        if not sec: sec = {'title': title, 'items': []}; p['sections'].append(sec)
        sec['items'].append(item)
    return out

def build_news(rows):
    out = []
    for r in rows:
        row = r['_row']
        if not shown(r.get('Show')): continue
        date = s(r.get('Date'))
        m = re.match(r'^([A-Za-z]{3})[a-z]*\.?\s+(\d{4})$', date)
        if not m or m.group(1).capitalize() not in MONTHS:
            warn('News', row, f'Date "{date}" should look like "Sep 2026" — skipped'); continue
        cat = NEWS_CATS.get(s(r.get('Category')).lower())
        if not cat: warn('News', row, f'Category must be one of {", ".join(k.capitalize() for k in NEWS_CATS)} — skipped'); continue
        out.append({'date': f'{m.group(1).capitalize()} {m.group(2)}', 'category': cat, 'text': s(r.get('Text'))})
    return out

def simple(rows, tab, mapping, url_fields=()):
    out = []
    for r in rows:
        rec = {}
        for key, col in mapping.items():
            rec[key] = url_or_blank(r.get(col), tab, r['_row'], col) if col in url_fields else s(r.get(col))
        out.append(rec)
    return out

def build_all(tabs, previous):
    if ERRORS: return None
    pubs = build_publications(tabs['Publications'])
    data = {
        'people': build_people(tabs['People']),
        'publications': pubs,
        'projects': build_projects(tabs['Projects'], tabs['Project People'], tabs['Project Sections'], {p['id'] for p in pubs}),
        'news': build_news(tabs['News']),
        'awards': simple(tabs['Awards'], 'Awards', {'title': 'Title', 'detail': 'Detail', 'link': 'Link'}, ('Link',)),
        'talks': [dict(t, type='Poster' if t['type'].lower().startswith('post') else 'Talk')
                  for t in simple(tabs['Talks'], 'Talks', {'type': 'Type', 'title': 'Title', 'details': 'Details', 'link': 'Link'}, ('Link',))],
        'press': [x for x in simple(tabs['Press'], 'Press', {'outlet': 'Outlet', 'url': 'URL'}, ('URL',)) if x['url']],
        'reports': [x for x in simple(tabs['Reports'], 'Reports', {'title': 'Title', 'url': 'URL'}, ('URL',)) if x['url']],
        'courses': simple(tabs['Courses'], 'Courses', {'code': 'Code', 'name': 'Name', 'term': 'Term', 'year': 'Year', 'description': 'Description'}),
        'settings': {s(r.get('Key')): s(r.get('Value')) for r in tabs['Settings'] if s(r.get('Key'))},
    }
    # Cross-checks between tabs (warnings only).
    names = {p['name'] for p in data['people']}
    for p in data['projects']:
        for t in p['team'] + p['alumni']:
            if t['name'] not in names: warn('Project People', None, f'{p["id"]}: "{t["name"]}" is not on the People tab (shown, but not clickable)')
    # Safety net: a tab that suddenly lost (almost) everything is treated as a mistake.
    for key in ('people', 'projects', 'news', 'publications'):
        before, now = len(previous.get(key) or []), len(data[key])
        if before >= 5 and now < before * 0.5:
            fail(f'"{key}" would drop from {before} to {now} entries — that looks like an accident, so nothing was '
                 f'published. If it is intentional, run the workflow with "allow big removals" ticked.')
    return data

# ───────────────────────── JSON ⇄ files ─────────────────────────
FILES = ['people', 'projects', 'news', 'publications', 'awards', 'talks', 'press', 'reports', 'courses', 'settings']

def read_json():
    d = {}
    for k in FILES:
        p = os.path.join(DATA, k + '.json')
        if os.path.exists(p):
            with open(p, encoding='utf-8') as f: d[k] = json.load(f)
    return d

def write_json(data):
    os.makedirs(DATA, exist_ok=True)
    for k in FILES:
        with open(os.path.join(DATA, k + '.json'), 'w', encoding='utf-8') as f:
            json.dump(data[k], f, ensure_ascii=False, indent=2); f.write('\n')

def write_bundle(data):
    body = json.dumps({k: data.get(k) for k in FILES}, ensure_ascii=False, separators=(',', ':'))
    body = body.replace('</', '<\\/')          # never let content close the <script> tag
    with open(os.path.join(DATA, 'site-data.js'), 'w', encoding='utf-8') as f:
        f.write('// AUTO-GENERATED by scripts/sync_content.py — do not edit by hand.\n'
                '// Edit the Google Sheet (or data/*.json) instead.\n')
        f.write('window.SITE_DATA = ' + body + ';\n')

# ───────────────────────── JSON → Sheet template (.xlsx) ─────────────────────────
def export_xlsx(data, path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook(); ws = wb.active; ws.title = 'How to edit'
    guide = [
        ['iEXCEL Lab website content'],
        [''],
        ['Edit any tab, and the website updates automatically (every 6 hours, or right away from GitHub → Actions → "Sync content and deploy" → Run workflow).'],
        ['Problems are reported in that workflow run: rows with mistakes are skipped, everything else still updates.'],
        [''],
        ['Text formatting', '**bold**   *italic*   [link text](https://example.com)'],
        ['Lists', 'One item per line inside the cell (on a computer: Ctrl+Enter / Cmd+Enter for a new line).'],
        ['Links', 'One per line, written  Label | https://...'],
        ['Paragraphs', 'Leave an empty line between paragraphs.'],
        ['Hide a row', 'Type "no" in the Show column (or delete the row).'],
        ['Order', 'Rows appear on the site in the order they are listed here (News is sorted by date automatically).'],
        ['Photos / images', 'Upload the image file to the Assets folder on GitHub (Add file → Upload files), then type its file name here, e.g. "Team - Jane Doe.webp". Square photos, about 480×480, work best.'],
        ['People with no Bio and no Photo', 'Appear as names only (not clickable) in the Team section.'],
        ['IDs', 'Project IDs and publication IDs are short lowercase names with dashes (e.g. "who-eats-whom", "pub-plos2026"). Other tabs refer to them, so avoid changing them once used.'],
        ['News categories', 'Event, Publication, Award, People, Teaching'],
        ['Publication types', 'journal, conference, book, poster'],
    ]
    for r in guide: ws.append(r)
    ws['A1'].font = Font(size=16, bold=True); ws.column_dimensions['A'].width = 34; ws.column_dimensions['B'].width = 110
    for row in ws.iter_rows(min_row=6):
        row[0].font = Font(bold=True)
        for c in row: c.alignment = Alignment(wrap_text=True, vertical='top')

    def links_txt(ls): return '\n'.join(f'{l["label"]} | {l["url"]}' for l in ls)
    def paras_txt(p): return '\n\n'.join(p) if isinstance(p, list) else (p or '')
    rows = {
        'People': [[p['name'], p['status'], p['group'], p['role'], p['year'], p['since'], p['photo'].replace('Assets/', '', 1),
                    p['bio'], '\n'.join(p['skills']), p['interests'], p['projects'], paras_txt(p['projectDescription']),
                    p['education'], links_txt(p['links']), p['alumniNote'], 'yes'] for p in data['people']],
        'Projects': [[p['id'], p['name'], p['shortName'], p['category'], p['status'], p['statusNote'], paras_txt(p['description']),
                      p['image'].replace('Assets/', '', 1), p['imageAlt'], p['imageCaption'], '\n'.join(p['collaborators']),
                      '\n'.join(f'{g["title"]} | {g["people"]}' for g in p['grants']), links_txt(p['links']), links_txt(p['press']),
                      '\n'.join(p['publications']), p['publicationsNote'], '\n'.join(p['lookingFor']), 'yes'] for p in data['projects']],
        'Project People': [[p['id'], t['name'], t['role'], kind] for p in data['projects'] for kind in ('team', 'alumni') for t in p[kind]],
        'Project Sections': [[p['id'], sec['title'], it] for p in data['projects'] for sec in p['sections'] for it in sec['items']],
        'News': [[n['date'], NEWS_CATS_REV[n['category']], n['text'], 'yes'] for n in data['news']],
        'Publications': [[p['id'], p['type'], p['year'], p['title'], p['citation'], p['link'], p['linkLabel'], p['note'], 'yes'] for p in data['publications']],
        'Awards': [[a['title'], a['detail'], a['link']] for a in data['awards']],
        'Talks': [[t['type'], t['title'], t['details'], t['link']] for t in data['talks']],
        'Press': [[p['outlet'], p['url']] for p in data['press']],
        'Reports': [[r['title'], r['url']] for r in data['reports']],
        'Courses': [[c['code'], c['name'], c['term'], c['year'], c['description']] for c in data['courses']],
        'Settings': [[k, v] for k, v in data['settings'].items()],
    }
    widths = {'Bio': 60, 'What I work on': 70, 'Description': 80, 'Citation': 80, 'Text': 80, 'Item': 90, 'Value': 80,
              'Links': 45, 'In the news': 45, 'Skills': 40, 'Looking for': 60, 'Grants': 60, 'Collaborators': 40,
              'Research interests': 40, 'Projects': 40, 'Education': 40, 'Details': 50, 'URL': 50, 'Link': 40, 'Name': 28, 'Title': 50}
    head_fill = PatternFill('solid', fgColor='1A1A1A')
    choices = {('People', 'Status'): 'current,alumni', ('People', 'Group'): 'grad,undergrad',
               ('Projects', 'Category'): 'lab,legacy,other', ('Projects', 'Status'): 'active,retired,stub',
               ('Project People', 'Type'): 'team,alumni', ('News', 'Category'): 'Event,Publication,Award,People,Teaching',
               ('Publications', 'Type'): ','.join(PUB_TYPES), ('Talks', 'Type'): 'Talk,Poster'}
    for tab, cols in TABS.items():
        w = wb.create_sheet(tab); w.append(cols)
        for r in rows[tab]: w.append(r)
        for i, c in enumerate(cols, start=1):
            cell = w.cell(row=1, column=i); cell.font = Font(bold=True, color='FFFFFF'); cell.fill = head_fill
            w.column_dimensions[cell.column_letter].width = widths.get(c, 16)
            if (tab, c) in choices:
                dv = DataValidation(type='list', formula1=f'"{choices[(tab, c)]}"', allow_blank=True); w.add_data_validation(dv)
                dv.add(f'{cell.column_letter}2:{cell.column_letter}1000')
            if c == 'Show':
                dv = DataValidation(type='list', formula1='"yes,no"', allow_blank=True); w.add_data_validation(dv)
                dv.add(f'{cell.column_letter}2:{cell.column_letter}1000')
        for row in w.iter_rows(min_row=2):
            for c in row: c.alignment = Alignment(wrap_text=True, vertical='top')
        w.freeze_panes = 'B2'
    wb.save(path)

# ───────────────────────── main ─────────────────────────
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--sheet', help='Google Sheet ID (the long code in the Sheet URL)')
    ap.add_argument('--xlsx', help='read content from a local .xlsx instead of Google')
    ap.add_argument('--export-xlsx', help='write the current data/*.json as a Sheet template (.xlsx)')
    ap.add_argument('--allow-big-removals', action='store_true', help='skip the "half the content vanished" safety check')
    ap.add_argument('--summary', help='append a Markdown report here (e.g. $GITHUB_STEP_SUMMARY)')
    a = ap.parse_args()

    previous = read_json()
    if a.export_xlsx:
        export_xlsx(previous, a.export_xlsx); print(f'Wrote {a.export_xlsx}'); return 0

    data = previous
    if a.sheet or a.xlsx:
        raw = load_workbook_bytes(a.sheet) if a.sheet else open(a.xlsx, 'rb').read()
        tabs = read_tabs(raw) if raw else None
        if tabs is not None:
            data = build_all(tabs, {} if a.allow_big_removals else previous)
    if not ERRORS:
        missing = [k for k in FILES if k not in data]
        if missing: fail(f'data/ is missing {", ".join(m + ".json" for m in missing)}')
    if not ERRORS:
        if a.sheet or a.xlsx: write_json(data)
        write_bundle(data)

    report = [f'## Content sync — {datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")}']
    if ERRORS:
        report += ['', '**❌ Not published — fix these and run again:**', ''] + [f'- {e}' for e in ERRORS]
    else:
        counts = ', '.join(f'{len(data[k])} {k}' for k in FILES if isinstance(data[k], list))
        report += ['', f'✅ Content built: {counts}.']
    if WARNINGS:
        report += ['', f'**⚠️ {len(WARNINGS)} row(s) need attention (skipped or adjusted):**', ''] + [f'- {w}' for w in WARNINGS]
    text = '\n'.join(report)
    print(text)
    if a.summary:
        with open(a.summary, 'a', encoding='utf-8') as f: f.write(text + '\n')
    return 1 if ERRORS else 0

if __name__ == '__main__':
    sys.exit(main())

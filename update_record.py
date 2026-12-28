#!/usr/bin/env python3
"""Update 'Aelix Outreach Record.xlsx' in place from the outreach ledgers.

Manual edits are kept: existing rows are only changed in Status / Latest update
(and in blank Date sent / Message sent cells). Extra columns you add stay.

usage: update_record.py BOOK.xlsx --leads export1 [export2 ...]
         [--industry map.json] [--meetings m.json] [--upcoming u.json]
         [--decks d.json] [--today YYYY-MM-DD] [--list-new] [--out OUT.xlsx]
leads exports: files saved by db_list (one JSON document per line).
map.json: {"<lead id>": "EU|FS|HC|LG|LS|MF|RE|TC|RT|OT"}
m.json:   list of objects keyed by the 'Meeting notes' headers (Date as YYYY-MM-DD,
          Transcript as a URL). Matched on Date+Contact; existing rows are not changed.
u.json:   list keyed by the 'Upcoming calls' headers. Replaces the row for that Contact.
d.json:   list keyed by the 'Decks' headers. Matched on 'Shared with'; only given keys change.
"""
import argparse, copy, datetime as dt, json, re, sys
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

NAMES = {'EU':'Energy & Utilities','FS':'Banking, FinTech & Insurance','HC':'Healthcare & Life Sciences','LG':'Legal & LegalTech','LS':'Logistics & Supply Chain','MF':'Manufacturing','RE':'Construction & Real Estate','TC':'Tech, Consulting & Partners','RT':'Retail, Consumer & Hospitality','OT':'Other industries'}
PROD = {'Energy & Utilities products':'EU','FinTech products':'FS','Aelix Guardian':'FS','Healthcare products':'HC','LegalTech products':'LG','Logistics products':'LS','Manufacturing products':'MF','Real Estate & Construction products':'RE'}
SRC = {'lead-finder':'Lead finder','prospect':'Prospect research','bde':'BDE partner','bde-ayush':'BDE partner (Ayush)','legacy':'Old account'}
KIND = {'buyer':'Potential buyer','prospect':'Potential buyer','hiring':'Hiring for this work','partner':'Potential partner','bde':'Potential partner','topic':'Shared topic / engaged with posts','engaged':'Shared topic / engaged with posts'}
BOLD_STATUS = ('Replied', 'Meeting booked')
FONT = Font(name='Arial'); LINK = Font(name='Arial', color='0563C1', underline='single')
HI = PatternFill('solid', fgColor='E6EFFA'); NOFILL = PatternFill(fill_type=None)
LINE = Border(bottom=Side(style='thin', color='E2E8F0'))
BAD = re.compile('[\000-\010\013\014\016-\037]')

def slug(u): return (u or '').split('?')[0].rstrip('/').split('/in/')[-1].lower()
def day(s):
    if not s: return None
    if 'T' in s: return (dt.datetime.fromisoformat(s.replace('Z','+00:00')).replace(tzinfo=None)+dt.timedelta(minutes=330)).date()
    return dt.date.fromisoformat(s[:10])
def asdate(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, str) and re.match(r'\d{4}-\d\d-\d\d', v): return dt.date.fromisoformat(v[:10])
    return v

def load_leads(paths):
    dec = json.JSONDecoder(); out = {}
    for p in paths:
        n = 0
        for line in open(p, encoding='utf-8'):
            i = line.find('{')
            if i < 0: continue
            try: o, _ = dec.raw_decode(line[i:])
            except ValueError: continue
            if isinstance(o.get('data'), dict) and o.get('id'):
                out.setdefault(o['id'], o['data']); n += 1
        if not n: sys.exit(f'No lead documents read from {p}; nothing changed.')
    return out

def is_reached(x): return bool(x.get('sentOn')) or x.get('status') in ('Sent','Connected','Replied','Meeting booked')
def latest(x):
    return ' '.join(v for v in [x.get('progress'), None if x.get('progress') else x.get('replySummary'), x.get('replyNote'), x.get('meeting')] if v) or None

def heads(ws): return [c.value for c in ws[1]]
def put(cell, value, head, links=(), wrap=False):
    if isinstance(value, str): value = BAD.sub('', value)
    cell.value = value; cell.font = copy.copy(FONT); cell.border = LINE
    cell.alignment = Alignment(vertical='top', wrap_text=wrap)
    cell.hyperlink = None
    if isinstance(value, str): cell.data_type = 's'
    if isinstance(value, dt.date): cell.number_format = 'dd mmm yyyy'
    if head in links and value:
        cell.hyperlink = value; cell.value = 'Open'; cell.font = copy.copy(LINK)

def read_rows(ws):
    h = heads(ws); rows = []
    for r in ws.iter_rows(min_row=2):
        d = {k: (c.hyperlink.target if c.hyperlink and c.hyperlink.target else c.value) for k, c in zip(h, r) if k}
        if any(v not in (None, '') for v in d.values()): rows.append(d)
    return rows

def write_rows(ws, rows, links=(), wrap=()):
    h = heads(ws)
    for r in ws.iter_rows(min_row=2):
        for c in r: c.value = None; c.hyperlink = None; c.style = 'Normal'
    if ws.max_row > 1: ws.delete_rows(2, ws.max_row - 1)
    for i, d in enumerate(rows, 2):
        for j, k in enumerate(h, 1):
            put(ws.cell(i, j), d.get(k), k, links, k in wrap)
    ws.auto_filter.ref = ws.dimensions

def add_row(ws, d, links=(), wrap=()):
    i = ws.max_row + 1
    for j, k in enumerate(heads(ws), 1): put(ws.cell(i, j), d.get(k), k, links, k in wrap)
    ws.auto_filter.ref = ws.dimensions
    return i

def main():
    a = argparse.ArgumentParser(); a.add_argument('book'); a.add_argument('--leads', nargs='+', required=True)
    for f in ('industry','meetings','upcoming','decks','today','out'): a.add_argument('--'+f)
    a.add_argument('--list-new', action='store_true')
    g = a.parse_args()
    today = dt.date.fromisoformat(g.today) if g.today else (dt.datetime.now(dt.timezone.utc)+dt.timedelta(minutes=330)).date()
    js = lambda p: json.load(open(p)) if p else []
    leads = load_leads(g.leads)
    wb = load_workbook(g.book)
    tabs = [wb[n] for n in NAMES.values()]
    by_url, by_name = {}, {}
    for ws in tabs:
        h = heads(ws)
        for i in range(2, ws.max_row+1):
            row = {k: ws.cell(i, j) for j, k in enumerate(h, 1) if k}
            p = row['Profile']
            if p.hyperlink: by_url[slug(p.hyperlink.target)] = (ws, row)
            if row['Name'].value: by_name[(row['Name'].value, row['Company'].value)] = (ws, row)
    def find(x):
        s = slug(x.get('profileUrl'))
        return (by_url.get(s) if s else None) or by_name.get((x.get('name'), x.get('company')))

    new = [(i, x) for i, x in leads.items() if is_reached(x) and not find(x)]
    industry = js(g.industry) or {}
    def product_code(x): return next((k for p, k in PROD.items() if str(x.get('source')).startswith(p)), None)
    if g.list_new:
        print(json.dumps([{'id':i,'name':x.get('name'),'title':x.get('title'),'company':x.get('company'),'need':(x.get('need') or '')[:160]} for i, x in new if not product_code(x)], indent=1))
        return
    log = []
    for i, x in leads.items():
        hit = find(x)
        if not (is_reached(x) and hit): continue
        ws, row = hit
        for col, val in (('Status', x.get('status')), ('Latest update', latest(x))):
            if val and row[col].value != val:
                if col == 'Status': log.append(f'Status: {x.get("name")}: {row[col].value} -> {val}')
                else: log.append(f'Update: {x.get("name")}: {val[:200]}')
                put(row[col], val, col, wrap=col == 'Latest update')
                if col == 'Status' and val in BOLD_STATUS:
                    for c in row.values(): c.fill = copy.copy(HI)
        if not row['Date sent'].value and x.get('sentOn'): put(row['Date sent'], day(x['sentOn']), 'Date sent')
        if not row['Message sent'].value and (x.get('sentNote') or x.get('note')): put(row['Message sent'], x.get('sentNote') or x.get('note'), 'Message sent')
    for i, x in new:
        code = industry.get(i) or product_code(x) or 'OT'
        ws = wb[NAMES[code]]
        n = add_row(ws, {'No.':ws.max_row,'Name':x.get('name'),'Title':x.get('title'),'Company':x.get('company'),'Country':x.get('country'),
            'Why we reached out':x.get('need') or x.get('priorityReason'),'What we offered':x.get('service'),'Reached as':KIND.get(x.get('leadType'), x.get('leadType')),
            'Why this priority':x.get('priorityReason'),'Sent by':x.get('sentBy') or 'Chinmay','Date sent':day(x.get('sentOn')),'Status':x.get('status'),
            'Latest update':latest(x),'Message sent':x.get('sentNote') or x.get('note'),'Found through':SRC.get(x.get('source'), x.get('source')),
            'Profile':x.get('profileUrl'),'Post':x.get('postUrl')}, links=('Profile','Post'), wrap=('Why we reached out','Latest update'))
        if x.get('status') in BOLD_STATUS:
            for c in ws[n]: c.fill = copy.copy(HI)
        log.append(f'New: {x.get("name")} ({x.get("company")}) -> {NAMES[code]}')

    q = wb['Not yet sent']; old = read_rows(q)
    keep = {slug(r.get('Profile')): r for r in old if r.get('Profile')}
    queue = []
    for x in sorted((x for x in leads.values() if not is_reached(x)), key=lambda x:(str(x.get('status')), -(x.get('priority') or 0))):
        d = dict(keep.get(slug(x.get('profileUrl')), {}))
        for k, v in (('Name',x.get('name')),('Title',x.get('title')),('Company',x.get('company')),('Country',x.get('country')),
                     ('Why they are on the list',x.get('need') or x.get('priorityReason')),('Status',x.get('status')),('Priority',x.get('priority')),
                     ('Why on hold',x.get('holdReason')),('Found through',SRC.get(x.get('source'), x.get('source'))),('Profile',x.get('profileUrl'))):
            d[k] = v
        d.setdefault('Account', 'Chinmay'); queue.append(d)
    write_rows(q, queue, links=('Profile',), wrap=('Why they are on the list',))
    if len(queue) != len(old): log.append(f'Not yet sent: {len(old)} -> {len(queue)}')

    mn = wb['Meeting notes']; rows = read_rows(mn)
    have = {(str(asdate(r.get('Date'))), r.get('Contact')) for r in rows}
    added = [m for m in js(g.meetings) if (m.get('Date'), m.get('Contact')) not in have]
    for m in added:
        m['Date'] = asdate(m['Date']); rows.append(m); log.append(f'Meeting notes added: {m.get("Contact")} on {m["Date"]}')
    if added:
        rows.sort(key=lambda r:(str(asdate(r.get('Date'))), str(r.get('Time (IST)'))), reverse=True)
        for r in rows: r['Date'] = asdate(r.get('Date'))
        write_rows(mn, rows, links=('Transcript',), wrap=('Contact','Company','About them','What was discussed','Next steps (owner)','Date to watch','In outreach ledger','Noted from'))

    u = wb['Upcoming calls']; rows = read_rows(u)
    for r in rows: r['Date'] = asdate(r.get('Date'))
    for n in js(g.upcoming):
        n['Date'] = asdate(n.get('Date'))
        rows = [r for r in rows if r.get('Contact') != n.get('Contact')] + [n]
        log.append(f'Upcoming: {n.get("Contact")} {n.get("Date") or ""} {n.get("Time (IST)") or ""}'.strip())
    rows = [r for r in rows if not r.get('Date') or r['Date'] >= today - dt.timedelta(days=7)]
    rows.sort(key=lambda r:(r.get('Date') is None, str(r.get('Date')), str(r.get('Time (IST)'))))
    write_rows(u, rows, wrap=('Contact','Company','What','Note','Source'))
    for i, r in enumerate(rows, 2):
        if r.get('Date') == today or r.get('Date') == today + dt.timedelta(days=1):
            for c in u[i]: c.fill = copy.copy(HI)

    dk = wb['Decks']; h = heads(dk)
    for n in js(g.decks):
        for i in range(2, dk.max_row+1):
            if dk.cell(i, 1).value == n.get('Shared with'):
                for k, v in n.items():
                    if k in h and k != 'Shared with': put(dk.cell(i, h.index(k)+1), v, k, ('Deck',), k in ('How we know','Next step'))
                log.append(f'Deck: {n.get("Shared with")} updated'); break
        else:
            add_row(dk, n, links=('Deck',), wrap=('How we know','Next step')); log.append(f'Deck added: {n.get("Shared with")}')

    s = wb['Summary']
    for r in s.iter_rows():
        for c in r:
            if isinstance(c.value, str) and c.value.startswith('='):
                c.value = re.sub(r'(\$[A-Z]+\$2:\$[A-Z]+\$)\d+', r'\g<1>5000', c.value)
    s['A2'] = f'Copied from the outreach ledgers on {today:%d %b %Y}. It updates when the daily task or you refresh it.'
    wb.save(g.out or g.book)
    print('\n'.join(log) if log else 'No changes.')

if __name__ == '__main__': main()

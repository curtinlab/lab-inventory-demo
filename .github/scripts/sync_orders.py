#!/usr/bin/env python3
"""
Keep one GitHub issue per row of the Orders sheet, so the person who orders gets emailed.

  Needed     -> issue open, label "needed", assigned to the orderer and @mentioned in the body,
                so GitHub emails them the full order details and reply instructions
  Ordered    -> same issue relabelled "ordered", with a comment
  Received   -> issue commented and closed
  Cancelled  -> issue commented and closed

This script only reads the spreadsheet. (Email replies are handled by handle_reply.py.)
Issues are matched to orders by the "[O-###]" at the start of the issue title.

Environment: GITHUB_TOKEN, GITHUB_REPOSITORY (owner/name), ORDER_ASSIGNEE (GitHub username),
             SITE_URL (optional), DATA_FILE (default Demo_Lab_Inventory.xlsx)
"""
import json, os, re, sys, urllib.error, urllib.request
import openpyxl

DATA_FILE = os.environ.get('DATA_FILE', 'Demo_Lab_Inventory.xlsx')
LABELS = {'order': '1f4e79', 'needed': 'f59e0b', 'ordered': '2563eb'}
TITLE_ID = re.compile(r'^\[(O-\d+)\]')


# ── GitHub API (tiny wrapper; swapped for a fake in tests) ────────────────────
class GitHub:
    def __init__(self, token, repo):
        self.token, self.repo = token, repo

    def call(self, method, path, data=None):
        url = path if path.startswith('http') else f'https://api.github.com/repos/{self.repo}{path}'
        req = urllib.request.Request(url, method=method,
                                     data=json.dumps(data).encode() if data is not None else None)
        req.add_header('Authorization', f'Bearer {self.token}')
        req.add_header('Accept', 'application/vnd.github+json')
        req.add_header('X-GitHub-Api-Version', '2022-11-28')
        with urllib.request.urlopen(req) as r:
            body = r.read()
            return json.loads(body) if body else None

    def ensure_label(self, name, color):
        try:
            self.call('POST', '/labels', {'name': name, 'color': color})
        except urllib.error.HTTPError as e:
            if e.code != 422:          # 422 = label already exists
                raise

    def order_issues(self):
        issues, page = [], 1
        while True:
            batch = self.call('GET', f'/issues?state=all&labels=order&per_page=100&page={page}')
            issues += [i for i in batch if 'pull_request' not in i]
            if len(batch) < 100:
                return issues
            page += 1

    def create(self, title, body, labels, assignee):
        data = {'title': title, 'body': body, 'labels': labels}
        if assignee:
            data['assignees'] = [assignee]
        return self.call('POST', '/issues', data)

    def update(self, number, **fields):
        return self.call('PATCH', f'/issues/{number}', fields)

    def comment(self, number, text):
        return self.call('POST', f'/issues/{number}/comments', {'body': text})


# ── Read the spreadsheet ──────────────────────────────────────────────────────
def _clean(v):
    if v is None:
        return ''
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return str(v).strip()


def read_sheet(path, name):
    wb = openpyxl.load_workbook(path, data_only=True)
    if name not in wb.sheetnames:
        return []
    rows = list(wb[name].iter_rows(values_only=True))
    if not rows:
        return []
    head = [str(h).strip() if h else '' for h in rows[0]]
    return [{h: _clean(v) for h, v in zip(head, r) if h} for r in rows[1:]]


def read_orders(path):
    return [o for o in read_sheet(path, 'Orders') if re.fullmatch(r'O-\d+', o.get('Order ID', ''))]


def read_inventory(path):
    return {r['ID']: r for r in read_sheet(path, 'Inventory') if r.get('ID')}


# ── Issue text ────────────────────────────────────────────────────────────────
def title_for(o):
    state = {'Needed': 'needed', 'Ordered': 'on order', 'Received': 'received', 'Cancelled': 'cancelled'}
    return f"[{o['Order ID']}] {o.get('Item name') or o.get('Item ID')}: {state.get(o['Status'], o['Status'].lower())}"


def body_for(o, item, site_url, assignee):
    item = item or {}
    stock = ''
    if item.get('Amount'):
        stock = f"{item['Amount']} {item.get('Units', '')}".strip()
        if item.get('Reorder at'):
            stock += f" (reorder at {item['Reorder at']})"
    rows = [
        ('Item', f"{o.get('Item name', '')} ({o['Item ID']})" if o.get('Item ID')
                 else f"{o.get('Item name', '')} (**new item**, not in the inventory yet)"),
        ('Vendor', o.get('Vendor') or item.get('Vendor') or 'not recorded'),
        ('Catalog #', o.get('Catalog #') or item.get('Catalog #') or 'not recorded'),
        ('Qty to order', o.get('Qty') or 'not specified: your call'),
        ('In stock now', stock),
        ('Shelf', item.get('Location')),
        ('Requested by', ' on '.join(x for x in [o.get('Requested by'), o.get('Date requested')] if x)),
        ('Notes', o.get('Notes')),
        ('Product page', o.get('Link') or item.get('Product URL')),
    ]
    table = '\n'.join(f'| {k} | {v} |' for k, v in rows if v)
    who = f'@{assignee}, ' if assignee else ''
    lines = [
        f"{who}please order **{o.get('Item name', '')}**.", '',
        '| | |', '|---|---|', table, '',
        '### Reply to this email to update the order',
        'Put one of these words at the start of your reply:',
        '- **`ordered`**: marks it as ordered. Anything after the word is saved as a note, '
        'e.g. `ordered PO 4471, arriving Friday`.',
        '- **`cancel`**: cancels the request.', '',
        'When it arrives, scan it in with Claude so the stock count goes up and this issue closes.',
    ]
    if site_url:
        lines += ['', f'Inventory site: {site_url}']
    return '\n'.join(lines)


# ── Sync ──────────────────────────────────────────────────────────────────────
def sync(gh, orders, assignee, site_url='', inventory=None):
    inventory = inventory or {}
    for name, color in LABELS.items():
        gh.ensure_label(name, color)
    by_id = {}
    for i in gh.order_issues():
        m = TITLE_ID.match(i['title'])
        if m:
            by_id.setdefault(m.group(1), i)
    log = []

    for o in orders:
        oid, status = o['Order ID'], o.get('Status', '')
        issue = by_id.get(oid)
        labels = {l['name'] for l in issue['labels']} if issue else set()
        body = body_for(o, inventory.get(o.get('Item ID')), site_url, assignee)

        if status in ('Needed', 'Ordered'):
            want = ['order', 'needed' if status == 'Needed' else 'ordered']
            if not issue:
                new = gh.create(title_for(o), body, want, assignee)
                log.append(f'{oid}: opened issue #{new["number"]} ({status})')
                if status == 'Ordered':
                    gh.comment(new['number'], ordered_comment(o))
                continue
            changed = False
            if issue['state'] == 'closed':
                gh.update(issue['number'], state='open')
                gh.comment(issue['number'], f'Reopened: the Orders sheet says **{status}** again.')
                changed = True
            if set(want) != labels or issue['title'] != title_for(o):
                gh.update(issue['number'], labels=want, title=title_for(o))
                if status == 'Ordered' and 'ordered' not in labels:
                    gh.comment(issue['number'], ordered_comment(o))
                changed = True
            if (issue.get('body') or '') != body:          # editing the body sends no email
                gh.update(issue['number'], body=body)
                changed = True
            if changed:
                log.append(f'{oid}: updated issue #{issue["number"]} ({status})')

        elif status in ('Received', 'Cancelled'):
            if issue and issue['state'] == 'open':
                date = o.get('Date received') if status == 'Received' else ''
                gh.comment(issue['number'], f"{status}{' on ' + date if date else ''}. Closing.")
                gh.update(issue['number'], state='closed', title=title_for(o), labels=['order'],
                          state_reason='completed' if status == 'Received' else 'not_planned')
                log.append(f'{oid}: closed issue #{issue["number"]} ({status})')
        else:
            log.append(f'{oid}: unknown status "{status}", skipped')
    return log


def ordered_comment(o):
    text = f"Marked as ordered on {o.get('Date ordered') or 'an unknown date'}."
    if o.get('Notes'):
        text += f"\n\nNotes: {o['Notes']}"
    return text


def settings():
    repo = os.environ['GITHUB_REPOSITORY']
    owner, name = repo.split('/')
    assignee = os.environ.get('ORDER_ASSIGNEE') or owner
    site = os.environ.get('SITE_URL') or f'https://{owner.lower()}.github.io/{name}/'
    return repo, assignee, site


def run_sync(gh=None):
    repo, assignee, site = settings()
    gh = gh or GitHub(os.environ['GITHUB_TOKEN'], repo)
    return sync(gh, read_orders(DATA_FILE), assignee, site, read_inventory(DATA_FILE))


def main():
    log = run_sync()
    print('\n'.join(log) if log else 'Orders and issues already match.')


if __name__ == '__main__':
    sys.exit(main())

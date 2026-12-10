#!/usr/bin/env python3
"""
Turn a request issue from the inventory site into a tracked order.

Two kinds of request:

  Reorder   "Reorder: C-001 Tween 80 ..." issue (the item's Request reorder button). The body may
            carry "Qty: 2" and "Notes: ..." lines. Adds an Orders row for that item.
  New item  issue from the "Request a new chemical / supply" forms (.github/ISSUE_TEMPLATE/),
            labelled new-item. Adds an Orders row with no Item ID, because the item isn't in the
            inventory yet; Notes start "New chemical." or "New supply.", and Link holds the product page.

  lab member, valid request, no open order -> add an Orders row (Needed), push the spreadsheet,
                                              make this issue the order's issue ([O-###] title,
                                              labels) with a body that @mentions the orderer,
                                              so they get one email with the full details
  already ordered / already in inventory   -> comment with a link and close
  not a lab member                         -> comment and close (the repo is public)
  missing item ID / unknown item           -> comment and leave open for a person to sort out

Environment: GITHUB_TOKEN, GITHUB_REPOSITORY, ISSUE_NUMBER, ISSUE_TITLE, ISSUE_BODY, ISSUE_LABELS,
             ISSUE_AUTHOR, AUTHOR_ASSOCIATION, ORDER_ASSIGNEE, SITE_URL (optional), DATA_FILE
"""
import datetime, os, re, subprocess, sys
from zoneinfo import ZoneInfo
import openpyxl

sys.path.insert(0, os.path.dirname(__file__))
import sync_orders as so

LAB_TZ = ZoneInfo('America/Los_Angeles')
MEMBERS = ('OWNER', 'MEMBER', 'COLLABORATOR')
ITEM_ID = re.compile(r'\b([CS]-\d{3,})\b')
OPEN = ('Needed', 'Ordered')


class Done(Exception):
    """Raised when the request was answered (commented/closed) and nothing should be saved."""


# ── Reading the request ───────────────────────────────────────────────────────
def parse(title, body):
    """Reorder request. Return (item_id or None, qty or None, notes)."""
    m = ITEM_ID.search(title or '')
    qty, notes = None, ''
    for line in (body or '').splitlines():
        k, _, v = line.partition(':')
        k, v = k.strip().strip('*_ ').lower(), v.strip().strip('*_` ').strip()
        if k == 'qty':
            qty = to_qty(v)
        elif k == 'notes' and v:
            notes = re.sub(r'[*_`]', '', v)[:300]
    return (m.group(1) if m else None), qty, notes


def to_qty(v):
    n = re.search(r'\d+', v or '')
    return int(n.group()) if n and int(n.group()) > 0 else None


# Form headings (the "label:" lines in the templates) -> field keys
FORM_FIELDS = [('chemical name', 'name'), ('item name', 'name'), ('link to the product', 'link'),
               ('vendor', 'vendor'), ('catalog', 'catalog'), ('cas', 'cas'), ('size of each unit', 'size'),
               ('pack size', 'size'), ('how many', 'qty'), ("what it's for", 'notes')]


def parse_form(body):
    """New-item request. GitHub writes a form as '### Label' headings, each followed by the answer."""
    fields, key, lines = {}, None, []

    def flush():
        if key:
            text = '\n'.join(lines).strip()
            fields[key] = '' if text == '_No response_' else text

    for line in (body or '').splitlines():
        if line.startswith('### '):
            flush()
            label = line[4:].strip().lower().replace('’', "'")
            key = next((k for prefix, k in FORM_FIELDS if label.startswith(prefix)), None)
            lines = []
        elif key:
            lines.append(line)
    flush()
    return fields


def norm(s):
    return re.sub(r'[\s\-_.]', '', str(s or '')).lower()


# ── Writing the Orders sheet ──────────────────────────────────────────────────
def add_row(path, values):
    """Append a row to the Orders sheet with the next O-### ID. Returns the order as read_orders would."""
    wb = openpyxl.load_workbook(path)                 # not data_only: keep dropdowns and formatting
    ws = wb['Orders']
    col = {h: i + 1 for i, h in enumerate(c.value for c in ws[1]) if h}
    last, top = 1, 0
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=col['Order ID']).value
        if v:
            last = r
            m = re.fullmatch(r'O-(\d+)', str(v).strip())
            if m:
                top = max(top, int(m.group(1)))
    values = {'Order ID': f'O-{top + 1:03d}', **values}
    for k, v in values.items():
        if k in col:
            ws.cell(row=last + 1, column=col[k], value=v if v != '' else None)
    wb.save(path)
    return {k: so._clean(v) for k, v in values.items()}


def reorder_row(item, qty, notes, who, today):
    return {'Item ID': item['ID'], 'Item name': item.get('Item name'), 'Vendor': item.get('Vendor'),
            'Catalog #': item.get('Catalog #'), 'Qty': qty, 'Status': 'Needed', 'Requested by': who,
            'Date requested': today, 'Notes': notes}


def new_item_row(kind, f, who, today):
    notes = [f'New {kind}.']
    if f.get('cas'):
        notes.append(f"CAS {f['cas']}.")
    if f.get('size'):
        notes.append(f"Size: {f['size']}.")
    if f.get('notes'):
        notes.append(' '.join(f['notes'].split()))
    return {'Item ID': None, 'Item name': f['name'][:200], 'Vendor': f.get('vendor'), 'Catalog #': f.get('catalog'),
            'Qty': to_qty(f.get('qty')), 'Status': 'Needed', 'Requested by': who, 'Date requested': today,
            'Notes': re.sub(r'[*_`]', '', ' '.join(notes))[:500], 'Link': f['link']}


# ── Checks against the latest spreadsheet ─────────────────────────────────────
def check_reorder(gh, n, item_id):
    item = so.read_inventory(so.DATA_FILE).get(item_id)
    if not item:
        gh.comment(n, f'There is no item `{item_id}` in the inventory, so nothing was added.')
        raise Done
    existing = next((o for o in so.read_orders(so.DATA_FILE)
                     if o.get('Item ID') == item_id and o.get('Status') in OPEN), None)
    if existing:
        close_as_duplicate(gh, n, item.get('Item name'), existing)
    return item


def check_new_item(gh, n, f, site):
    cat = norm(f.get('catalog'))
    if cat:
        match = next((i for i in so.read_inventory(so.DATA_FILE).values() if norm(i.get('Catalog #')) == cat), None)
        if match:
            gh.comment(n, f"Catalog # {f['catalog']} is already in the inventory as **{match['Item name']}** "
                          f"({match['ID']}): {site}?item={match['ID']}\n\n"
                          "To order more, open it on the site and use its **Request reorder** button. Closing this one.")
            gh.update(n, state='closed', state_reason='not_planned')
            raise Done
    for o in so.read_orders(so.DATA_FILE):
        if o.get('Status') in OPEN and not o.get('Item ID') and (
                (cat and norm(o.get('Catalog #')) == cat) or norm(o.get('Item name')) == norm(f['name'])):
            close_as_duplicate(gh, n, o.get('Item name'), o)


def close_as_duplicate(gh, n, name, existing):
    link = next((f' (#{i["number"]})' for i in gh.order_issues()
                 if i['title'].startswith(f"[{existing['Order ID']}]")), '')
    gh.comment(n, f"**{name}** already has an open order: {existing['Order ID']}{link}, "
                  f"marked {existing['Status']}. Closing this one.")
    gh.update(n, state='closed', state_reason='not_planned')
    raise Done


# ── Main ──────────────────────────────────────────────────────────────────────
def git(*args):
    return subprocess.run(['git', *args], check=True, capture_output=True, text=True).stdout.strip()


def main():
    n = int(os.environ['ISSUE_NUMBER'])
    who = os.environ.get('ISSUE_AUTHOR', 'someone')
    title, body = os.environ.get('ISSUE_TITLE', ''), os.environ.get('ISSUE_BODY', '')
    labels = [l.strip() for l in os.environ.get('ISSUE_LABELS', '').split(',') if l.strip()]
    repo, assignee, site = so.settings()
    gh = so.GitHub(os.environ['GITHUB_TOKEN'], repo)

    if os.environ.get('AUTHOR_ASSOCIATION') not in MEMBERS:
        gh.comment(n, 'Thanks! Only members of the lab can request orders here, so this request was not added. '
                      'Please ask someone in the lab to request it.')
        gh.update(n, state='closed', state_reason='not_planned')
        print(f'{who} is not a lab member; closed.')
        return 0

    new_item = 'new-item' in labels or re.match(r'new (chemical|supply)\s*:', title, re.I)
    if new_item:
        kind = 'chemical' if title.lower().startswith('new chemical') else 'supply'
        f = parse_form(body)
        if not f.get('name') or not re.match(r'https?://\S+$', f.get('link', '')):
            gh.comment(n, "This request needs at least the item's **name** and a **link** to the product (or a close "
                          'example) starting with `https://`. Nothing was added: please close this and open a new request with them.')
            print('New-item request is missing a name or link; left open.')
            return 0
    else:
        item_id, qty, notes = parse(title, body)
        if not item_id:
            gh.comment(n, "I couldn't find an item ID like `C-001` or `S-005` in the title, so nothing was added. "
                          'Please use the **Request reorder** button on the inventory site.')
            return 0

    today = datetime.datetime.now(LAB_TZ).date().isoformat()
    git('config', 'user.name', 'github-actions[bot]')
    git('config', 'user.email', '41898282+github-actions[bot]@users.noreply.github.com')
    for attempt in range(1, 4):
        git('fetch', 'origin', 'main')
        git('reset', '--hard', 'origin/main')       # always edit the latest copy
        try:
            if new_item:
                check_new_item(gh, n, f, site)
                item, row, what = {}, new_item_row(kind, f, who, today), f'New {kind}'
            else:
                item = check_reorder(gh, n, item_id)
                row, what = reorder_row(item, qty, notes, who, today), 'Flag needed'
        except Done:
            print('Answered without adding an order.')
            return 0
        order = add_row(so.DATA_FILE, row)
        git('add', so.DATA_FILE)
        git('commit', '-m', f"{what}: {order['Order ID']} {order['Item name']} (site request #{n})")
        try:
            git('push', 'origin', 'HEAD:main')
            break
        except subprocess.CalledProcessError as e:
            print(f'Push rejected (attempt {attempt}); someone else pushed first. Retrying.\n{e.stderr}')
    else:
        gh.comment(n, 'Could not save this request after 3 tries. Please try again, or ask Claude to add it.')
        return 1
    print(f"Added {order['Order ID']}: {order['Item name']}")

    # Make this issue the order's issue. The new body @mentions the orderer, and GitHub emails them
    # once, with the full details. It isn't assigned and gets no extra comment, because each of those
    # sends another email. (Not a full sync: GitHub's issue list can lag a few seconds behind the
    # relabel, and a sync that missed this issue would open a duplicate.)
    body = so.body_for(order, item, site, assignee)
    gh.update(n, title=so.title_for(order), labels=['order', 'needed'], body=body)
    print(f'Issue #{n} is now {so.title_for(order)}')
    return 0


if __name__ == '__main__':
    sys.exit(main())

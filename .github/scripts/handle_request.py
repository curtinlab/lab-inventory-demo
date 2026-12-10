#!/usr/bin/env python3
"""
Turn a "Reorder:" issue (opened from the site's "Request reorder" button) into a tracked order.

The issue title carries the item ID, e.g. "Reorder: C-001 Tween 80 (Polysorbate 80), 500 mL".
The body may carry "Qty: 2" and "Notes: ..." lines.

  lab member, known item, no open order -> add an Orders row (Needed), push the spreadsheet,
                                           make this issue the order's issue ([O-###] title,
                                           labels, assigned to the orderer) and @mention them
                                           in a comment, so they get the full details by email
  item already has an open order        -> comment with a link to it and close
  not a lab member                      -> comment and close (the repo is public)
  no item ID / unknown item             -> comment and leave open for a person to sort out

Environment: GITHUB_TOKEN, GITHUB_REPOSITORY, ISSUE_NUMBER, ISSUE_TITLE, ISSUE_BODY,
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


def parse(title, body):
    """Return (item_id or None, qty or None, notes)."""
    m = ITEM_ID.search(title or '')
    qty, notes = None, ''
    for line in (body or '').splitlines():
        k, _, v = line.partition(':')
        k, v = k.strip().strip('*_ ').lower(), v.strip().strip('*_` ').strip()
        if k == 'qty':
            n = re.search(r'\d+', v)
            qty = int(n.group()) if n and int(n.group()) > 0 else None
        elif k == 'notes' and v:
            notes = re.sub(r'[*_`]', '', v)[:300]
    return (m.group(1) if m else None), qty, notes


def open_order_for(orders, item_id):
    return next((o for o in orders if o.get('Item ID') == item_id and o.get('Status') in ('Needed', 'Ordered')), None)


def add_order(path, item, qty, notes, who, today):
    """Append a Needed row to the Orders sheet. Returns the new order as a dict (like read_orders)."""
    wb = openpyxl.load_workbook(path)                 # not data_only: keep dropdowns and formatting
    ws = wb['Orders']
    head = [c.value for c in ws[1]]
    col = {h: i + 1 for i, h in enumerate(head) if h}
    last, top = 1, 0
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=col['Order ID']).value
        if v:
            last = r
            m = re.fullmatch(r'O-(\d+)', str(v).strip())
            if m:
                top = max(top, int(m.group(1)))
    oid = f'O-{top + 1:03d}'
    values = {'Order ID': oid, 'Item ID': item['ID'], 'Item name': item.get('Item name'),
              'Vendor': item.get('Vendor') or None, 'Catalog #': item.get('Catalog #') or None,
              'Qty': qty, 'Status': 'Needed', 'Requested by': who, 'Date requested': today,
              'Notes': notes or None}
    for k, v in values.items():
        ws.cell(row=last + 1, column=col[k], value=v)
    wb.save(path)
    return {k: so._clean(v) for k, v in values.items()}


def git(*args):
    return subprocess.run(['git', *args], check=True, capture_output=True, text=True).stdout.strip()


def main():
    n = int(os.environ['ISSUE_NUMBER'])
    who = os.environ.get('ISSUE_AUTHOR', 'someone')
    repo, assignee, site = so.settings()
    gh = so.GitHub(os.environ['GITHUB_TOKEN'], repo)

    if os.environ.get('AUTHOR_ASSOCIATION') not in MEMBERS:
        gh.comment(n, 'Thanks! Only members of the lab can request orders here, so this request was not added. '
                      'Please ask someone in the lab to flag it.')
        gh.update(n, state='closed', state_reason='not_planned')
        print(f'{who} is not a lab member; closed.')
        return 0

    item_id, qty, notes = parse(os.environ.get('ISSUE_TITLE', ''), os.environ.get('ISSUE_BODY', ''))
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
        item = so.read_inventory(so.DATA_FILE).get(item_id)
        if not item:
            gh.comment(n, f'There is no item `{item_id}` in the inventory, so nothing was added.')
            return 0
        existing = open_order_for(so.read_orders(so.DATA_FILE), item_id)
        if existing:
            link = next((f' (#{i["number"]})' for i in gh.order_issues()
                         if i['title'].startswith(f"[{existing['Order ID']}]")), '')
            gh.comment(n, f"**{item.get('Item name')}** already has an open order: "
                          f"{existing['Order ID']}{link}, marked {existing['Status']}. Closing this one.")
            gh.update(n, state='closed', state_reason='not_planned')
            print(f'{item_id} already has {existing["Order ID"]}; closed.')
            return 0
        order = add_order(so.DATA_FILE, item, qty, notes, who, today)
        git('add', so.DATA_FILE)
        git('commit', '-m', f"Flag needed: {order['Order ID']} {item.get('Item name')} (site request #{n})")
        try:
            git('push', 'origin', 'HEAD:main')
            break
        except subprocess.CalledProcessError as e:
            print(f'Push rejected (attempt {attempt}); someone else pushed first. Retrying.\n{e.stderr}')
    else:
        gh.comment(n, 'Could not save this request after 3 tries. Please try again, or ask Claude to flag it.')
        return 1
    print(f"Added {order['Order ID']} for {item_id}")

    # Make this issue the order's issue, then tell the orderer. The opener doesn't get emailed about
    # their own issue, and editing a body sends no email, so the @mention goes in a comment.
    # (Not a full sync: GitHub's issue list can lag a few seconds behind the relabel, and a sync that
    # missed this issue would open a duplicate. The next push's sync picks it up normally.)
    body = so.body_for(order, item, site, assignee)
    gh.update(n, title=so.title_for(order), labels=['order', 'needed'], body=body,
              **({'assignees': [assignee]} if assignee else {}))
    gh.comment(n, body)
    print(f'Issue #{n} is now {so.title_for(order)}')
    return 0


if __name__ == '__main__':
    sys.exit(main())

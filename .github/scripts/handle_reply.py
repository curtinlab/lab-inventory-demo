#!/usr/bin/env python3
"""
Act on a reply to an order issue (usually an email reply, which GitHub posts as a comment).

First word "ordered"            -> Orders row: Status Ordered, Date ordered = today, rest of line -> Notes
First word "cancel"/"cancelled" -> Orders row: Status Cancelled
Anything else                   -> ignored (ordinary discussion)

It edits the spreadsheet, commits and pushes to main (retrying if someone else pushed first),
then runs the same issue sync as sync_orders.py so labels, comments and closing stay consistent.
The workflow only runs this for comments by the repo owner, org members or collaborators.

Environment: GITHUB_TOKEN, GITHUB_REPOSITORY, ISSUE_TITLE, ISSUE_NUMBER, COMMENT_BODY,
             COMMENT_AUTHOR, ORDER_ASSIGNEE, SITE_URL (optional), DATA_FILE
"""
import datetime, os, re, subprocess, sys
from zoneinfo import ZoneInfo
import openpyxl

sys.path.insert(0, os.path.dirname(__file__))
import sync_orders as so

LAB_TZ = ZoneInfo('America/Los_Angeles')
COMMANDS = {'ordered': 'Ordered', 'cancel': 'Cancelled', 'cancelled': 'Cancelled', 'canceled': 'Cancelled'}


def parse(comment):
    """Return (status, note) from the first non-empty line, or (None, '') if it isn't a command."""
    for line in (comment or '').splitlines():
        line = line.strip().lstrip('>*_` ').strip()
        if line:
            break
    else:
        return None, ''
    m = re.match(r'([A-Za-z]+)[\s:,.!-]*(.*)', line)
    if not m:
        return None, ''
    status = COMMANDS.get(m.group(1).lower())
    return status, (m.group(2).strip().strip('*_` ').strip() if status else '')


def apply(path, oid, status, note, today, who):
    """Edit the Orders row. Returns (changed, message)."""
    wb = openpyxl.load_workbook(path)                 # not data_only: keep dropdowns and formatting
    ws = wb['Orders']
    head = [c.value for c in ws[1]]
    col = {h: i for i, h in enumerate(head) if h}
    for row in ws.iter_rows(min_row=2):
        if row[col['Order ID']].value != oid:
            continue
        current = (row[col['Status']].value or '').strip()
        if current == status:
            return False, f'{oid} is already {status}.'
        if current in ('Received', 'Cancelled'):
            return False, f'{oid} is already {current}, so it was not changed.'
        if status == 'Ordered' and current != 'Needed':
            return False, f'{oid} is {current}, so it can\'t be marked ordered.'
        row[col['Status']].value = status
        if status == 'Ordered':
            row[col['Date ordered']].value = today
        if note:
            old = row[col['Notes']].value
            row[col['Notes']].value = f'{old}; {note}' if old else note
        wb.save(path)
        return True, f'{oid} marked {status} by {who}' + (f' ({note})' if note else '')
    return False, f'No row {oid} in the Orders sheet.'


def git(*args):
    return subprocess.run(['git', *args], check=True, capture_output=True, text=True).stdout.strip()


def main():
    status, note = parse(os.environ.get('COMMENT_BODY', ''))
    if not status:
        print('Not an order command; nothing to do.')
        return 0
    m = so.TITLE_ID.match(os.environ.get('ISSUE_TITLE', ''))
    if not m:
        print('Issue title has no [O-###]; nothing to do.')
        return 0
    oid, who = m.group(1), os.environ.get('COMMENT_AUTHOR', 'someone')
    today = datetime.datetime.now(LAB_TZ).date().isoformat()
    repo, assignee, site = so.settings()
    gh = so.GitHub(os.environ['GITHUB_TOKEN'], repo)

    git('config', 'user.name', 'github-actions[bot]')
    git('config', 'user.email', '41898282+github-actions[bot]@users.noreply.github.com')
    for attempt in range(1, 4):
        git('fetch', 'origin', 'main')
        git('reset', '--hard', 'origin/main')       # always edit the latest copy
        changed, msg = apply(so.DATA_FILE, oid, status, note, today, who)
        print(msg)
        if not changed:
            gh.comment(int(os.environ['ISSUE_NUMBER']), f'No change: {msg}')
            return 0
        git('add', so.DATA_FILE)
        git('commit', '-m', f'{status} via email: {oid}' + (f' ({note})' if note else ''))
        try:
            git('push', 'origin', 'HEAD:main')
            break
        except subprocess.CalledProcessError as e:
            print(f'Push rejected (attempt {attempt}); someone else pushed first. Retrying.\n{e.stderr}')
    else:
        gh.comment(int(os.environ['ISSUE_NUMBER']),
                   'Could not save that change after 3 tries. Please reply again, or ask Claude to do it.')
        return 1

    # Pushes made with the workflow token don't start other workflows, so update the issue here.
    log = so.sync(gh, so.read_orders(so.DATA_FILE), assignee, site, so.read_inventory(so.DATA_FILE))
    print('\n'.join(log))
    return 0


if __name__ == '__main__':
    sys.exit(main())

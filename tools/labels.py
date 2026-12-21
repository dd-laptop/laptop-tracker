#!/usr/bin/env python3
"""Make the Niimbot label sheet: one row per item that gets a sticker, plus a
locker sign. The same job the Apps Script "Make labels for the Niimbot" menu
does, without needing the Google Sheet.

Input: a CSV with at least a "Serial ID" column. "Model", "Type" and "Retired"
are used when present: retired items and admin-only types (SSD) get no label.

Two kinds of link:

  Sticker site (default, recommended). Links point at the forwarding page, so
  later moves (Apps Script to FormSG, or anything else) need no reprint:
      python3 tools/labels.py items.csv -o labels.csv

  Straight to a FormSG form, with the serial prefilled:
      python3 tools/labels.py items.csv -o labels.csv \
          --form https://form.gov.sg/<form id> --field <Serial ID field id>

Output columns: Serial ID, Model, Link. In the Niimbot app, use Excel/CSV
import for batch printing, bind the QR code to "Link" and the text to
"Serial ID". The file is UTF-8 with a BOM so Excel keeps names intact.
"""
import argparse
import csv
import re
import sys
from urllib.parse import quote

STICKER_SITE = 'https://dd-laptop.github.io/laptop-tracker/'
ADMIN_ONLY_TYPES = {'ssd'}
LOCKER_SIGN = ('(locker sign)', 'Scan to find an item')


def link(base, param, serial):
    """base?param=serial, with the serial URL-encoded (spaces become %20)."""
    sep = '&' if '?' in base else '?'
    return base + sep + quote(param, safe='') + '=' + quote(serial, safe='')


def truthy(v):
    return str(v or '').strip().lower() in ('true', 'yes', 'y', '1', 'retired')


def rows_for_labels(items, base, param):
    out = []
    seen = set()
    for r in items:
        serial = re.sub(r'\s+', ' ', str(r.get('Serial ID') or '')).strip()
        if not serial:
            continue
        if truthy(r.get('Retired')):
            continue
        if str(r.get('Type') or '').strip().lower() in ADMIN_ONLY_TYPES:
            continue
        if serial in seen:
            raise ValueError('Serial %r appears twice in the input.' % serial)
        seen.add(serial)
        out.append([serial, str(r.get('Model') or '').strip(), link(base, param, serial)])
    # The locker sign opens the form (or search page) with no serial.
    out.append([LOCKER_SIGN[0], LOCKER_SIGN[1], link(base, param, '')])
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('items', help='CSV with a "Serial ID" column')
    ap.add_argument('-o', '--out', default='labels.csv')
    ap.add_argument('--form', help='FormSG form URL, e.g. https://form.gov.sg/<form id>')
    ap.add_argument('--field', help='FormSG field ID of the Serial ID short answer field')
    ap.add_argument('--base', default=STICKER_SITE, help='sticker site address (default %(default)s)')
    a = ap.parse_args(argv)

    if a.form or a.field:
        if not (a.form and a.field):
            ap.error('--form and --field go together')
        if not re.fullmatch(r'https://form\.gov\.sg/[A-Za-z0-9]+', a.form):
            ap.error('--form must look like https://form.gov.sg/<form id>')
        if not re.fullmatch(r'[A-Za-z0-9_-]{1,64}', a.field):
            ap.error('--field must be the field ID shown in the FormSG editor')
        base, param = a.form, a.field
    else:
        base, param = a.base, 'i'

    with open(a.items, newline='', encoding='utf-8-sig') as f:
        items = list(csv.DictReader(f))
    if items and 'Serial ID' not in items[0]:
        ap.error('the input has no "Serial ID" column')

    rows = rows_for_labels(items, base, param)
    with open(a.out, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(['Serial ID', 'Model', 'Link'])
        w.writerows(rows)
    print('%d item labels plus 1 locker sign written to %s' % (len(rows) - 1, a.out), file=sys.stderr)


if __name__ == '__main__':
    main()

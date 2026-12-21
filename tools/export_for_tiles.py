#!/usr/bin/env python3
"""Turn a backup of the Google Sheet into two CSVs ready for Plumber Tiles.

    pip install openpyxl
    python3 tools/export_for_tiles.py "Laptop tracker backup.xlsx" -o out/

Take the .xlsx from the "Laptop tracker backups" folder, or File > Download >
Microsoft Excel. Writes:

  status_tile.csv   one row per item: Serial ID, Type, Model, Kit, Notes,
                    Current holder, Holder kind, Since, Kit note, Verified,
                    Last verified, Retired, Legacy history
  history_tile.csv  every move from Seed, Admin log and Page log, newest first:
                    Timestamp, Serial ID, Holder, Holder kind, Moved on, Note,
                    Logged by, Source

Dates are written as text: timestamps as yyyy-MM-dd HH:mm, dates as
yyyy-MM-dd, both Singapore time (the sheet's time zone since 16 Dec 2026, so
the .xlsx already holds Singapore wall-clock times).

Serials are written exactly as stored. Several are all digits; if you open
the CSV in Excel first, it turns them into numbers. Import the CSV directly.
"""
import argparse
import csv
import datetime as dt
import os
import re
import sys

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.exit('Needs openpyxl: pip install openpyxl')

KIT_NOTE_DATE = re.compile(r'\s*\(\d{1,2} [A-Z][a-z]{2}\)$')   # " (16 Dec)" added by the Status formula


def table(wb, name):
    """Rows of a tab as dicts keyed by its header row. Missing tab = []."""
    if name not in wb.sheetnames:
        return []
    rows = list(wb[name].iter_rows(values_only=True))
    if not rows:
        return []
    head = [str(h).strip() if h is not None else '' for h in rows[0]]
    out = []
    for r in rows[1:]:
        if r is None or all(v in (None, '') for v in r):
            continue
        out.append({h: (r[i] if i < len(r) else None) for i, h in enumerate(head) if h})
    return out


def text(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def stamp(v):
    """A timestamp as yyyy-MM-dd HH:mm, or '' when blank or not a date."""
    if isinstance(v, dt.datetime):
        return v.strftime('%Y-%m-%d %H:%M')
    if isinstance(v, dt.date):
        return v.strftime('%Y-%m-%d 00:00')
    return ''


def day(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime('%Y-%m-%d')
    return ''


def truthy(v):
    return v is True or text(v).lower() in ('true', 'yes', '1')


def build(wb):
    kinds = {text(h.get('Name')): text(h.get('Kind')) for h in table(wb, 'Holders')}
    items = {text(r.get('Serial ID')): r for r in table(wb, 'Items') if text(r.get('Serial ID'))}

    status_rows = []
    for s in table(wb, 'Status'):
        serial = text(s.get('Serial ID'))
        if not serial:
            continue
        it = items.get(serial, {})
        holder = text(s.get('Current holder'))
        if holder == 'No record':
            holder = ''
        status_rows.append({
            'Serial ID': serial,
            'Type': text(it.get('Type')),
            'Model': text(s.get('Model')),
            'Kit': text(s.get('Kit')),
            'Notes': text(s.get('Notes')),
            'Current holder': holder,
            'Holder kind': kinds.get(holder, ''),
            'Since': stamp(s.get('Since')),
            'Kit note': KIT_NOTE_DATE.sub('', text(s.get('Kit note'))),
            'Verified': '',
            'Last verified': day(s.get('Last verified')),
            'Retired': 'Yes' if truthy(it.get('Retired')) else '',
            'Legacy history': text(it.get('Legacy history')),
        })
    missing = sorted(set(items) - {r['Serial ID'] for r in status_rows})
    if missing:
        raise ValueError('On Items but not on Status (run Refresh Status first): ' + ', '.join(missing))

    history = []
    for name, note_col, by in (('Seed', 'Anything missing or damaged?', lambda r: 'Confluence import'),
                               ('Admin log', 'Note', lambda r: text(r.get('By'))),
                               ('Page log', 'Note', lambda r: text(r.get('Name on phone')))):
        for r in table(wb, name):
            serial = text(r.get('Item'))
            if not serial:
                continue
            holder = text(r.get('Who has it now?'))
            history.append({
                'Timestamp': stamp(r.get('Timestamp')),
                'Serial ID': serial,
                'Holder': holder,
                'Holder kind': kinds.get(holder, ''),
                'Moved on': day(r.get('When did it move?')),
                'Note': text(r.get(note_col)),
                'Logged by': by(r),
                'Source': name,
                '_t': r.get('Timestamp') if isinstance(r.get('Timestamp'), dt.datetime) else dt.datetime.min,
            })
    history.sort(key=lambda h: h['_t'], reverse=True)
    for h in history:
        del h['_t']
    return status_rows, history


def write(path, rows, columns):
    with open(path, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.DictWriter(f, fieldnames=columns)
        w.writeheader()
        w.writerows(rows)


STATUS_COLUMNS = ['Serial ID', 'Type', 'Model', 'Kit', 'Notes', 'Current holder', 'Holder kind', 'Since',
                  'Kit note', 'Verified', 'Last verified', 'Retired', 'Legacy history']
HISTORY_COLUMNS = ['Timestamp', 'Serial ID', 'Holder', 'Holder kind', 'Moved on', 'Note', 'Logged by', 'Source']


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('xlsx')
    ap.add_argument('-o', '--out', default='.')
    a = ap.parse_args(argv)
    # data_only: the cached values of formulas (Current holder, Since, Kit note), not the formulas
    wb = openpyxl.load_workbook(a.xlsx, data_only=True, read_only=True)
    status_rows, history = build(wb)
    if status_rows and not any(r['Current holder'] for r in status_rows):
        raise SystemExit('Status has no holders in this file: download the .xlsx from Google Sheets '
                         '(it saves formula results) rather than re-saving it in another app.')
    os.makedirs(a.out, exist_ok=True)
    write(os.path.join(a.out, 'status_tile.csv'), status_rows, STATUS_COLUMNS)
    write(os.path.join(a.out, 'history_tile.csv'), history, HISTORY_COLUMNS)
    print('%d items, %d moves written to %s' % (len(status_rows), len(history), a.out), file=sys.stderr)


if __name__ == '__main__':
    main()

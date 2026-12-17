import csv
import datetime as dt
import os
import sys
from urllib.parse import parse_qs, urlparse

import openpyxl
import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.join(ROOT, 'tools'))
import export_for_tiles  # noqa: E402
import labels  # noqa: E402

FORM = 'https://form.gov.sg/66f1c0ffee0123456789abcd'
FIELD = '66f1c0ffee0123456789abce'


def write_csv(path, rows):
    with open(path, 'w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]))
        w.writeheader()
        w.writerows(rows)


def read_csv(path):
    with open(path, newline='', encoding='utf-8-sig') as f:
        return list(csv.DictReader(f))


ITEMS = [
    {'Serial ID': 'PF69N3H1', 'Type': 'Laptop', 'Model': 'ThinkPad P16', 'Retired': 'FALSE'},
    {'Serial ID': '225 954 6010 952', 'Type': 'Accessory', 'Model': 'USB adapter', 'Retired': 'FALSE'},
    {'Serial ID': 'Set 1; NJF381R007828P2202', 'Type': 'Accessory', 'Model': 'Set', 'Retired': 'FALSE'},
    {'Serial ID': 'OLD1', 'Type': 'Laptop', 'Model': 'Old', 'Retired': 'TRUE'},
    {'Serial ID': 'S65VNE0R325798', 'Type': 'SSD', 'Model': 'NVMe', 'Retired': 'FALSE'},
    {'Serial ID': '', 'Type': '', 'Model': 'blank row', 'Retired': ''},
]


def test_form_links_prefill_the_exact_serial(tmp_path):
    src, out = tmp_path / 'items.csv', tmp_path / 'labels.csv'
    write_csv(src, ITEMS)
    labels.main([str(src), '-o', str(out), '--form', FORM, '--field', FIELD])
    rows = read_csv(out)
    assert [r['Serial ID'] for r in rows] == ['PF69N3H1', '225 954 6010 952', 'Set 1; NJF381R007828P2202', '(locker sign)']
    for r in rows[:-1]:
        u = urlparse(r['Link'])
        assert f'{u.scheme}://{u.netloc}{u.path}' == FORM
        assert parse_qs(u.query) == {FIELD: [r['Serial ID']]}   # round-trips spaces and semicolons
    assert rows[-1]['Link'] == FORM + '?' + FIELD + '='


def test_default_links_use_the_sticker_site(tmp_path):
    src, out = tmp_path / 'items.csv', tmp_path / 'labels.csv'
    write_csv(src, ITEMS)
    labels.main([str(src), '-o', str(out)])
    rows = read_csv(out)
    assert rows[0]['Link'] == 'https://dd-laptop.github.io/laptop-tracker/?i=PF69N3H1'
    assert rows[1]['Link'] == 'https://dd-laptop.github.io/laptop-tracker/?i=225%20954%206010%20952'


def test_bad_form_arguments_are_refused(tmp_path):
    src = tmp_path / 'items.csv'
    write_csv(src, ITEMS)
    for args in (['--form', FORM], ['--form', 'https://example.com/x', '--field', FIELD],
                 ['--form', FORM, '--field', 'has space']):
        with pytest.raises(SystemExit):
            labels.main([str(src), '-o', str(tmp_path / 'x.csv')] + args)


def test_duplicate_serials_stop_the_run():
    with pytest.raises(ValueError, match='appears twice'):
        labels.rows_for_labels([{'Serial ID': 'A1'}, {'Serial ID': 'A1'}], FORM, FIELD)


def workbook(path):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    def tab(name, rows):
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    t = dt.datetime
    tab('Items', [['Serial ID', 'Type', 'Model', 'Kit', 'Notes', 'Legacy history', 'Retired'],
                  ['PF69N3H1', 'Laptop', 'ThinkPad', 'Mouse, Charger', '', 'Ken - 01/06/26', False],
                  ['6008852738', 'Accessory', 'Router', '', '', '', False],
                  ['OLD1', 'Laptop', 'Old', '', '', '', True]])
    tab('Holders', [['Name', 'Kind'], ['Lee Jun Hong Eric', 'Person'], ['Lvl 3 Lab', 'Locker'], ['Retired', 'State']])
    tab('Status', [['Serial ID', 'Model', 'Kit', 'Notes', 'Current holder', 'Since', 'Kit note', 'Verified', 'Last verified'],
                   ['PF69N3H1', 'ThinkPad', 'Mouse, Charger', '', 'Lee Jun Hong Eric', t(2026, 12, 14, 9, 52, 51),
                    'charger missing (14 Dec)', False, t(2026, 12, 16, 23, 26)],
                   ['6008852738', 'Router', '', '', 'No record', '', '', False, ''],
                   ['OLD1', 'Old', '', '', 'Retired', t(2026, 12, 7, 16, 47), '', False, '']])
    tab('Seed', [['Timestamp', 'Item', 'Who has it now?', 'When did it move?', 'Anything missing or damaged?'],
                 [t(2026, 12, 7, 16, 47), 'PF69N3H1', 'Lvl 3 Lab', None, None],
                 [t(2026, 12, 7, 16, 47), 'OLD1', 'Retired', None, None]])
    tab('Admin log', [['Timestamp', 'Item', 'Who has it now?', 'When did it move?', 'Note', 'By'],
                      [t(2026, 12, 14, 10, 19), 'PF69N3H1', 'Lvl 3 Lab', None, '', 'admin@example.com']])
    tab('Page log', [['Timestamp', 'Item', 'Who has it now?', 'When did it move?', 'Note', 'Name on phone'],
                     [t(2026, 12, 14, 9, 52, 51), 'PF69N3H1', 'Lee Jun Hong Eric', dt.datetime(2026, 12, 10), 'charger missing', '(Google Form)']])
    wb.save(path)


def test_export_maps_status_and_history(tmp_path):
    x = tmp_path / 'backup.xlsx'
    workbook(x)
    export_for_tiles.main([str(x), '-o', str(tmp_path / 'out')])
    status = read_csv(tmp_path / 'out' / 'status_tile.csv')
    history = read_csv(tmp_path / 'out' / 'history_tile.csv')

    pf = status[0]
    assert pf['Serial ID'] == 'PF69N3H1'
    assert pf['Since'] == '2026-12-14 09:52'
    assert pf['Kit note'] == 'charger missing'
    assert pf['Holder kind'] == 'Person'
    assert pf['Last verified'] == '2026-12-16'
    assert pf['Legacy history'] == 'Ken - 01/06/26'
    router = status[1]
    assert router['Serial ID'] == '6008852738'           # digits stay as written
    assert router['Current holder'] == '' and router['Since'] == ''
    assert status[2]['Retired'] == 'Yes'

    assert [h['Timestamp'] for h in history] == ['2026-12-14 10:19', '2026-12-14 09:52', '2026-12-07 16:47', '2026-12-07 16:47']
    page = history[1]
    assert page['Moved on'] == '2026-12-10' and page['Logged by'] == '(Google Form)' and page['Source'] == 'Page log'
    assert history[0]['Logged by'] == 'admin@example.com'
    assert {h['Logged by'] for h in history[2:]} == {'Confluence import'}


def test_export_stops_if_status_is_behind_items(tmp_path):
    x = tmp_path / 'backup.xlsx'
    workbook(x)
    wb = openpyxl.load_workbook(x)
    wb['Items'].append(['NEW1', 'Laptop', 'New', '', '', '', False])
    wb.save(x)
    with pytest.raises(ValueError, match='NEW1'):
        export_for_tiles.main([str(x), '-o', str(tmp_path / 'out')])

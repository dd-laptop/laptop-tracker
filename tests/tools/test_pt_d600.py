import csv
import os
import sys

import pytest
import zxingcpp
from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.join(ROOT, 'tools'))
import labels  # noqa: E402
import pt_d600_labels as pt  # noqa: E402

SERIALS = ['TEST001', '111 222 3333 444', 'TEST002; IMEI 1: 000000000000001; IMEI 2: 000000000000002']


@pytest.fixture
def source(tmp_path):
    path = tmp_path / 'labels.csv'
    rows = labels.rows_for_labels([{'Serial ID': s, 'Model': 'Example laptop'} for s in SERIALS],
                                  labels.STICKER_SITE, 'i')
    with open(path, 'w', newline='', encoding='utf-8-sig') as f:
        csv.writer(f).writerows([['Serial ID', 'Model', 'Link']] + rows)
    return path, [r[2] for r in rows]


def output(folder):
    with open(folder / 'All labels' / 'index.csv', newline='', encoding='utf-8-sig') as f:
        return list(csv.DictReader(f))


def decode(path):
    img = Image.open(path).convert('L')
    found = zxingcpp.read_barcodes(img.resize((img.width * 4, img.height * 4), Image.Resampling.NEAREST))
    return [b.text for b in found]


def test_every_label_scans_to_its_link(source, tmp_path):
    path, links = source
    pt.main([str(path), '-o', str(tmp_path / 'out')])
    rows = output(tmp_path / 'out')
    assert [r['Serial'] for r in rows] == SERIALS + ['Locker']
    for r, link in zip(rows, links):
        image = tmp_path / 'out' / 'All labels' / r['File']
        assert decode(image) == [link]
        assert Image.open(image).height == pt.HEIGHT
    assert (tmp_path / 'out' / 'Print labels.ps1').exists()


def test_one_sign_per_locker(source, tmp_path):
    holders = tmp_path / 'holders.csv'
    holders.write_text('Name,Kind\nExample Person,Person\nLocker A,Locker\nLocker B,Locker\n')
    pt.main([str(source[0]), '--lockers', str(holders), '-o', str(tmp_path / 'out')])
    assert [r['Serial'] for r in output(tmp_path / 'out')] == SERIALS + ['Locker A', 'Locker B']


def test_only_and_unknown_serial(source, tmp_path):
    pt.main([str(source[0]), '--only', 'TEST001', '-o', str(tmp_path / 'out')])
    assert [r['Serial'] for r in output(tmp_path / 'out')] == ['TEST001']
    with pytest.raises(SystemExit):
        pt.main([str(source[0]), '--only', 'NOPE', '-o', str(tmp_path / 'out2')])


def test_does_not_mix_with_an_old_set(source, tmp_path):
    pt.main([str(source[0]), '-o', str(tmp_path / 'out')])
    with pytest.raises(SystemExit):
        pt.main([str(source[0]), '-o', str(tmp_path / 'out')])

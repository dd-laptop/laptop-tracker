#!/usr/bin/env python3
"""Draw label images for a Brother PT-D600 (24mm TZe tape, 180 dpi).

Input: the CSV from tools/labels.py, or the sheet's Labels tab downloaded as
CSV (columns Serial ID, Model, Link):

    python3 tools/labels.py items.csv -o labels.csv
    python3 tools/pt_d600_labels.py labels.csv -o out/pt-d600

Writes "All labels/" (one PNG per label, plus index.csv) and a copy of
"Print labels.ps1", which prints them from Windows. Copy the whole output
folder to the PC with the printer.

The locker sign row becomes one sign, or one per locker with --lockers and the
sheet's Holders tab as CSV (columns Name, Kind).

The output holds serials and locker names: keep it out of the repo.
Needs: pip install segno pillow
"""
import argparse
import csv
import os
import re
import shutil
import sys

import segno
from PIL import Image, ImageDraw, ImageFont

DPI = 180
HEIGHT = 128            # dots the print head covers on 24mm tape, about 18mm
TEXT_X = HEIGHT + 8
TEXT_WIDTH = 330
QUIET = 2               # blank modules drawn round the QR code
LOCKER_SIGN = '(locker sign)'
HINT_ITEM = 'Scan to log who has it'
HINT_LOCKER = 'Scan to find an item'
PRINT_SCRIPT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Print labels.ps1')

FONTS_BOLD = ['DejaVuSansMono-Bold.ttf', 'consolab.ttf', '/System/Library/Fonts/Menlo.ttc']
FONTS_TEXT = ['DejaVuSans.ttf', 'segoeui.ttf', '/System/Library/Fonts/Helvetica.ttc']


def font(names, size):
    for name in names:
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    raise OSError('None of these fonts are installed: ' + ', '.join(names))


def qr_image(url):
    """QR code at a whole number of printer dots per module, and that number."""
    for error in ('m', 'l'):
        qr = segno.make(url, error=error, micro=False, boost_error=False)
        size = qr.symbol_size(border=QUIET)[0]
        dots = HEIGHT // size
        if dots >= 2:
            break
    if dots < 1:
        raise ValueError('Link is too long for a QR code on this tape: ' + url)
    img = Image.new('L', (HEIGHT, HEIGHT), 255)
    d = ImageDraw.Draw(img)
    off = (HEIGHT - size * dots) // 2 + QUIET * dots
    for y, row in enumerate(qr.matrix):
        for x, dark in enumerate(row):
            if dark:
                x0, y0 = off + x * dots, off + y * dots
                d.rectangle([x0, y0, x0 + dots - 1, y0 + dots - 1], fill=0)
    return img, dots


def fit(draw, text, names, size, smallest):
    """Largest font that fits the text area; shortens the text at the smallest."""
    for s in range(size, smallest - 1, -1):
        f = font(names, s)
        if draw.textlength(text, font=f) <= TEXT_WIDTH:
            return f, text
    while text and draw.textlength(text + '...', font=f) > TEXT_WIDTH:
        text = text[:-1]
    return f, text + '...'


def label_image(title, model, url, hint):
    qr, dots = qr_image(url)
    img = Image.new('L', (TEXT_X + TEXT_WIDTH + 6, HEIGHT), 255)
    img.paste(qr, (0, 0))
    d = ImageDraw.Draw(img)
    d.fontmode = '1'    # no antialiasing: the printer only does black or white
    # Cells holding several serials ("Set 1; ...", serial plus IMEIs) show the first part.
    if d.textlength(title, font=font(FONTS_BOLD, 24)) > TEXT_WIDTH and ';' in title:
        title = title.split(';')[0].strip()
    f, text = fit(d, title, FONTS_BOLD, 40, 22)
    d.text((TEXT_X, 14), text, font=f, fill=0)
    y = 14 + f.size + 10
    f, text = fit(d, model, FONTS_TEXT, 22, 16)
    d.text((TEXT_X, y), text, font=f, fill=0)
    d.text((TEXT_X, HEIGHT - 26), hint, font=font(FONTS_TEXT, 16), fill=0)
    right = img.point(lambda v: 255 - v).getbbox()[2]
    img = img.crop((0, 0, min(img.width, right + 6), HEIGHT))
    return img.convert('1', dither=Image.Dither.NONE), dots


def read_csv(path, *columns):
    with open(path, newline='', encoding='utf-8-sig') as f:
        r = csv.DictReader(f)
        missing = [c for c in columns if c not in (r.fieldnames or [])]
        if missing:
            raise ValueError('%s has no "%s" column' % (path, missing[0]))
        return list(r)


def label_rows(rows, lockers=()):
    """(title, second line, link, hint) per label, items first, then signs."""
    items, signs = [], []
    for r in rows:
        serial = (r['Serial ID'] or '').strip()
        if serial == LOCKER_SIGN:
            signs += [(name, 'Locker', r['Link'], HINT_LOCKER) for name in lockers or ['Locker']]
        elif serial:
            items.append((serial, (r['Model'] or '').strip(), r['Link'], HINT_ITEM))
    return items + signs


def file_name(number, title):
    return '%03d %s.png' % (number, re.sub(r'[^A-Za-z0-9 ._-]+', '_', title).strip()[:60])


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('labels', help='CSV with Serial ID, Model and Link columns')
    ap.add_argument('-o', '--out', default='out/pt-d600')
    ap.add_argument('--lockers', help='Holders tab as CSV, for one sign per locker')
    ap.add_argument('--only', nargs='+', metavar='SERIAL', help='make only these items')
    a = ap.parse_args(argv)

    try:
        rows = read_csv(a.labels, 'Serial ID', 'Model', 'Link')
        lockers = []
        if a.lockers:
            lockers = [r['Name'] for r in read_csv(a.lockers, 'Name', 'Kind') if r['Kind'] == 'Locker']
        labels = label_rows(rows, lockers)
        if a.only:
            missing = set(a.only) - {t for t, _, _, _ in labels}
            if missing:
                raise ValueError('Not in the input: ' + ', '.join(sorted(missing)))
            labels = [x for x in labels if x[0] in a.only]
    except ValueError as e:
        ap.error(str(e))

    folder = os.path.join(a.out, 'All labels')
    if os.path.isdir(folder) and os.listdir(folder):
        ap.error('%s already has files in it; delete it or pick another -o' % folder)
    os.makedirs(folder, exist_ok=True)
    length = 0
    with open(os.path.join(folder, 'index.csv'), 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(['No', 'Serial', 'File'])
        for n, (title, model, url, hint) in enumerate(labels, 1):
            img, dots = label_image(title, model, url, hint)
            name = file_name(n, title)
            img.save(os.path.join(folder, name), dpi=(DPI, DPI))
            w.writerow([n, title, name])
            length += img.width / DPI * 25.4 + 4    # the print script adds about 4mm per label
            if dots < 3:
                print('Dense QR code, check it scans: %s' % title, file=sys.stderr)
    shutil.copy(PRINT_SCRIPT, a.out)
    print('%d labels written to %s, about %.1f m of tape' % (len(labels), a.out, length / 1000), file=sys.stderr)


if __name__ == '__main__':
    main()

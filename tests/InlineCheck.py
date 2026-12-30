"""Independent check for Caller/DrawMap.cs output. Python 3.11 standard library only."""
import re
import sys
from decimal import Decimal
from xml.etree import ElementTree as xml
from zipfile import ZipFile

ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'


def coordinates(address):
    letters, row = re.fullmatch(r'([A-Z]+)([0-9]+)', address).groups()
    col = 0
    for letter in letters:
        col = col * 26 + ord(letter) - 64
    return int(row) - 1, col - 1


def check(file, count):
    if not 1 <= count <= 900:
        raise ValueError('map count')
    seen = set()
    merges = set()
    with ZipFile(file) as archive:
        styles = xml.fromstring(archive.read('xl/styles.xml'))
        fills = styles.find(ns + 'fills')
        borders = styles.find(ns + 'borders')
        formats = {e.get('numFmtId'): e.get('formatCode') for e in styles.find(ns + 'numFmts')}
        definitions = []
        for xf in styles.find(ns + 'cellXfs'):
            fg = fills[int(xf.get('fillId'))].find('.//' + ns + 'fgColor')
            border = borders[int(xf.get('borderId'))]
            thin = all(border.find(ns + edge) is not None and border.find(ns + edge).get('style') == 'thin'
                       for edge in ('left', 'right', 'top', 'bottom'))
            definitions.append((fg.get('rgb') if fg is not None else None,
                                formats.get(xf.get('numFmtId')), thin))
        with archive.open('xl/worksheets/sheet1.xml') as data:
            for _, node in xml.iterparse(data):
                if node.tag == ns + 'row':
                    node.clear()
                elif node.tag == ns + 'mergeCell':
                    a, b = map(coordinates, node.get('ref').split(':'))
                    if a in merges or a[0] % 35 or a[1] % 34 or b != (a[0], a[1] + 30) or a not in seen:
                        raise ValueError(node.get('ref'))
                    merges.add(a)
                elif node.tag == ns + 'c':
                    address = node.get('r')
                    r, c = coordinates(address)
                    m = r // 35 * 3 + c // 34 + 1
                    x, y = c % 34, r % 35 - 1
                    if (r, c) in seen or c >= 99 or m > count:
                        raise ValueError(address)
                    seen.add((r, c))
                    fill, fmt, thin = definitions[int(node.get('s'))]
                    if y == -1:
                        if x or node.find('.//' + ns + 't').text != f'MAP {m:04}' or fill != 'FFADD8E6':
                            raise ValueError(address)
                    else:
                        value = Decimal((17 * m + 7 * x + 13 * y) % 100 - 50) / 10
                        if (abs(x - 15) + abs(y - 15) > 15 or Decimal(node.find(ns + 'v').text) != value
                                or fill != ('FFFFE4E1' if value < 0 else 'FF90EE90') or fmt != '0.0' or not thin):
                            raise ValueError(address)
    if len(seen) != 482 * count or len(merges) != count:
        raise ValueError('missing data')
    print('PASS', count, 'maps,', len(seen), 'cells,', len(merges), 'merges')


if __name__ == '__main__':
    check(sys.argv[1], int(sys.argv[2]))

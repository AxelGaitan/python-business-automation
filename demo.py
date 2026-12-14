"""Generate fictitious source workbooks for the example."""
from pathlib import Path
from openpyxl import Workbook
from ledger import sheet, FIELDS


def generate(folder):
    folder = Path(folder)
    folder.mkdir()
    for k, name in enumerate(['Central', 'North', 'West']):
        rows = [(f'{k+1}-{i:03}', f'2026-04-{i:02}', name,
                 round((7550+((k+3)*i*917)%28000)/100, 2)) for i in range(1, 21)]
        rows.append(rows[k])
        if k < 2:
            rows.append(('X-19', '2026-04-20', name, 185+k))
        rows.append((f'B-{k}', '2026-04-31' if k == 0 else '2026-04-21',
                     name if k != 1 else None, 15 if k != 2 else -1))
        book = Workbook()
        book.remove(book.active)
        sheet(book, 'Sales', FIELDS, rows)
        book.save(folder / (name+'.xlsx'))


if __name__ == '__main__':
    generate('sample')

"""Reconcile flat USD sales exports. Python 3.10+."""
import argparse
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
import tempfile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.pdfgen.canvas import Canvas
from reportlab.lib.colors import HexColor

FIELDS = ('Order ID', 'Date', 'Branch', 'Amount USD')
TRACE = ('Source', 'Row')
ZERO = Decimal('0.00')


def parse(values):
    order, day, branch, raw = values
    if not isinstance(order, str) or not re.fullmatch(r'[A-Za-z0-9_-]{1,48}', order.strip()):
        raise ValueError('Invalid order ID')
    if isinstance(day, datetime):
        day = day.date()
    if not isinstance(day, date):
        try:
            day = datetime.strptime(str(day).strip(), '%Y-%m-%d').date()
        except ValueError:
            raise ValueError('Invalid date') from None
    if not isinstance(branch, str) or not 1 <= len(branch.strip()) <= 40:
        raise ValueError('Invalid branch')
    try:
        amount = Decimal(str(raw))
        if not amount.is_finite() or not 0 < amount <= 999999999 or amount != amount.quantize(Decimal('.01')):
            raise ValueError
    except (InvalidOperation, ValueError):
        raise ValueError('Invalid USD amount') from None
    return order.strip(), day, branch.strip(), amount.quantize(Decimal('.01'))


def reconcile(folder):
    files = sorted(p for p in Path(folder).iterdir()
                   if p.is_file() and p.suffix.lower() == '.xlsx' and not p.name.startswith('~$'))
    if not files:
        raise ValueError('No Excel workbooks found')
    groups, issues, clean = defaultdict(list), [], []
    for path in files:
        book = load_workbook(path, read_only=True, data_only=False)
        try:
            if len(book.worksheets) != 1:
                raise ValueError(f'{path.name}: expected one worksheet')
            rows = book.worksheets[0].iter_rows()
            header = [str(c.value).strip() for c in next(rows, ())]
            if sorted(header) != sorted(FIELDS):
                raise ValueError(f'{path.name}: expected {FIELDS}')
            indices = [header.index(field) for field in FIELDS]
            for number, row in enumerate(rows, 2):
                cells = [row[i] for i in indices]
                values = tuple(c.value for c in cells)
                if all(v is None for v in values):
                    continue
                origin = (path.name, number)
                try:
                    if any(c.data_type in ('f', 'e') for c in cells):
                        raise ValueError('Formula or Excel error')
                    record = parse(values)
                except ValueError as error:
                    issues.append((*values, *origin, str(error)))
                else:
                    groups[record[0]].append((*record, *origin))
        finally:
            book.close()
    for group in groups.values():
        if len({r[:4] for r in group}) > 1:
            issues.extend((*row, 'Conflicting ID') for row in group)
        else:
            clean.append(group[0])
            issues.extend((*row, 'Exact duplicate') for row in group[1:])
    return clean, issues, len(files)


def sheet(book, name, headers, rows):
    ws = book.create_sheet(name)
    for row_index, record in enumerate([headers, *rows], 1):
        ws.append(record)
        for col in range(1, len(headers)+1):
            cell = ws.cell(row_index, col)
            if isinstance(cell.value, str):
                cell.data_type = 's'  # Never turn input text into executable formulas.
            if cell.row == 1:
                cell.fill = PatternFill('solid', fgColor='142A43')
                cell.font = Font(color='FFFFFF', bold=True)
            elif headers[cell.column - 1] == 'Amount USD':
                cell.number_format = '"$"#,##0.00'
            if cell.row > 1 and cell.row % 2 == 0:
                cell.fill = PatternFill('solid', fgColor='EAF5F3')
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 24
    for i, label in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(i)].width = min(55, max(16, len(label)+4,
            max((len(str(r[i-1]))+3 for r in rows), default=0)))
    ws.sheet_view.showGridLines = False


def report(path, clean, issues, count, totals, demo):
    c = Canvas(str(path), pagesize=(640, 800), invariant=1)
    c.setTitle('Sales reconciliation | Python Business Automation')
    navy, teal, gray = '#10263F', '#007669', '#50667B'
    def label(x, y, msg, size=12, color=navy, bold=False, right=False):
        c.setFillColor(HexColor(color))
        face = 'Helvetica-Bold' if bold else 'Helvetica'
        c.setFont(face, size)
        (c.drawRightString if right else c.drawString)(x, y, str(msg))
    def rect(x, y, w, h, color):
        c.setFillColor(HexColor(color))
        c.rect(x, y, w, h, fill=1, stroke=0)
    money = lambda n: f'${n:,.2f}'
    rect(0, 592, 640, 208, navy)
    label(40, 754, 'SALES RECONCILIATION     /     USD', 12, '#85E8CE', True)
    label(600, 754, 'SYNTHETIC DATA' if demo else 'SALES EXPORTS', 10, '#FFFFFF', True, True)
    label(39, 680, money(sum(totals.values(), ZERO)), 40, '#FFFFFF', True)
    label(41, 648, 'Accepted sales', 15, '#FFFFFF')
    if clean:
        days = [r[1] for r in clean]
        label(600, 648, f'{min(days)}   to   {max(days)}', 12, '#FFFFFF', right=True)
    for i, (title, n) in enumerate([('Files', count), ('Rows read', len(clean)+len(issues)),
                                     ('Accepted', len(clean)), ('Excluded', len(issues))]):
        x = 40 + i*146
        label(x, 544, title, 12, gray)
        label(x, 505, n, 25, teal if i == 2 else navy, True)
    label(40, 446, 'Sales by branch', 19, navy, True)
    ranked = sorted(totals.items(), key=lambda item: (-item[1], item[0]))
    if len(ranked) > 5:
        ranked = ranked[:4] + [('Other branches', sum(v for k, v in ranked[4:]))]
    if not ranked:
        label(40, 404, 'No accepted orders. Review the Exceptions sheet.')
    for i, (branch, value) in enumerate(ranked):
        y = 406-i*35
        name = branch.encode('cp1252', 'replace').decode('cp1252')
        if c.stringWidth(name, 'Helvetica', 11) > 138:
            name = name[:15] + '...'
        label(40, y, name, 11)
        rect(190, y, 235, 10, '#E7EEEF')
        rect(190, y, 235*float(value/max(v for _,v in ranked)), 10, teal)
        label(600, y, money(value), 12, navy, True, True)
    rect(40, 100, 560, 125, '#EFF5F5')
    label(55, 196, 'Excluded rows', 14, navy, True)
    reasons = [r[-1] for r in issues]
    dup, conflict = reasons.count('Exact duplicate'), reasons.count('Conflicting ID')
    for i, (title, n) in enumerate([('Exact duplicates',dup),('Conflicting IDs',conflict),
                                     ('Invalid records',len(issues)-dup-conflict)]):
        label(55+178*i, 165, title, 11, gray)
        label(55+178*i, 139, n, 16, navy, True)
    label(40, 76, 'See Exceptions for the source file, row number and reason for each exclusion.', 11, gray)
    label(40, 35, 'PYTHON BUSINESS AUTOMATION    /    AXEL GAITAN', 10, teal, True)
    c.showPage()
    c.save()


def run(source, target, demo=False):
    source, target = Path(source).resolve(), Path(target).resolve()
    if source == target or source in target.parents:
        raise ValueError('Keep output outside the input folder')
    if target.exists():
        raise FileExistsError('Choose a new output directory')
    clean, issues, count = reconcile(source)
    totals = defaultdict(lambda: ZERO)
    for _, _, branch, amount, *_ in clean:
        totals[branch] += amount
    book = Workbook()
    book.remove(book.active)
    sheet(book, 'Branch totals', ('Branch', 'Amount USD'), sorted(totals.items()))
    sheet(book, 'Orders', FIELDS+TRACE, clean)
    sheet(book, 'Exceptions', FIELDS+TRACE+('Reason',), issues)
    target.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=target.parent) as tmp:
        staging = Path(tmp)/'output'
        staging.mkdir()
        book.save(staging/'sales.xlsx')
        report(staging/'summary.pdf', clean, issues, count, totals, demo)
        staging.rename(target)
    print(f'{count} files | {len(clean)} accepted | {len(issues)} excluded | USD {sum(totals.values(), ZERO):,.2f}')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--demo', action='store_true', help='Label the PDF as synthetic')
    args = parser.parse_args()
    run(args.input, args.output, args.demo)

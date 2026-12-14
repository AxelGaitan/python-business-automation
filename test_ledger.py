from pathlib import Path
from decimal import Decimal
from tempfile import TemporaryDirectory
import unittest
from openpyxl import load_workbook, Workbook
from ledger import FIELDS, parse, reconcile, run
from demo import generate


class Checks(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.src = Path(tmp.name)/'src'
        self.dst = Path(tmp.name)/'out'
        self.src.mkdir()
        self.row = ('A1', '2024-02-29', 'East', 10.01)

    def save(self, *rows, name='a.xlsx', headers=FIELDS):
        book = Workbook()
        book.active.append(headers)
        for row in rows:
            book.active.append(row)
        book.save(self.src/name)

    def test_cross_file_duplicate(self):
        self.save(self.row)
        self.save(self.row, name='b.xlsx')
        good, bad, _ = reconcile(self.src)
        self.assertEqual(len(good), 1)
        self.assertEqual(bad[0][-3:], ('b.xlsx', 2, 'Exact duplicate'))

    def test_conflicting_group(self):
        self.save(self.row, self.row, (*self.row[:3], 29))
        good, bad, _ = reconcile(self.src)
        self.assertFalse(good)
        self.assertEqual([r[-1] for r in bad], ['Conflicting ID']*3)

    def test_invalid_money(self):
        for value in (0, None, 'NaN', 'Inf', -1, 1.001, '1,500'):
            with self.assertRaises(ValueError):
                parse((*self.row[:3], value))

    def test_column_order(self):
        self.save(self.row[::-1], headers=FIELDS[::-1])
        self.assertEqual(reconcile(self.src)[0][0][3], Decimal('10.01'))

    def test_formula_quarantined_as_text(self):
        self.save((*self.row[:3], '=2+2'))
        run(self.src,self.dst)
        book = load_workbook(self.dst/'sales.xlsx')
        cell = book['Exceptions']['D2']
        self.assertEqual((cell.data_type, cell.value), ('s','=2+2'))
        self.assertEqual(book['Orders'].max_row,1)

    def test_schema(self):
        self.save(headers=('Wrong',))
        with self.assertRaises(ValueError):
            run(self.src, self.dst)
        self.assertFalse(self.dst.exists())

    def test_empty_folder(self):
        with self.assertRaises(ValueError):
            reconcile(self.src)

    def test_existing_output(self):
        self.dst.mkdir()
        with self.assertRaises(FileExistsError):
            run(self.src,self.dst)

    def test_output_in_input(self):
        with self.assertRaises(ValueError):
            run(self.src,self.src/'out')

    def test_end_to_end(self):
        generate(self.dst)
        out = self.dst.parent/'result'
        run(self.dst, out, True)
        book = load_workbook(out/'sales.xlsx')
        orders = list(book['Orders'].values)[1:]
        issues = list(book['Exceptions'].values)[1:]
        self.assertEqual((len(orders), len(issues)), (60,8))
        self.assertEqual(len(set(row[0] for row in orders)),60)
        self.assertEqual(len(set(row[4:6] for row in orders+issues)),68)
        self.assertEqual(sum(Decimal(str(row[3])) for row in orders),sum(Decimal(str(row[1])) for row in list(book['Branch totals'].values)[1:]))
        self.assertTrue((out/'summary.pdf').read_bytes().startswith(b'%PDF'))

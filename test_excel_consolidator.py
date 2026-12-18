import json
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import load_workbook
from excel_consolidator import consolidate, demo


class ConsolidationTests(unittest.TestCase):
    def setUp(self):
        self.tmp = TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name) / "demo"
        self.assertEqual(demo(self.root)["Active"], 42)
        self.source = self.root / "sources" / "branch-1.xlsx"
        self.v1 = self.root / "master-v1.xlsx"
        self.v2 = self.root / "master-v2.xlsx"

    def refresh(self, output=None, previous=None):
        return consolidate(self.root/"sources", self.root/"manifest.json",
                           output or self.v2, previous or self.v1)

    def edit(self, path, sheet, fn):
        book = load_workbook(path)
        try:
            fn(book[sheet])
            book.save(path)
        finally:
            book.close()

    def records(self, path, sheet="Master"):
        book = load_workbook(path)
        try:
            return {r[0]: r for r in list(book[sheet].values)[1:]}
        finally:
            book.close()

    def test_seven_files_fourteen_sheets(self):
        self.assertEqual(len(list((self.root/"sources").glob("*.xlsx"))), 7)
        self.assertEqual(len(self.records(self.v1)), 42)

    def test_reordered_rows_and_manual_values(self):
        self.edit(self.v1, "Master", lambda s: (s.cell(2,4,"09:00"), s.cell(2,5,"North")))
        def reorder(s):
            rows = list(s.values)[1:]
            s.delete_rows(2, len(rows))
            for r in reversed(rows):
                s.append(r)
        self.edit(self.source, "Team 1", reorder)
        self.refresh()
        self.assertEqual(self.records(self.v2)["E-111"][3:5], ("09:00","North"))

    def test_archive_and_restore(self):
        self.edit(self.v1, "Master", lambda s: s.cell(2,6,"Keep me"))
        self.edit(self.source, "Team 1", lambda s: s.delete_rows(2))
        self.assertEqual(self.refresh()["Archived"], 1)
        self.assertEqual(self.records(self.v2,"Archived")["E-111"][5], "Keep me")
        self.edit(self.source, "Team 1", lambda s: s.append(("Updated","E-111","Branch 1")))
        v3 = self.root/"master-v3.xlsx"
        self.refresh(v3,self.v2)
        self.assertEqual(self.records(v3)["E-111"][1:6], ("Updated","Branch 1",None,None,"Keep me"))
        self.assertEqual(self.records(v3,"Archived"), {})

    def test_duplicate_fails_without_output(self):
        self.edit(self.source,"Team 1",lambda s:s.append(("Another","E-111","Branch 1")))
        with self.assertRaisesRegex(ValueError,"Duplicate"):
            self.refresh()
        self.assertFalse(self.v2.exists())
        self.assertEqual(len(self.records(self.v1)),42)

    def test_formula_rejected(self):
        self.edit(self.source,"Team 1",lambda s:s.cell(2,1,"=1+1"))
        with self.assertRaisesRegex(ValueError,"formula"):
            self.refresh()
        self.assertFalse(self.v2.exists())

    def test_missing_header(self):
        self.edit(self.source,"Team 1",lambda s:s.cell(1,1,"Wrong"))
        with self.assertRaisesRegex(ValueError,"header"):
            self.refresh()

    def test_text_id_not_numeric(self):
        self.edit(self.source,"Team 1",lambda s:s.cell(2,2,111))
        with self.assertRaisesRegex(ValueError,"record ID"):
            self.refresh()

    def test_missing_source(self):
        self.source.unlink()
        with self.assertRaises(OSError):
            self.refresh()
        self.assertFalse(self.v2.exists())

    def test_previous_duplicate(self):
        self.edit(self.v1,"Archived",lambda s:s.append(self.records(self.v1)["E-111"]))
        with self.assertRaisesRegex(ValueError,"Duplicate previous"):
            self.refresh()

    def test_output_protection(self):
        self.v2.write_bytes(b"keep")
        with self.assertRaises(FileExistsError):
            self.refresh()
        self.assertEqual(self.v2.read_bytes(),b"keep")
        with self.assertRaises(ValueError):
            self.refresh(self.root/"sources"/"unsafe.xlsx")

    def test_source_formula_like_text_remains_text(self):
        def literal(s):
            cell = s.cell(2,1,"=literal")
            cell.data_type = "s"
        self.edit(self.source,"Team 1",literal)
        self.refresh()
        book = load_workbook(self.v2)
        try:
            self.assertEqual(book["Master"]["B2"].value,"=literal")
            self.assertEqual(book["Master"]["B2"].data_type,"s")
        finally:
            book.close()


if __name__ == "__main__":
    unittest.main()

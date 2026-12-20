from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from openpyxl import Workbook, load_workbook

from adapters.declarative import adapt
from core.schema import AuditError
from core.v2.boundary import digest
from core.v2.demo import setup
from core.v2.injector import DETAIL, HEADERS, MONTHLY, SUMMARY, datasets, inject
from core.v2.model import preflight


class DataSheetTest(TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(TemporaryDirectory())).resolve()
        imported = adapt(*setup(self.root))
        ledger, gates = preflight(imported, True)
        self.assertFalse(any(g.failed for g in gates))
        self.data = datasets(ledger, imported.lines, list(ledger.current.roots), True)
        self.checks = {("导引表", "B3"): 150, ("导引表", "B4"): -150, ("导引表", "B5"): 0}

    def master(self, formula="='_AF_科目汇总'!I2", wrong_header=False):
        book = Workbook()
        s = book.active
        s.title = "导引表"
        s.merge_cells("A1:B1")
        s["A1"] = "合成演示"
        s.append(["项目", "期末未审数"])
        s.append(["合成甲", formula])
        s.append(["合成乙", "='_AF_科目汇总'!I3"])
        s.append(["合计", "=SUM(B3:B4)"])
        book.create_sheet("人工程序表").sheet_state = "hidden"
        source = book.create_sheet(SUMMARY)
        source.append(["已有人工页"] if wrong_header else HEADERS[SUMMARY])
        source["A9"] = "旧值"
        out = BytesIO()
        book.save(out)
        book.close()
        return out.getvalue()

    def test_original_pages_and_existing_data_refresh(self):
        blob = self.master()
        result = inject(blob, digest(blob), self.data, self.checks, self.root)
        book = load_workbook(result, data_only=True)
        self.assertEqual(book["导引表"]["B3"].value, 150)
        self.assertEqual(book["导引表"]["B5"].value, 0)
        self.assertIn("A1:B1", book["导引表"].merged_cells)
        self.assertEqual(book["人工程序表"].sheet_state, "hidden")
        self.assertEqual(book[SUMMARY].max_row, 3)
        self.assertEqual(book[DETAIL]["I2"].value, "TB 2")
        self.assertEqual(book[MONTHLY]["E2"].value, 50)
        book.close()

    def test_refuse_wrong_cache_foreign_sheet_and_complex_formulas(self):
        for blob in (self.master("='_AF_科目汇总'!I3"), self.master(wrong_header=True),
                     self.master("=SUMIFS('_AF_科目汇总'!I:I,'_AF_科目汇总'!A:A,A3)")):
            with self.assertRaises(AuditError):
                inject(blob, digest(blob), self.data, self.checks, self.root)
        with self.assertRaises(AuditError):
            inject(self.master(), "wrong", self.data, self.checks, self.root)

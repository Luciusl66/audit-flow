from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from openpyxl import Workbook, load_workbook

from adapters.declarative import adapt
from core.schema import AuditError
from core.v2.boundary import digest
from core.v2.demo import setup
from core.v2.model import preflight, paper
from core.v2.slot_writer import stage_slots


class SlotTest(TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(TemporaryDirectory())).resolve()
        imported = adapt(*setup(self.root))
        ledger, gates = preflight(imported, True)
        self.assertFalse(any(g.failed for g in gates))
        self.rows = {k: tuple(paper(ledger, imported.lines, k, list(ledger.current.roots))) for k in ("summary", "detail")}
        self.spec = dict(sheet="明细表", dataset="detail", start_row=2, template_end_row=2, total_row=3,
                         allow_insert=True, columns={"code": "A", "debit": "B"}, protected_formula_cols=["C"],
                         verify_totals={"B": "debit", "C": "closing"})
        self.config = dict(mode="slots", bindings=[self.spec],
                           verify_cells=[dict(sheet="导引表", cell="C1", expected="summary.closing")])

    def source(self, guide="='明细表'!$C$3", model="='独立来源'!B2"):
        book = Workbook()
        book.active.title = "明细表"
        book.active.append(["代码", "借方", "余额"])
        book.active.append([None, None, model])
        book.active.append(["合计", "=SUM(B2:B2)", "=SUM(C2:C2)"])
        book.create_sheet("导引表")["C1"] = guide
        source = book.create_sheet("独立来源")
        source["B2"], source["B3"] = 150, -150
        out = BytesIO()
        book.save(out)
        book.close()
        return out.getvalue()

    def stage(self, blob):
        return stage_slots(blob, digest(blob), self.config, self.rows, self.root)

    def test_expand_clone_and_move_cross_sheet_references(self):
        path = self.stage(self.source())
        book = load_workbook(path)
        self.assertEqual(book["导引表"]["C1"].value, "='明细表'!$C$4")
        self.assertEqual(book.active["C3"].value, "='独立来源'!B3")
        self.assertEqual(book.active["C4"].value, "=SUM(C2:C3)")
        book.close()
        book = load_workbook(path, data_only=True)
        self.assertEqual(book.active["B4"].value, 50)
        self.assertEqual(book["导引表"]["C1"].value, 0)
        book.close()

    def test_protected_formula_missing_moved_wrong_or_insertion_denied(self):
        for blob in (self.source(model=None), self.source(model="='独立来源'!B3"), self.source(guide="='明细表'!B3")):
            with self.assertRaises(AuditError):
                self.stage(blob)
        self.spec["allow_insert"] = False
        with self.assertRaises(AuditError):
            self.stage(self.source())

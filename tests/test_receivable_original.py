from dataclasses import replace
from decimal import Decimal
from pathlib import Path
import unittest

from adapters.demo_kingdee import Adapter
from core.accounts import Ledger
from core.blueprint import load_blueprints
from core.fillers import make_filler
from core.legacy_xls import LegacyXlsWriter, RowInsertion
from core.pipeline.subjects import select_subjects


MOCK = Path(__file__).resolve().parents[1] / "data" / "mock"


class OriginalReceivableTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.blueprints = load_blueprints()
        cls.data = Adapter().transform(MOCK / "ar_4220_tb.csv", MOCK / "ar_4220_gl.csv")

    def plan(self, data):
        ledger = Ledger(data)
        selected, _, _ = select_subjects("4220", self.blueprints, ledger)
        blueprint, scopes = selected["4220"]
        writer = LegacyXlsWriter(blueprint, MOCK, 1)
        return make_filler(writer, ledger, scopes).populate(), writer

    def test_explicit_template_keeps_other_entry_points_and_extends_only_detail(self):
        ledger = Ledger(self.data)
        self.assertIn("1122", select_subjects("1122", self.blueprints, ledger)[0])
        self.assertNotIn("4220", select_subjects("ALL", self.blueprints, ledger)[0])
        layout, writer = self.plan(self.data)
        self.assertFalse(layout.issues)
        self.assertEqual(writer.insertion, RowInsertion("明细表", 28, 3))
        self.assertEqual(layout.comparison, (("导引表", "C15"), ("明细表", "J32"), Decimal("3015")))
        self.assertEqual(writer.writes["明细表", "B10"], "0001")
        self.assertEqual(writer.writes["明细表", "G10"], 60)
        self.assertEqual(writer.writes["明细表", "H10"], 47)
        self.assertNotIn(("明细表", "G9"), writer.writes)
        self.assertNotIn(("明细表", "E10"), writer.writes)
        self.assertEqual(writer.insertion.formula("明细表", "=SUM(J9:J28)"), "=SUM(J9:J31)")
        self.assertEqual(writer.insertion.formula("明细表", "=工作表目录!F3"), "=工作表目录!F3")

    def test_no_aging_proves_booked_total_without_writing_age_or_customer_code(self):
        layout, writer = self.plan(replace(self.data, receivable_evidence=None))
        self.assertFalse(layout.issues)
        self.assertIsNone(layout.comparison[0])
        self.assertEqual(layout.comparison[-1], Decimal("3015"))
        self.assertNotIn(("明细表", "B10"), writer.writes)
        self.assertNotIn(("明细表", "N10"), writer.writes)
        self.assertFalse(any(sheet == "导引表" for sheet, _ in writer.writes))
        self.assertTrue(any("账龄依据" in warning for _, warning in layout.warnings))

    def test_aging_evidence_must_reconcile_to_the_same_source_row(self):
        line = min(self.data.receivable_evidence)
        evidence = self.data.receivable_evidence[line]
        wrong = replace(evidence, opening=(evidence.opening[0] + Decimal("0.01"), *evidence.opening[1:]))
        layout, _ = self.plan(replace(self.data, receivable_evidence=self.data.receivable_evidence | {line: wrong}))
        self.assertIn(("标准科目余额表!A4", "来源账龄分档的合计与同一余额表行不一致。", Decimal("0.01")), layout.issues)

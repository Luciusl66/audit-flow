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
from core.schema import AuditError


MOCK = Path(__file__).resolve().parents[1] / "data" / "mock"


class PrepaymentsTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.blueprints = load_blueprints()
        cls.data = Adapter().transform(MOCK / "prepay_4250_tb.csv", MOCK / "prepay_4250_gl.csv")

    def plan(self, data):
        ledger = Ledger(data)
        selected, owners, _ = select_subjects("4250", self.blueprints, ledger)
        self.assertEqual(owners, {"1123": "1123"})
        blueprint, codes = selected["1123"]
        writer = LegacyXlsWriter(blueprint, MOCK, 1)
        return make_filler(writer, ledger, codes).populate(), writer

    def test_four_buckets_and_expanded_totals(self):
        layout, writer = self.plan(self.data)
        self.assertFalse(layout.issues)
        self.assertEqual(layout.comparison, (("导引表", "C13"), ("明细表", "I31"), Decimal("3000")))
        self.assertEqual(writer.insertion, RowInsertion("明细表", 28, 2))
        self.assertEqual([writer.writes["明细表", f"{col}9"] for col in "BCEFGH"],
                         ["0001", "合成供应商01", "材料款", 20, 42, 2])
        self.assertEqual([writer.writes["明细表", f"{col}9"] for col in "MNOP"], [40, 20, 0, 0])
        self.assertEqual([writer.writes["导引表", f"C{row}"] for row in range(16, 20)], [8, 10, 10, 20])
        self.assertEqual([source[6] for source in layout.sources].count(9), 2)
        self.assertEqual(set(name for name, address in writer.writes), {"明细表", "导引表"})
        for cell in ("D9", "I9", "J9", "K9", "L9", "Q9", "R9", "S9", "T9", "I31"):
            with self.assertRaises(AuditError):
                writer.inputs(writer.blueprint.role("detail"), int(cell[1:]), ord(cell[0]) - 64, (0,))
        self.assertEqual(writer.insertion.formula("明细表", "=SUMIF($D$9:$D$28,$A$30,I9:I28)"),
                         "=SUMIF($D$9:$D$30,$A$32,I9:I30)")

    def test_missing_or_partial_evidence_keeps_unproven_inputs_blank(self):
        evidence = self.data.prepayment_evidence
        data = replace(self.data, prepayment_evidence=None, receivable_evidence=evidence)
        layout, writer = self.plan(data)
        self.assertIsNone(layout.comparison[0])
        self.assertFalse(any(name == "导引表" for name, address in writer.writes))
        self.assertEqual(writer.writes["明细表", "C9"], "合成供应商01")
        for col in "BEMNOP":
            self.assertNotIn(("明细表", col + "9"), writer.writes)
        self.assertTrue(any("账龄依据" in message for _, message in layout.warnings))
        partial = evidence | {4: replace(evidence[4], closing=None)}
        layout, writer = self.plan(replace(self.data, prepayment_evidence=partial))
        self.assertIsNone(layout.comparison[0])
        self.assertIn(("导引表", "B9"), writer.writes)
        self.assertNotIn(("导引表", "C9"), writer.writes)
        self.assertNotIn(("明细表", "M9"), writer.writes)
        self.assertIn(("明细表", "M10"), writer.writes)

    def test_one_cent_mismatch_is_an_issue_even_when_overall_balance_agrees(self):
        evidence = self.data.prepayment_evidence
        broken = replace(evidence[4], closing=(*evidence[4].closing[:3], Decimal("0.01")))
        layout, _ = self.plan(replace(self.data, prepayment_evidence=evidence | {4: broken}))
        self.assertEqual(layout.issues[0][0], "标准科目余额表!A4")
        self.assertEqual(layout.issues[0][2], Decimal("0.01"))

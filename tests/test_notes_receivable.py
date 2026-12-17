from dataclasses import replace
from decimal import Decimal
from pathlib import Path
import unittest

from adapters.demo_kingdee import Adapter
from core.accounts import Ledger
from core.blueprint import load_blueprints
from core.fillers import make_filler
from core.legacy_xls import LegacyXlsWriter, WorkbookSnapshot, verify_snapshot
from core.pipeline.subjects import select_subjects
from core.schema import ZERO


MOCK = Path(__file__).resolve().parents[1] / "data" / "mock"


class NotesReceivableTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.blueprints = load_blueprints()
        cls.data = Adapter().transform(MOCK / "notes_4200_tb.csv", MOCK / "notes_4200_gl.csv")

    def plan(self, data, pairs=None):
        ledger = Ledger(data)
        subjects, _, _ = select_subjects("4200", self.blueprints, ledger, pairs)
        blueprint, codes = subjects["1121"]
        writer = LegacyXlsWriter(blueprint, MOCK, 5)
        layout = make_filler(writer, ledger, codes).populate()
        return layout, writer.writes

    def test_class_totals_exclude_duplicate_summary_and_keep_both_signs(self):
        layout, writes = self.plan(self.data)
        self.assertEqual(len(layout.sources), 5)
        self.assertFalse(layout.issues)
        self.assertEqual(writes["导引表", "C9"], 1150)
        self.assertEqual(writes["导引表", "C14"], 37)
        self.assertEqual(writes["明细表", "B15"], -30)
        self.assertEqual(writes["明细表", "C20"], 255)
        self.assertEqual(writes["明细表", "D20"], 112)
        self.assertNotIn(("明细表", "E22"), writes)
        self.assertEqual(layout.comparison[-1], Decimal("1720"))

    def test_nonzero_unclassified_source_is_reported_and_omitted(self):
        data = replace(self.data, tb=tuple(replace(row, account_name="自定义明细")
                                          if row.account_code == "1121.02" else row for row in self.data.tb))
        layout, writes = self.plan(data)
        self.assertTrue(any("票据类别缺失" in message for _, message, _ in layout.issues))
        self.assertNotIn(("明细表", "B11"), writes)
        self.assertNotIn(("明细表", "B21"), writes)

    def test_missing_provision_stays_blank_until_exclusive_pair_is_confirmed(self):
        def separate(row):
            if row.account_code == "1121":
                return replace(row, open_credit=ZERO, period_debit=Decimal(400), period_credit=Decimal(180),
                               close_credit=ZERO)
            return replace(row, account_code=row.account_code.replace("1121.03", "1231", 1), level=row.level - 1) \
                if row.account_code.startswith("1121.03") else row

        data = replace(self.data, tb=tuple(map(separate, self.data.tb)),
                       gl=tuple(replace(row, account_code=row.account_code.replace("1121.03", "1231", 1))
                                for row in self.data.gl))
        layout, writes = self.plan(data, {"1231": ("1121", "1122")})
        self.assertFalse(layout.issues)
        self.assertTrue(any("未取得" in message for _, message in layout.warnings))
        self.assertNotIn(("导引表", "B14"), writes)
        self.assertNotIn(("明细表", "B20"), writes)
        layout, writes = self.plan(data, {"1231": ("1121",)})
        self.assertFalse(layout.issues)
        self.assertEqual(writes["导引表", "C14"], 37)

    def test_reopened_snapshot_rejects_replaced_formulas_and_out_of_scope_edits(self):
        input_cell, formula, elsewhere = ("明细表", "B10"), ("明细表", "E10"), ("程序表", "A15")
        baseline = WorkbookSnapshot((), {formula: 0, elsewhere: "原值"}, {formula: "=B10+C10-D10"})
        writes = {input_cell: 4}
        saved = WorkbookSnapshot((), baseline.cells | writes | {formula: 4}, baseline.formulas)
        verify_snapshot(baseline, saved, writes)
        with self.assertRaisesRegex(ValueError, "formulas"):
            verify_snapshot(baseline, replace(saved, formulas={}), writes)
        with self.assertRaisesRegex(ValueError, "outside approved"):
            verify_snapshot(baseline, replace(saved, cells=saved.cells | {elsewhere: "误改"}), writes)

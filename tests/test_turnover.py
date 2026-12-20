"""Synthetic coverage for shared GL controls and receivable movement checks."""

from dataclasses import replace
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest

from adapters.base_adapter import BaseAdapter, gl_source_totals
from adapters.demo_kingdee import Adapter
from tests.blueprint_fixtures import SyntheticBlueprintCase
from core.accounts import Ledger, amount_sides
from core.blueprint import load_blueprints
from core.excel_writer import ExcelWriter
from core.fill_workpaper import select_coverage
from core.fillers import make_filler
from core.pipeline.subjects import plan_subjects
from core.recalc import Cache, Calculation
from core.reconcile import Gate, check_subject
from core.schema import AuditError, GL_SHEET, ZERO
from core.validation import check_gl_conservation, receivable_issues, turnover_issues

MOCK = Path(__file__).resolve().parents[1] / "data" / "mock"
OUTPUT = MOCK.parent / "output"
CENT = Decimal("0.01")


class TurnoverTest(SyntheticBlueprintCase):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.gl = MOCK / "demo_gl.csv"
        cls.data = Adapter().transform(MOCK / "demo_tb.xlsx", cls.gl)

    def test_demo_inputs_reconcile_at_all_available_levels(self):
        for sample in ("demo", "mock"):
            with self.subTest(sample=sample):
                gl = MOCK / f"{sample}_gl.csv"
                data = Adapter().transform(MOCK / f"{sample}_tb.xlsx", gl)
                ledger = Ledger(data)
                self.assertEqual(tuple(turnover_issues(ledger, ledger.current.roots)), ())
                self.assertEqual(tuple(receivable_issues(data, select_coverage(data, "1122"))), ())
                gate = Gate("1", "TB")
                check_gl_conservation(gate, data, gl_source_totals(gl, Adapter()))
                self.assertEqual(gate.findings, [])

    def test_gl_conservation_catches_both_sides_and_dropped_rows(self):
        source = gl_source_totals(self.gl, Adapter())
        first, *rest = self.data.gl
        changed = replace(first, debit=first.debit + CENT, credit=first.credit + CENT)
        gate = Gate("1", "TB")
        check_gl_conservation(gate, replace(self.data, gl=(changed, *rest)), source)
        self.assertEqual([(p, d) for p, _, d, _ in gate.findings],
                         [(f"{GL_SHEET} / debit", CENT), (f"{GL_SHEET} / credit", CENT)])
        gate = Gate("1", "TB")
        check_gl_conservation(gate, replace(self.data, gl=tuple(rest)), source)
        self.assertIn("行数差：-1", gate.findings[0][1])

    def test_legacy_adapter_warns_but_incomplete_mapping_fails(self):
        class Legacy(BaseAdapter):
            def transform(self, tb_path, gl_path):
                raise AssertionError("The source check must not use transformed data")

        legacy = Legacy()
        gate = Gate("1", "TB")
        check_gl_conservation(gate, self.data, gl_source_totals(self.gl, legacy))
        self.assertEqual((gate.status, gate.warnings), ("PASS", 1))
        self.assertIn("gl_columns", gate.findings[0][1])
        legacy.gl_columns = {"debit": "借方金额"}
        with self.assertRaisesRegex(AuditError, "借贷两列"):
            gl_source_totals(self.gl, legacy)

    def test_gl_controls_use_source_blank_amount_policy_and_count_zero_rows(self):
        adapter = Adapter()
        with TemporaryDirectory(dir=OUTPUT) as folder:
            path = Path(folder) / "gl.csv"
            path.write_text("借方金额,贷方金额\n0,0\n,0.01\n(0.01),\n", encoding="utf-8")
            self.assertEqual(gl_source_totals(path, adapter), (3, {"debit": -CENT, "credit": CENT}))
            adapter.blank_gl_amounts_are_zero = False
            with self.assertRaisesRegex(AuditError, "第 3 行的 debit"):
                gl_source_totals(path, adapter)

    def test_empty_gl_requires_zero_turnover_for_selected_scope_only(self):
        ledger = Ledger(replace(self.data, gl=()))
        self.assertEqual(tuple(turnover_issues(ledger, ("4001",))), ())
        errors = tuple(turnover_issues(ledger, ("1122",)))
        self.assertTrue(errors)
        self.assertTrue(all(position.startswith("标准序时账 / 1122") for position, _, _ in errors))
        self.assertEqual(sum(position == "标准序时账 / 1122" for position, _, _ in errors), 2)

    def test_receivables_detect_offsetting_debit_credit_on_both_paths(self):
        coverage = select_coverage(self.data, "1122")
        target = coverage.detail_rows[0] - 2
        detail = self.data.tb[target]
        altered = replace(detail, period_debit=detail.period_debit + CENT, period_credit=detail.period_credit + CENT)
        rows = list(self.data.tb)
        rows[target] = altered
        changed = replace(self.data, tb=tuple(rows))
        planned, _, _, _ = plan_subjects(SimpleNamespace(subjects=None), Ledger(changed), "1122")
        self.assertEqual([d for _, _, d in planned[0].legacy.grain_issues], [-CENT, -CENT, CENT, CENT])
        rows[target] = replace(detail, open_credit=detail.open_credit + CENT)
        self.assertEqual([d for _, _, d in receivable_issues(replace(self.data, tb=tuple(rows)), coverage)], [-CENT])
        with TemporaryDirectory(dir=OUTPUT) as folder:
            with ExcelWriter("openpyxl", load_blueprints()["1122"], Path(folder), 10) as writer:
                layout = make_filler(writer, Ledger(changed), ("1122",)).populate()
        # Model a successful recalculation with only the two detail totals differing.
        caches = {check.position: Cache("str" if isinstance(check.expected, str) else "n", str(check.expected))
                  for check in layout.checks}
        sheet, total = layout.comparison[1]
        sides = amount_sides(changed.tb, coverage.detail_rows, "period_debit", "period_credit")
        for column, side in zip("DE", sides, strict=True):
            caches[sheet, column + total[1:]] = Cache("n", str(side))
        cross, _ = check_subject(layout, Calculation("mock", caches, ()))
        self.assertEqual([d for _, _, d, _ in cross.findings], [-CENT, -CENT, CENT, CENT])

    def test_batch_receivables_compare_gl_sides_even_if_net_is_unchanged(self):
        first, *rest = self.data.gl
        changed = replace(first, debit=first.debit + CENT, credit=first.credit + CENT)
        ledger = Ledger(replace(self.data, gl=(changed, *rest)))
        with TemporaryDirectory(dir=OUTPUT) as folder:
            with ExcelWriter("openpyxl", load_blueprints()["1122"], Path(folder), 10) as writer:
                layout = make_filler(writer, ledger, ("1122",)).populate()
                self.assertEqual([(pos, diff) for pos, _, diff in layout.issues],
                                 [("标准序时账 / 1122", CENT)] * 2 + [("标准序时账 / 1122.01", CENT)] * 2
                                 + [("标准序时账 / 1122.01 / 辅助明细 TB 5", CENT)] * 2)
        self.assertEqual(tuple(turnover_issues(ledger, ("1002", "6001"))), ())

    def test_offsetting_auxiliary_movements_cannot_cancel_across_parties_or_sides(self):
        # Shift one cent on both sides. Both the parent totals and each party's net still agree.
        shifts = {"模拟甲公司": CENT, "模拟乙公司": -CENT}
        rows = tuple(replace(row, period_debit=row.period_debit + shifts[row.aux_name],
                             period_credit=row.period_credit + shifts[row.aux_name])
                     if row.account_code == "1122.01" and row.aux_name in shifts else row for row in self.data.tb)
        changed = replace(self.data, tb=rows)
        issues = list(turnover_issues(Ledger(changed), ("1122",)))
        self.assertEqual(len(issues), 4)
        self.assertEqual(sorted(diff for _, _, diff in issues), [-CENT, -CENT, CENT, CENT])
        self.assertTrue(all("辅助明细 TB" in pos for pos, _, _ in issues))
        self.assertEqual(sum("借方" in msg for _, msg, _ in issues), 2)
        self.assertEqual(sum("贷方" in msg for _, msg, _ in issues), 2)

    def test_gl_more_detailed_than_tb_compares_to_nearest_account(self):
        rows = tuple(replace(row, account_code=row.account_code + ".X") if row.account_code.startswith("1122.")
                     else row for row in self.data.gl)
        ledger = Ledger(replace(self.data, gl=rows))
        self.assertEqual(tuple(turnover_issues(ledger, ("1122",))), ())

    def test_zero_net_at_parent_does_not_hide_mixed_gl_grain(self):
        zero = replace(self.data.gl[0], account_code="1122", debit=ZERO, credit=ZERO)
        no_activity = replace(self.data, gl=(*self.data.gl, zero))
        self.assertEqual(tuple(turnover_issues(Ledger(no_activity), ("1122",))), ())
        mixed = replace(self.data, gl=(*self.data.gl, replace(zero, debit=CENT), replace(zero, debit=-CENT)))
        issue, auxiliary = turnover_issues(Ledger(mixed), ("1122",))
        self.assertIn("GL 同时存在本科目及下级发生额", issue[1])
        self.assertIn("缺少对应辅助明细", auxiliary[1])

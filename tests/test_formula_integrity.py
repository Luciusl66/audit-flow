from contextlib import closing
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from adapters.demo_kingdee import Adapter
from tests.blueprint_fixtures import SyntheticBlueprintCase
from core.blueprint import load_blueprint, load_blueprints
from core.cas_checker import write_cas_sheet
from core.excel_writer import ExcelWriter, finish_openpyxl, verify_saved_workbook
from core.fill_workpaper import DETAIL, OpenpyxlWriter, select_coverage
from core.recalc import Cache, Calculation, formulas, read_caches, write_caches
from core.reconcile import Gate, write_report
from core.schema import AuditError, TB_AMOUNT_FIELDS, ZERO

TESTS = Path(__file__).resolve().parent
MOCK = TESTS.parent / "data" / "mock"


class PlannedFormulaTest(SyntheticBlueprintCase):
    def native_apply(self, planned, saved):
        blueprint = load_blueprints()["1122"]
        summary = blueprint.role("summary")

        def worker(operation, source, payload, target, timeout):
            self.assertEqual(operation, "apply_plan")
            with closing(load_workbook(source)) as book:
                book[summary.name]["J6"] = saved
                book.save(target)

        with (TemporaryDirectory(dir=TESTS) as directory, patch("core.excel_writer.require_excel_writer"),
              patch("core.excel_writer.run_excel_writer", side_effect=worker),
              ExcelWriter("xlwings", blueprint, Path(directory), 5) as writer):
            writer.grid(summary, 6, 10, [(planned,)], (0,))
            return writer.apply()[summary.name, "J6"]

    def test_batch_rejects_different_formula_even_with_same_value(self):
        with self.assertRaisesRegex(AuditError, "动态公式与底稿写入计划不一致"):
            self.native_apply("=1+1", "=1*2")

    def test_batch_accepts_office_quoting_and_casing_but_preserves_string_literals(self):
        self.assertEqual(self.native_apply("=sum('Raw_TB'!G2:G4)", "=SUM(Raw_TB!G2:G4)"), "=SUM(Raw_TB!G2:G4)")
        with self.assertRaisesRegex(AuditError, "动态公式与底稿写入计划不一致"):
            self.native_apply('=EXACT("A","A")', '=EXACT("a","A")')

    def test_legacy_openpyxl_rejects_detail_changes_during_report_attachment(self):
        data = Adapter().transform(MOCK / "demo_tb.xlsx", MOCK / "demo_gl.csv")
        coverage = select_coverage(data, Adapter.ar_account)
        with (TemporaryDirectory(dir=TESTS) as directory,
              closing(OpenpyxlWriter(load_blueprint(), Path(directory), 5)) as writer):
            writer.populate(data, coverage, Adapter.ar_account)
            calculation = Calculation("unavailable", {}, ())
            controls = dict.fromkeys(TB_AMOUNT_FIELDS, (ZERO, ZERO, ZERO))
            write_report(writer.book, tuple(Gate("校验", "") for _ in range(5)), controls,
                         (None, None, None), calculation)
            write_cas_sheet(writer.book, {}, ())
            writer.book[DETAIL]["F6"] = "=0"
            with self.assertRaisesRegex(AuditError, "公式位置或内容"):
                writer.finish(calculation)


class SavedWorkbookTest(unittest.TestCase):
    def setUp(self):
        self.path = Path(self.enterContext(TemporaryDirectory(dir=TESTS))) / "stage.xlsx"
        self.book = self.enterContext(closing(Workbook()))
        sheet = self.book.active
        sheet.title = "Summary"
        sheet["A1"], sheet["A2"] = "=1+1", '=IF(A1=2,"",A1)'
        self.book.create_sheet("Raw")
        self.expected = formulas(self.book)
        self.caches = {("Summary", "A1"): Cache("n", "2"), ("Summary", "A2"): Cache("str", "")}

    def test_final_cache_loss_or_change_is_rejected(self):
        def wrong_caches(source, target, caches):
            write_caches(source, target, {("Summary", "A1"): Cache("n", "3")})

        with (patch("core.excel_writer.write_caches", side_effect=wrong_caches),
              self.assertRaisesRegex(AuditError, "公式缓存与重算结果不一致")):
            finish_openpyxl(self.book, self.path, self.expected, self.caches)

    def test_review_file_preserves_exact_available_cache_set(self):
        for caches in ({}, {("Summary", "A2"): Cache("str", "")}, self.caches):
            with self.subTest(caches=caches):
                final = finish_openpyxl(self.book, self.path, self.expected, caches)
                self.assertEqual(read_caches(final, self.expected), caches)

    def test_rejects_missing_or_extra_formulas_even_without_caches(self):
        for sheet, address, value in (("Summary", "A1", 2), ("Summary", "A3", "=1"), ("Raw", "A1", "=1")):
            with self.subTest(sheet=sheet, address=address):
                cell = self.book[sheet][address]
                original = cell.value
                cell.value = value
                self.book.save(self.path)
                cell.value = original
                with self.assertRaisesRegex(AuditError, "公式位置或内容"):
                    verify_saved_workbook(self.path, self.expected, {})

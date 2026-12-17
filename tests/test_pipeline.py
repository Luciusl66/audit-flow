"""Integration checks using synthetic inputs and no Office installation."""

from contextlib import closing, contextmanager, redirect_stderr, redirect_stdout
from io import StringIO
from pathlib import Path
import re
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

from openpyxl import load_workbook

from core.blueprint import ARCHETYPES, load_blueprints
from core.cas_checker import CAS_SHEET
from core.fillers import FILLERS
from core.pipeline.calculation import verify_native_save
from core.recalc import Cache, Calculation
from core.reconcile import REPORT, Gate
from core.schema import AuditError
from run import ROOT, main


class PipelineTest(unittest.TestCase):
    def test_archetypes_have_registered_fillers(self):
        self.assertEqual(ARCHETYPES, set(FILLERS))
        self.assertLessEqual({bp.archetype for bp in load_blueprints().values()}, set(FILLERS))

    def test_cash_formula_gate_stops_publication(self):
        mock = ROOT / "data" / "mock"
        writer = Mock()
        health = Gate("4. 公式健康度", "货币资金")
        health.add("导引表!C13", "公式结果缓存缺失")

        @contextmanager
        def prepared(*_):
            yield writer, Mock(), {}

        args = ["--adapter", "demo_kingdee", "--tb", str(mock / "mock_tb.xlsx"),
                "--gl", str(mock / "mock_gl.csv"), "--subjects", "4100"]
        with (TemporaryDirectory(dir=ROOT / "tests") as folder, patch("run.store", return_value=Path(folder)),
              patch("core.pipeline.subjects.Subject.prepare", prepared),
              patch("core.pipeline.subjects.Subject.evaluate", return_value=(Mock(), health, ())),
              patch("core.pipeline.runner.calculation_for"), redirect_stdout(StringIO()),
              redirect_stderr(StringIO()) as stderr):
            self.assertEqual(main(args), 2)
            self.assertIn("已停止发布", stderr.getvalue())
            self.assertEqual(list(Path(folder).iterdir()), [])
        writer.finish.assert_not_called()

    def test_failed_recalculation_publishes_only_complete_review_files(self):
        mock = ROOT / "data" / "mock"
        args = ["--adapter", "demo_kingdee", "--tb", str(mock / "mock_tb.xlsx"),
                "--gl", str(mock / "mock_gl.csv"), "--cas-routed"]
        for extra, expected in (
            (["--out", "4220应收账款.xlsx"], {"4220应收账款（待复核）.xlsx"}),
            (["--subjects", "1122,1601"],
             {"4220应收账款（待复核）.xlsx", "4700固定资产（待复核）.xlsx", "00项目总试算平衡表（待复核）.xlsx"}),
        ):
            with (self.subTest(extra=extra), TemporaryDirectory(dir=ROOT / "tests") as folder,
                  patch("run.store", return_value=Path(folder)),
                  patch("core.pipeline.calculation.recalculate", return_value=Calculation("unavailable", {}, ())),
                  redirect_stdout(StringIO()) as stdout, redirect_stderr(StringIO()) as stderr):
                self.assertEqual(main(args + extra), 1, stderr.getvalue())
                self.assertIn("门禁 4 未通过", stdout.getvalue())
                paths = list(Path(folder).iterdir())
                if len(expected) > 1:
                    directory, = paths
                    self.assertTrue(directory.name.startswith("批次_"))
                    paths = list(directory.iterdir())
                self.assertEqual({path.name for path in paths}, expected)
                for path in paths:
                    with closing(load_workbook(path)) as book:
                        self.assertEqual(book[REPORT]["B3"].value, "未通过")
                        self.assertFalse([sheet.title for sheet in book if re.search(r"[A-Za-z]", sheet.title)])
                        self.assertFalse([cell.value for row in book[REPORT] for cell in row
                                          if isinstance(cell.value, str) and re.search(r"[A-Za-z]", cell.value)])
                        ids = {cell.value for cell in book[CAS_SHEET]["A"]}
                        self.assertIn("凭证借贷平衡", ids)
                        self.assertEqual("应收账款坏账准备与原值" in ids,
                                         not path.name.startswith("4700"))

    def test_unavailable_or_broken_external_caches_do_not_discard_review(self):
        for backend, issues in (("unavailable", ()), ("libreoffice", (("A1", "缺少公式结果缓存"),))):
            with self.subTest(backend=backend), patch("core.pipeline.calculation.native_calculation") as native:
                verify_native_save(None, {}, Calculation(backend, {}, issues), Mock(), ())
                native.assert_not_called()

    def test_final_native_cache_drift_is_rejected_even_outside_control_cells(self):
        key = ("summary", "G6")
        before = Calculation("xlwings", {key: Cache("n", "0")}, ())
        after = Calculation("xlwings", {key: Cache("n", "1")}, ())
        with patch("core.pipeline.calculation.native_calculation", return_value=after):
            with self.assertRaisesRegex(AuditError, "公式缓存与勾稽报告不一致"):
                verify_native_save(None, {}, before, lambda _: (), ())

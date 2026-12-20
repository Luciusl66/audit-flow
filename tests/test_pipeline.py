"""Integration checks using synthetic inputs and no Office installation."""

from contextlib import closing, redirect_stderr, redirect_stdout
from io import StringIO
from pathlib import Path
from types import SimpleNamespace
import re
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

from openpyxl import load_workbook
from yaml import safe_dump, safe_load

from tests.blueprint_fixtures import SyntheticBlueprintCase
from core.blueprint import ARCHETYPES, BLUEPRINT_PATH, load_blueprints, load_catalog
from core.cas_checker import CAS_SHEET
from core.fillers import FILLERS
from core.pipeline.calculation import verify_native_save
from core.pipeline.subjects import plan_subjects
from core.accounts import Ledger
from adapters.demo_kingdee import Adapter
from core.recalc import Cache, Calculation
from core.reconcile import REPORT
from core.schema import AuditError
from run import ROOT, main


class PipelineTest(SyntheticBlueprintCase):
    def test_missing_unselected_template_does_not_disable_catalog_or_bypass_selected_check(self):
        directory = self.ar_template.parent
        path = directory / "partial.yaml"
        config = safe_load((directory / "blueprint.yaml").read_text(encoding="utf8"))
        config["workpapers"]["1601"]["template_path"] = "not_provided.xlsx"
        path.write_text(safe_dump(config, allow_unicode=True), encoding="utf8")
        mock = ROOT / "data" / "mock"
        ledger = Ledger(Adapter().transform(mock / "mock_tb.xlsx", mock / "mock_gl.csv"))
        with patch("core.blueprint.BLUEPRINT_PATH", path):
            self.assertIn("1601", load_catalog())
            with self.assertRaisesRegex(AuditError, "未提供可用模板"):
                load_blueprints()
            selected, *_ = plan_subjects(SimpleNamespace(subjects="1122"), ledger, "1122")
            self.assertEqual([s.code for s in selected], ["1122"])
            with self.assertRaisesRegex(AuditError, "未提供可用模板"):
                plan_subjects(SimpleNamespace(subjects="1601"), ledger, "1122")

    def test_archetypes_have_registered_fillers(self):
        self.assertEqual(ARCHETYPES, set(FILLERS))
        self.assertLessEqual({bp.archetype for bp in load_blueprints().values()}, set(FILLERS))
        self.assertLessEqual({bp.archetype for bp in load_catalog(BLUEPRINT_PATH).values()}, set(FILLERS))

    def test_unregistered_subjects_and_display_indices_stop_before_writing(self):
        mock = ROOT / "data" / "mock"
        args = ["--adapter", "demo_kingdee", "--tb", str(mock / "mock_tb.xlsx"), "--gl", str(mock / "mock_gl.csv")]
        catalog = load_catalog(BLUEPRINT_PATH)
        self.assertEqual(set(catalog), {"1122", "1601", "2221", "6001"})
        self.assertEqual(set(FILLERS), {"flat_tb", "counterparty_tb", "asset_rollforward",
                                        "tax_schedule", "gl_monthly_pivot"})
        for code in ["1002", "1101", "1121", "1123", "1122,1002", *(b.workpaper_code for b in catalog.values())]:
            with (self.subTest(code=code), TemporaryDirectory() as folder,
                  patch("run.store", return_value=Path(folder)), patch("core.pipeline.subjects.ExcelWriter") as writer,
                  redirect_stdout(StringIO()), redirect_stderr(StringIO()) as stderr):
                self.assertEqual(main([*args, "--subjects", code]), 2)
                self.assertIn("蓝图未配置", stderr.getvalue())
                self.assertEqual(list(Path(folder).iterdir()), [])
                writer.assert_not_called()

    def test_unregistered_archetype_or_xls_output_is_rejected_at_catalog_load(self):
        path = self.ar_template.parent / "invalid.yaml"
        for key, value in (("archetype", "unregistered"), ("template_path", "synthetic.xls")):
            config = safe_load(BLUEPRINT_PATH.read_text(encoding="utf8"))
            config["workpapers"]["1122"][key] = value
            path.write_text(safe_dump(config, allow_unicode=True), encoding="utf8")
            with self.subTest(key=key), self.assertRaises(AuditError):
                load_catalog(path)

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

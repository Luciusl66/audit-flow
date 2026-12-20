"""Synthetic release blockers. Exercise the same pack, preflight and publish path as demo."""
import csv
from contextlib import closing, redirect_stderr, redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from adapters.declarative import adapt, detect, propose, tables
from core.schema import AuditError
from core.v2.cli import main
from core.v2.demo import setup, template
from core.v2.model import preflight
from core.v2.workflow import import_pack, run


class ReleaseTests(TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(TemporaryDirectory())).resolve()
        self.paths, self.cfg = setup(self.root)
        self.form = self.root / "synthetic.xlsx"

    def generate(self):
        pack = import_pack(self.root, [self.form.name], lambda *_: "ALL")
        return run(self.root, self.paths, self.cfg, pack)

    def rejected(self):
        with self.assertRaises(AuditError):
            self.generate()
        self.assertFalse(any(p.is_dir() for p in self.root.iterdir()))

    def detail(self, total="=SUM(B2:B4)", extra=None):
        book = Workbook()
        s = book.active
        s.title = "余额明细表"
        s.append(["科目编码", "期末余额"])
        s["A5"], s["B5"] = "合计", total
        for address, value in (extra or {}).items():
            s[address] = value
        book.save(self.form)
        book.close()

    def test_normal_reserved_row_and_protected_total(self):
        self.detail("=SUM($B$2:$B$4)")
        original = self.form.read_bytes()
        out, passed = self.generate()
        self.assertTrue(passed)
        self.assertTrue(out.name.startswith("批次_"))
        self.assertEqual(original, self.form.read_bytes())
        book = load_workbook(out / "001_底稿.xlsx", data_only=True)
        self.assertEqual([c.value for c in book.active["B"][1:]], [150, -150, None, 0])
        book.close()

    def test_data_merges_are_never_expanded_even_on_profile_reuse(self):
        template(self.form)
        book = Workbook()
        s = book.active
        s.append(self.paths["tb"].read_text(encoding="utf8").splitlines()[0].split(","))
        s.append(["1001", "库存现金", 1, "借", 100, None, 0, 0, 100, None])
        path = self.paths["tb"] = self.root / "balance.xlsx"
        book.save(path)
        self.cfg["tables"]["tb"] = propose(path, "tb")
        s.merge_cells("E2:F2")
        s.merge_cells("I2:J2")
        book.save(path)
        data = tables(path)
        detect(data, "tb")
        self.assertIsNone(data[0].rows[1][5])
        self.rejected()
        s.merge_cells("H2:H3")
        book.save(path)
        self.rejected()
        book.close()

    def test_two_header_rows_with_horizontal_merges(self):
        template(self.form)
        book = Workbook()
        s = book.active
        s.append(["科目编码", "科目名称", "级次", "方向", "期初余额", None, "本期发生额", None, "期末余额"])
        for pair in ("E1:F1", "G1:H1", "I1:J1"):
            s.merge_cells(pair)
        s.append([None]*4 + ["借方", "贷方"]*3)
        for row in list(csv.reader(self.paths["tb"].read_text(encoding="utf8").splitlines()))[1:]:
            s.append(row)
        path = self.paths["tb"] = self.root / "balance.xlsx"
        book.save(path)
        book.close()
        self.cfg["tables"]["tb"] = propose(path, "tb")
        self.assertTrue(self.generate()[1])

    def auxiliary(self, postings):
        self.detail()
        for k, values in (("tb", "1002,银行存款,1,借,60,0,50,0,110,0,甲\n1002,银行存款,1,借,40,0,0,0,40,0,乙"),
                          ("prior", "1002,银行存款,60,0,甲\n1002,银行存款,40,0,乙"), ("gl", postings)):
            if values is not None:
                src = self.paths[k]
                title, _, last = src.read_text(encoding="utf8").splitlines()
                src.write_text(f"{title},辅助项目\n{values}\n{last},\n", encoding="utf8")
                self.cfg["tables"][k] = propose(src, k)

    def assert_cross_failed(self, reason):
        _, gates = preflight(adapt(self.paths, self.cfg), True)
        self.assertEqual([g.failed > 0 for g in gates], [False, False, True, False, False])
        self.assertTrue(any(reason in msg for _, msg, _, _ in gates[2].findings))
        dest, passed = self.generate()
        self.assertFalse(passed)
        self.assertTrue(dest.name.startswith("待复核_"))

    def test_auxiliary_positive(self):
        self.auxiliary("01,2025/02/01,1002,50,0,甲")
        self.assertTrue(self.generate()[1])

    def test_auxiliary_wrong_party_even_when_account_balances(self):
        self.auxiliary("01,2025/02/01,1002,50,0,乙")
        self.assert_cross_failed("辅助核算本期借方")

    def test_auxiliary_column_absent(self):
        self.auxiliary(None)
        self.assert_cross_failed("未提供辅助核算列")

    def test_auxiliary_column_empty(self):
        self.auxiliary("01,2025/02/01,1002,50,0,")
        self.assert_cross_failed("未填写辅助核算")

    def test_auxiliary_column_partially_missing(self):
        self.auxiliary("01,2025/02/01,1002,49.99,0,甲\n01,2025/02/01,1002,0.01,0,")
        self.assert_cross_failed("部分序时账")

    def test_auxiliary_only_in_journal(self):
        self.detail()
        p = self.paths["gl"]
        p.write_text("凭证号,日期,科目代码,借方金额,贷方金额,辅助项目\n"
                     "01,2025/02/01,1002,50,0,甲\n01,2025/02/01,4001,0,50,\n", encoding="utf8")
        self.cfg["tables"]["gl"] = propose(p, "gl")
        self.assert_cross_failed("余额表缺少对应辅助明细")

    def grouped(self, group, *, spacer=False):
        book = Workbook()
        s = book.active
        s.title = "审定表"
        s["B1"] = group
        s.merge_cells("B1:C1")
        if spacer:
            s.append([])
        s.append(["科目编码", "期初余额", "期末余额"])
        book.save(self.form)
        book.close()

    def test_unsafe_amount_groups_never_downgrade_to_one_header(self):
        for group in ("审定数", "调整后", "审计调整", "重分类", "原币", "减值", "不明确"):
            with self.subTest(group=group):
                self.grouped(group)
                self.rejected()
        self.grouped("审定数", spacer=True)
        self.rejected()

    def test_approved_groups_and_full_width_titles(self):
        for group in ("调整前", "未审数"):
            self.grouped(group)
            self.assertTrue(self.generate()[1])
        template(self.form)
        self.assertTrue(self.generate()[1])

    def test_restricted_and_approved_groups_side_by_side(self):
        book = Workbook()
        s = book.active
        s.title = "导引表"
        s.append([None, "未审数", None, "调整后"])
        s.merge_cells("B1:C1")
        s.merge_cells("D1:E1")
        s.append(["科目编码", "期初余额", "期末余额", "期初余额", "期末余额"])
        book.save(self.form)
        book.close()
        out, passed = self.generate()
        self.assertTrue(passed)
        book = load_workbook(out / "001_底稿.xlsx")
        self.assertEqual(list(book.active.values)[2], ("1002", 100, 150, None, None))
        book.close()

    def test_unused_formula_or_unbound_output_fails_publication(self):
        for addr, expr in (("B4", "=B2"), ("B4", "=0"), ("C4", "=B3"), ("C2", "=B2"), ("B4", 0)):
            with self.subTest(addr=addr, expr=expr):
                self.detail("=SUM(B2:B3)", {addr: expr})
                self.rejected()

    def test_sum_must_cover_written_rows_even_when_missing_amount_is_zero(self):
        src = self.paths["tb"]
        src.write_text(src.read_text(encoding="utf8") + "2001,合成零额,1,贷,0,0,0,0,0,0\n", encoding="utf8")
        for expr in ("=SUM(B2:B3)", "=SUM(B2:B6)", "=SUM(C2:C4)"):
            with self.subTest(expr=expr):
                self.detail(expr, {"C5": 0})
                self.rejected()

    def test_direct_total_cannot_omit_offsetting_amounts(self):
        src = self.paths["tb"]
        src.write_text(src.read_text(encoding="utf8") + "2001,合成零额,1,贷,0,0,0,0,0,0\n", encoding="utf8")
        prior = self.paths["prior"]
        prior.write_text(prior.read_text(encoding="utf8") + "2001,合成零额,0,0\n", encoding="utf8")
        # Rows sorted by code are +150, 0 and -150.
        for expr in ("=B3", "='余额明细表'!$B$3", "=余额明细表!b3"):
            with self.subTest(expr=expr):
                self.detail(expr)
                with self.assertRaisesRegex(AuditError, "覆盖范围"):
                    self.generate()
                self.assertFalse(any(p.is_dir() for p in self.root.iterdir()))

    def test_direct_total_omitting_zero_row_stops_demo_before_publication(self):
        def incomplete(target):
            template(target)
            with closing(load_workbook(target)) as book:
                # The two debits are 50 and 0. The omitted row cannot change the sum.
                book["余额明细表"]["E5"] = "=$E$3"
                book.save(target)

        output = self.root / "data" / "output"
        output.mkdir(parents=True)
        with (patch("core.v2.cli.ROOT", self.root), patch("core.v2.demo.template", incomplete),
              redirect_stderr(StringIO()) as err, redirect_stdout(StringIO())):
            status = main(["demo"])
        self.assertEqual(status, 2)
        self.assertIn("覆盖范围", err.getvalue())
        folder, = output.iterdir()
        self.assertFalse(any(p.is_dir() for p in folder.iterdir()))

    def test_single_row_direct_total_with_spare_rows(self):
        self.detail("='余额明细表'!$B$2")
        pack = import_pack(self.root, [self.form.name], lambda *_: ["1002"])
        out, passed = run(self.root, self.paths, self.cfg, pack)
        self.assertTrue(passed)
        with closing(load_workbook(out / "001_底稿.xlsx", data_only=True)) as book:
            self.assertEqual([c.value for c in book.active["B"][1:]], [150, None, None, 150])

    def test_cross_sheet_guide_and_total_still_use_verified_detail(self):
        template(self.form)
        with closing(load_workbook(self.form)) as book:
            book["导引表"]["E5"] = "='余额明细表'!$E$5"
            book["余额明细表"]["E5"] = "=SUM(E3:E4)"
            book.save(self.form)
        out, passed = self.generate()
        self.assertTrue(passed)
        with closing(load_workbook(out / "001_底稿.xlsx", data_only=True)) as book:
            for sheet in book.worksheets[:2]:
                self.assertEqual([sheet[a].value for a in ("G3", "G4", "G5", "E5")], [150, -150, 0, 50])

"""End-to-end synthetic checks for all six generated workbooks."""
from contextlib import closing, redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from openpyxl import load_workbook

from adapters.declarative import adapt, propose
from core.accounts import Ledger
from core.excel_writer import finish_openpyxl
from core.schema import AuditError
from core.v2.boundary import read_json
from core.v2.catalog import ITEMS, VOLUMES
from core.v2.cli import confirm_suite, wizard
from core.v2.demo import suite_data
from core.v2.suite import SuitePlan, propose_suite, validate_suite
from core.v2.workflow import run


class SuiteTests(TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name).resolve()
        self.paths, self.cfg = suite_data(self.root)
        self.sample = adapt(self.paths, self.cfg)
        self.ledger = Ledger(self.sample.data)
        self.plan = SuitePlan(propose_suite(self.ledger, self.fail))

    def generate(self):
        return run(self.root, self.paths, self.cfg, self.plan)

    def clean(self):
        self.assertFalse(any(p.is_dir() for p in self.root.iterdir()))

    def test_every_item_with_nonzero_activity(self):
        # A balanced synthetic voucher covering every schedule, independent of
        # standard chart-of-account numbers and of the display indices.
        self.paths.pop("prior")
        self.cfg["tables"].pop("prior")
        tb, gl = (self.paths[k].read_text(encoding="utf8").splitlines()[:1] for k in ("tb", "gl"))
        for i, name in enumerate(ITEMS, 1):
            sides = "1,0" if i < 93 else "0,92"
            tb.append(f"Z{i},{name},1,借,0,0,{sides},{sides}")
            gl.append(f"01,2025/01/01,Z{i},{sides}")
        for kind, data in (("tb", tb), ("gl", gl)):
            self.paths[kind].write_text("\n".join(data)+"\n", encoding="utf8")
        ledger = Ledger(adapt(self.paths, self.cfg).data)
        self.plan = SuitePlan(propose_suite(ledger, lambda line, choices: ledger.name(f"Z{line-1}")))
        dest, ok = self.generate()
        self.assertTrue(ok)
        for i, volume in enumerate(VOLUMES, 1):
            with closing(load_workbook(dest / f"{i}_{volume}明细表及导引表.xlsx", data_only=True)) as book:
                for row in list(book.active.values)[5:]:
                    name, index = row[1:3]
                    sheet = book[f"{index} {name}明细表"]
                    expected = -92 if name == "以前年度损益调整" else 1
                    if volume == "损益" and ("收益" in name or "收入" in name):
                        expected = -1
                    self.assertEqual(row[4 if i == 6 else 7], expected, name)
                    self.assertEqual(sheet["F7" if i == 6 else "I7"].value, expected, name)
                    self.assertEqual(row[-1], "已归集")

    def test_auxiliary_rollup_and_literal_text(self):
        for kind in ("tb", "gl"):
            p = self.paths[kind]
            header, *lines = p.read_text(encoding="utf8").splitlines()
            data = [header+",辅助项目"]
            for line in lines:
                if "112201" in line:
                    if kind == "tb":
                        data.append(line+",")
                    for party, amount in (("=1+2", "60"), ("合成乙", "0.01")):
                        data.append(line.replace("60.01", amount)+","+party)
                else:
                    data.append(line+",")
            p.write_text("\n".join(data)+"\n", encoding="utf8")
            self.cfg["tables"][kind] = propose(p, kind)
        dest, ok = self.generate()
        self.assertTrue(ok)
        with closing(load_workbook(dest / "1_流动资产明细表及导引表.xlsx", data_only=True)) as book:
            sheet = book["04 应收账款明细表"]
            self.assertEqual([sheet[f"I{n}"].value for n in (6, 7, 8, 9)], [100, 60, 0.01, 39.99])
            self.assertIn("=1+2", sheet["D7"].value)
            self.assertIsNone(sheet["P7"].value)

    def replace(self, key, old, new):
        p = self.paths[key]
        text = p.read_text(encoding="utf8")
        self.assertIn(old, text)
        p.write_text(text.replace(old, new), encoding="utf8")

    def test_all_six_and_reuse(self):
        answers = ["tb.csv", "gl.csv", "prior.csv", "", "借贷分列", "2025", "元", "YYYY/MM/DD",
                   "否", "否", "是", "", "", "", "是", "通用", "", "是", "是"]
        with patch("builtins.input", side_effect=answers), redirect_stdout(StringIO()) as screen:
            dest, ok = wizard(self.root)
        self.assertTrue(ok)
        self.assertNotIn("合成往来甲", screen.getvalue())
        self.assertEqual(len(ITEMS), 93)
        for i, (volume, count) in enumerate(zip(VOLUMES, (18, 21, 15, 13, 8, 18), strict=True), 1):
            with closing(load_workbook(dest / f"{i}_{volume}明细表及导引表.xlsx", data_only=True)) as book:
                self.assertEqual(len(book.sheetnames), 1 + count * 2)
                self.assertEqual(book.sheetnames[0], "科目总览")
                if i == 1:
                    self.assertEqual(book.active["H6"].value, 160)
                    self.assertEqual(book["01 货币资金导引表"]["G7"].value, 10)
                    self.assertEqual(book["01 货币资金导引表"]["G8"].value, 150)
                    self.assertIsNone(book["01 货币资金导引表"]["C6"].value)
                    sheet = book["04 应收账款明细表"]
                    self.assertEqual([sheet[f"I{n}"].value for n in (6, 7, 8)], [100, 60.01, 39.99])
                    self.assertEqual(sheet["O7"].value, "TB 5")
                    for key in ("J7", "K7", "L7", "S7"):
                        self.assertIsNone(sheet[key].value)
                elif i == 6:
                    self.assertEqual(book.active["E6"].value, 100)
                    self.assertEqual(book["04 销售费用明细表"]["V7"].value, 10)
                    self.assertIsNone(book["04 销售费用明细表"]["E7"].value)
                else:
                    self.assertTrue(any(row[7] is not None for row in list(book.active.values)[5:]))
        self.assertEqual(len(list(dest.iterdir())), 10)
        config = read_json(dest / "输入.adapter.json")
        mapping = read_json(dest / "通用映射.json")
        again, ok = run(self.root, self.paths, config, SuitePlan(mapping))
        self.assertTrue(ok)
        self.assertNotEqual(again, dest)
        with closing(load_workbook(again / "1_流动资产明细表及导引表.xlsx")) as book:
            self.assertEqual(book["04 应收账款明细表"]["I6"].value, "=SUM(I7:I8)")
            self.assertEqual(book.active["H9"].value, "='04 应收账款导引表'!G6")

    def test_closing_and_mixed_voucher(self):
        self.replace("tb", "6001,主营业务收入,1,贷,0,0,0,100,0,100",
                     "6001,主营业务收入,1,贷,0,0,100,100,0,0\n4103,本年利润,1,贷,0,0,0,100,0,100")
        gl = self.paths["gl"]
        header, *data = gl.read_text(encoding="utf8").splitlines()
        gl.write_text(header + ",损益结转标记\n" + "".join(line+",否\n" for line in data)
                      + "06,2025/12/31,6001,100,0,是\n06,2025/12/31,4103,0,100,是\n", encoding="utf8")
        self.cfg["tables"]["gl"] = propose(gl, "gl")
        ledger = Ledger(adapt(self.paths, self.cfg).data)
        self.plan = SuitePlan(propose_suite(ledger, self.fail))
        dest, ok = self.generate()
        self.assertTrue(ok)
        with closing(load_workbook(dest / "6_损益明细表及导引表.xlsx", data_only=True)) as book:
            self.assertEqual(book["01 营业收入明细表"]["F7"].value, 100)
        with closing(load_workbook(dest / "勾稽与来源.xlsx")) as report:
            self.assertEqual(list(report["损益来源"].values)[-1][6], "剔除损益结转")
        self.replace("gl", "4103,0,100,是", "4103,0,100,否")
        with self.assertRaisesRegex(AuditError, "标记不一致"):
            self.generate()
        self.replace("gl", "4103,0,100,否", "4103,0,100,")
        with self.assertRaisesRegex(AuditError, "字段无效"):
            self.generate()
        self.assertEqual([p for p in self.root.iterdir() if p.is_dir()], [dest])

    def test_manual_ambiguity_and_no_closing_confirmation(self):
        self.replace("tb", "应付账款", "应交税费")
        ledger = Ledger(adapt(self.paths, self.cfg).data)
        calls = []
        proposal = propose_suite(ledger, lambda line, options: calls.append(options) or "应交税费")
        self.assertEqual(calls, [["其他流动资产", "应交税费", "其他流动负债"]])
        validate_suite(ledger, proposal)
        with patch("builtins.input", side_effect=["", "否"]), redirect_stdout(StringIO()):
            with self.assertRaisesRegex(AuditError, "结转标记"):
                confirm_suite(self.root, self.sample, self.cfg)
        self.clean()

    def test_changed_mapping_or_inputs_fail_closed(self):
        self.plan.mapping["roots"]["1002"][1] = "营业收入"
        with self.assertRaisesRegex(AuditError, "归属"):
            self.generate()
        self.plan.mapping["roots"].pop("1002")
        with self.assertRaisesRegex(AuditError, "范围"):
            self.generate()
        self.replace("gl", "01,2025/02/01", "01,2025/02/02")
        with self.assertRaisesRegex(AuditError, "预览后"):
            run(self.root, self.paths, self.cfg, self.plan, confirmed_digests=self.sample.digests)
        self.clean()

    def test_one_cent_review_and_missing_prior(self):
        self.paths.pop("prior")
        self.cfg["tables"].pop("prior")
        self.replace("gl", "6601,10,0", "6601,10.01,0")
        dest, ok = self.generate()
        self.assertFalse(ok)
        self.assertTrue(dest.name.startswith("待复核_"))
        with closing(load_workbook(dest / "6_损益明细表及导引表.xlsx", data_only=True)) as book:
            self.assertIsNone(book["04 销售费用明细表"]["F7"].value)
            self.assertIsNone(book.active["E9"].value)
        with closing(load_workbook(dest / "勾稽与来源.xlsx")) as book:
            self.assertEqual(book["勾稽结果"]["B6"].value, "未执行")
            self.assertTrue(any(abs(row[3] or 0) == 0.01 for row in list(book["待复核事项"].values)[1:]))

    def test_late_corruption_leaves_no_batch(self):
        def corrupt(book, *args):
            output = finish_openpyxl(book, *args)
            if "01 营业收入导引表" in book.sheetnames:
                with closing(load_workbook(output)) as saved:
                    saved.active["E6"] = 100
                    saved.save(output)
            return output

        with patch("core.v2.suite_writer.finish_openpyxl", side_effect=corrupt):
            with self.assertRaises(AuditError):
                self.generate()
        self.clean()

from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from openpyxl import Workbook

from adapters.declarative import adapt, propose
from core.schema import AuditError
from core.v2.model import preflight, paper
from core.v2.demo import setup as fixture


class InputTests(TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.paths, self.config = fixture(self.root)

    def test_layouts_and_lineage(self):
        paths, cfg = self.paths, self.config
        expected = adapt(paths, cfg)
        ledger, gates = preflight(expected, True)
        self.assertFalse(any(g.failed for g in gates))
        self.assertEqual(next(paper(ledger, expected.lines, "detail", ["1002"])).source, "TB 2")
        paths["tb"].write_text("测试\n层级,科目,科目编号,方向,期初余额,期末余额,本期贷方,本期借方\n"
                               "1,银行存款,1002,借,100,150,0,50\n1,实收资本,4001,贷,(100),-150,50,0\n", encoding="utf8")
        cfg["layout"] = "signed"
        cfg["tables"]["tb"] = propose(paths["tb"], "tb", "signed")
        self.assertEqual(adapt(paths, cfg).data, expected.data)
        paths["tb"] = self.root / "directed.xlsx"
        book = Workbook()
        s = book.create_sheet()
        s.append(["层级", "科目", "科目编号", "方向", "期初余额", "期末余额", "期初方向", "期末方向", "本期发生额"])
        s.merge_cells("I1:J1")
        s.append([None]*8 + ["贷方", "借方"])
        s.append([1, "银行存款", "1002", "借", 100, 150, "借", "借", 0, 50])
        s.append([1, "实收资本", "4001", "贷", 100, 150, "贷", "贷", 50, 0])
        book.save(paths["tb"])
        cfg["layout"] = "directed"
        cfg["tables"]["tb"] = propose(paths["tb"], "tb", "directed")
        self.assertEqual(adapt(paths, cfg).data, expected.data)

    def test_rejects_invalid_data_and_maps(self):
        src = self.paths["gl"]
        old = src.read_text(encoding="utf8")
        for text in (old.replace("2025", "2024"), old.replace("50", "bad"), old.replace("贷方", "借方"),
                     old + old.splitlines()[1], old.replace(",50,", ",,0,")):
            src.write_text(text, encoding="utf8")
            with self.assertRaises(AuditError):
                adapt(self.paths, self.config)
        src.write_text(old, encoding="utf8")
        for change in ({"confirmed": False}, {"unit": "未知"}, {"exec": "not allowed"}):
            with self.assertRaises(AuditError):
                adapt(self.paths, self.config | change)
        wrong = deepcopy(self.config)
        wrong["tables"]["gl"]["columns"].update(debit=4, credit=3)
        with self.assertRaises(AuditError):
            adapt(self.paths, wrong)

    def test_missing_prior_and_cent_difference(self):
        del self.paths["prior"], self.config["tables"]["prior"]
        imported = adapt(self.paths, self.config)
        imported.controls["tb"][1]["open_debit"] += type(imported.data.tb[0].open_debit)("0.01")
        ledger, gates = preflight(imported, True)
        self.assertEqual(gates[0].status, "FAILED")
        self.assertEqual(gates[-1].status, "SKIPPED")
        self.assertIsNone(next(paper(ledger, imported.lines, "summary", ["1002"])).prior)

from contextlib import closing
from datetime import date
from decimal import Decimal
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase, skipUnless

from openpyxl import load_workbook

from core.accounts import Ledger
from core.blueprint import load_blueprints
from core.cash_workpaper import CashWorkbookWriter, DETAIL, GUIDE
from core.fillers import make_filler
from core.pipeline.subjects import select_subjects
from core.recalc import Cache, Calculation, read_caches, scan
from core.reconcile import check_subject
from core.schema import StandardData, StandardGL, StandardTB, ZERO

TEMPLATE = load_blueprints()["1002"]
ROOT = Path(__file__).resolve().parents[1]


def balance(code, level, opening, debit, credit, aux=None):
    opening, debit, credit = (Decimal(value) for value in (opening, debit, credit))
    return StandardTB(code, "模拟科目", level, "借", opening, ZERO, debit, credit,
                      opening + debit - credit, ZERO, aux)


def posting(code, debit, credit, aux=""):
    return StandardGL(date(2025, 12, 31), "测试凭证", "", code, Decimal(debit), Decimal(credit), aux)


def cash_data():
    return StandardData((
        balance("1001", 1, "15.00", "10.00", "5.00"),
        balance("1002", 1, "240.00", "50.00", "21.00"),
        balance("1002.01", 2, "240.00", "50.00", "21.00"),
        balance("1002.01", 2, "224.00", "30.00", "10.00", "户一"),
        balance("1002.01", 2, "16.00", "20.00", "11.00", "户二"),
        balance("1012", 1, "36.00", "11.00", "2.00"),
    ), (
        posting("1001", "10.00", "5.00"),
        posting("1002.01", "30.00", "10.00", "户一"),
        posting("1002.01", "20.00", "11.00", "户二"),
        posting("1012", "11.00", "2.00"),
    ))


class CashWorkpaperTest(TestCase):
    def test_three_accounts_and_original_formula_plan(self):
        ledger = Ledger(cash_data())
        selected, owners, _ = select_subjects("4100,1002", {"1002": TEMPLATE}, ledger)
        _, codes = selected["1002"]
        self.assertEqual(codes, ("1001", "1002", "1012"))
        self.assertEqual(set(owners.values()), {"1002"})
        self.assertEqual(TEMPLATE.output_name, "4100货币资金.xlsx")
        with TemporaryDirectory(dir=ROOT / "data" / "output") as directory:
            with CashWorkbookWriter(TEMPLATE, Path(directory), 30) as writer:
                layout = make_filler(writer, ledger, codes).populate()
                self.assertEqual(layout.issues, ())
                self.assertEqual([source[4] for source in layout.sources[1:3]], ["户一", "户二"])
                self.assertEqual(writer.amounts["I16"], Decimal("224.00"))
                self.assertEqual(writer.amounts["K17"], Decimal("11.00"))
                self.assertEqual(writer.expected[DETAIL, "N16"], "=I16+J16-K16")
                self.assertEqual(writer.expected[GUIDE, "C9"], "=货币资金明细表!N31")
                self.assertEqual(layout.comparison[2], Decimal("334.00"))

    def test_auxiliary_movements_do_not_cancel_out_at_the_parent(self):
        data = cash_data()
        data = StandardData(data.tb, (data.gl[0], posting("1002.01", "31.00", "11.00", "户一"),
                                     posting("1002.01", "19.00", "10.00", "户二"), data.gl[3]))
        with TemporaryDirectory(dir=ROOT / "data" / "output") as directory:
            with CashWorkbookWriter(TEMPLATE, Path(directory), 30) as writer:
                layout = make_filler(writer, Ledger(data), ("1001", "1002", "1012")).populate()
                self.assertEqual(len(layout.issues), 4)
                self.assertEqual({difference for _, _, difference in layout.issues}, {Decimal("-1"), Decimal("1")})

    def test_terminal_only_export_uses_cas_delimited_parent(self):
        data = cash_data()
        ledger = Ledger(StandardData(tuple(row for row in data.tb if row.account_code != "1002"), data.gl))
        selected, _, _ = select_subjects("1002", {"1002": TEMPLATE}, ledger)
        _, codes = selected["1002"]
        self.assertEqual(codes, ("1001", "1002.01", "1012"))
        with TemporaryDirectory(dir=ROOT / "data" / "output") as directory:
            with CashWorkbookWriter(TEMPLATE, Path(directory), 30) as writer:
                layout = make_filler(writer, ledger, codes).populate()
                self.assertEqual(layout.issues, ())
                self.assertEqual(layout.comparison[2], Decimal("334.00"))

    def test_gl_activity_in_missing_tb_category_fails_cross_check(self):
        data = cash_data()
        ledger = Ledger(StandardData(data.tb[:-1], data.gl))
        with TemporaryDirectory(dir=ROOT / "data" / "output") as directory:
            with CashWorkbookWriter(TEMPLATE, Path(directory), 30) as writer:
                layout = make_filler(writer, ledger, ("1001", "1002")).populate()
                self.assertEqual(len(layout.issues), 1)
                self.assertEqual(layout.issues[0][0], "标准序时账 / 1012")

    def test_only_original_empty_rate_errors_are_warnings(self):
        with TemporaryDirectory(dir=ROOT / "data" / "output") as directory:
            with CashWorkbookWriter(TEMPLATE, Path(directory), 30) as writer:
                layout = make_filler(writer, Ledger(cash_data()), ("1001", "1002", "1012")).populate()
                calc = Calculation("xlwings", {}, ((f"{DETAIL}!H9", "#DIV/0!"), (f"{DETAIL}!N9", "#DIV/0!")))
                gate = layout.check_health(writer.expected, calc)
                self.assertEqual((gate.failed, gate.warnings), (1, 1))
                self.assertEqual(gate.findings[0][0], f"{DETAIL}!N9")

    @skipUnless(os.environ.get("AUDIT_FLOW_TEST_NATIVE_EXCEL") == "1", "requires local Windows Excel")
    def test_native_expansion_keeps_navigational_links_and_amounts(self):
        cash = tuple(balance("1001", 1, "2", "3", "1", f"模拟辅助 {i}") for i in range(4))
        banks = tuple(balance("1002", 1, "7", "5", "2", f"模拟辅助 {i}") for i in range(16))
        others = tuple(balance("1012", 1, "9", "4", "2", f"模拟辅助 {i}") for i in range(17))
        rows = (*cash, *banks, *others)
        data = StandardData(rows, tuple(posting(row.account_code, row.period_debit, row.period_credit, row.aux_name)
                                        for row in rows))
        with TemporaryDirectory(dir=ROOT / "data" / "output") as directory:
            with CashWorkbookWriter(TEMPLATE, Path(directory), 60) as writer:
                layout = make_filler(writer, Ledger(data), ("1001", "1002", "1012")).populate()
                actual = writer.apply()
                caches = read_caches(writer.stage, actual)
                calculation = Calculation("xlwings", caches, scan(actual, caches))
                self.assertEqual(check_subject(layout, calculation)[0].findings, [])
                self.assertEqual(layout.check_health(actual, calculation).status, "PASS")
                self.assertEqual(actual[GUIDE, "C9"], "=货币资金明细表!N33")
                self.assertEqual(actual[DETAIL, "N54"], "=SUM(N37:N53)")
                with closing(load_workbook(writer.stage)) as book:
                    for row in range(3, 8):
                        self.assertEqual(book["工作表目录"][f"C{row}"].hyperlink.location,
                                         f"{book['工作表目录'][f'C{row}'].value}!A1")
                    self.assertIsNone(book[DETAIL]["Q17"].value)
                    self.assertEqual(book[DETAIL]["A2"].value, "=[1]工作表目录!F3")
                self.assertEqual(caches[(GUIDE, "C13")], Cache("n", "363"))

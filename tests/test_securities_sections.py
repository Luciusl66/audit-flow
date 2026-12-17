from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from core.accounts import Ledger
from core.blueprint import load_blueprints
from core.fillers import make_filler
from core.schema import StandardData, StandardTB, ZERO
from core.section_writer import NativeSectionWriter


def balance(code, name, level, amount, auxiliary=None):
    amount = Decimal(amount)
    debit, credit = max(amount, ZERO), max(-amount, ZERO)
    return StandardTB(code, name, level, "借" if debit else "贷" if credit else "平",
                      debit, credit, ZERO, ZERO, debit, credit, auxiliary)


class SecuritiesSectionsTest(unittest.TestCase):
    def plan(self, data):
        blueprint = load_blueprints()["1101"]
        with TemporaryDirectory() as scratch, patch("core.excel_writer.require_excel_writer"), \
                NativeSectionWriter(blueprint, Path(scratch), 1) as writer:
            layout = make_filler(writer, Ledger(data), ("1101",)).populate()
            return layout, writer.generated, writer.retained, writer.operations

    def test_expands_both_annex_blocks_and_links_category_totals_in_order(self):
        tb = [balance("1101", "交易性金融资产", 1, "108")]
        for code, category in (("1101.01", "债券"), ("1101.02", "股票")):
            tb.append(balance(code, category, 2, "54"))
            for number in range(6):
                tb.extend((balance(code + ".01", "成本", 3, "10", f"合成证券{number}"),
                           balance(code + ".02", "公允价值变动", 3, "-1", f"合成证券{number}")))
        layout, generated, retained, operations = self.plan(StandardData(tuple(tb), ()))
        self.assertFalse(layout.issues)
        self.assertEqual(len(layout.sources), 24)
        self.assertEqual(retained["明细表附表", "I15"], "=SUM(I9:I14)")
        self.assertEqual(retained["明细表附表", "M26"], "=SUM(M20:M25)")
        self.assertEqual(generated["明细表附表", "P13"], "=N13*J13")
        self.assertEqual(generated["明细表附表", "P24"], "=N24*E24")
        self.assertEqual(generated["明细表", "B9"], "='明细表附表'!W15")
        self.assertEqual(generated["明细表", "L10"], "='明细表附表'!AD26")
        self.assertEqual(generated["导引表", "C8"], "='明细表'!M9")
        self.assertEqual(generated["导引表", "D9"], "=SUM('明细表'!N10:O10)")
        self.assertEqual(list(dict.fromkeys(op["sheet"] for op, _ in operations)), ["明细表附表", "明细表", "导引表"])
        self.assertNotIn(("明细表附表", "K9"), generated)

    def test_unclassified_bookings_remain_traceable_until_adapter_confirms_mapping(self):
        tb = (balance("1101", "交易性金融资产", 1, "5"), balance("1101.01", "自定义明细", 2, "5"))
        layout, _, _, _ = self.plan(StandardData(tb, ()))
        self.assertEqual(layout.issues[0][0], "标准科目余额表!A3")
        self.assertEqual(layout.sources[0][0], "[待人工核查]")
        self.assertIsNone(layout.sources[0][7])
        mapping = {("1101.01", None): ("债券", "合成证券", "成本")}
        layout, _, _, _ = self.plan(StandardData(tb, (), security_mapping=mapping))
        self.assertFalse(layout.issues)
        self.assertEqual(layout.sources[0][:3], ("债券", "合成证券", "成本"))
        self.assertEqual(layout.sources[0][7], 9)

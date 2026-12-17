"""Synthetic CAS coverage, attribution and proposal regressions."""

from contextlib import closing
from dataclasses import replace
from datetime import date
from decimal import Decimal
import unittest
from unittest.mock import Mock

from openpyxl import Workbook

from core.accounts import Ledger
from core.cas_checker import CAS_SHEET, CasReport, scan_counterparties, scan_routed, scan_tb
from core.fillers.counterparty_tb import CounterpartyGroup, CounterpartyTB
from core.master_tb import PROPOSALS, build_master
from core.schema import StandardData, StandardGL, StandardTB, ZERO


def balance(code, *, credit=ZERO, party=None):
    return StandardTB(code, "合成科目", 1, "借", ZERO, credit, ZERO, ZERO, ZERO, credit, party)


class CasScopeTest(unittest.TestCase):
    def test_pending_rules_follow_subjects_and_global_context_remains_visible(self):
        codes = ("1122", "1601", "6001")
        data = StandardData(tuple(balance(code) for code in codes), ())
        ledger = Ledger(data)
        report = scan_routed(data, codes).as_report()

        def deferred(code):
            local = report.for_subjects(ledger, [code])
            return {item.label for item in local.coverage if item.kind == "deferred"}

        global_check = "CAS00_GL_VOUCHER_BALANCE"
        self.assertEqual(deferred("1122"), {global_check, "CAS22_TB_AR_ALLOWANCE_EXCEEDS_GROSS"})
        self.assertEqual(deferred("6001"), {global_check, "CAS00_TB_POST_CLOSE_PNL"})
        self.assertEqual(deferred("1601"), {global_check})
        self.assertEqual(report.for_subjects(ledger, codes).coverage, report.coverage)

    def test_unmatched_stub_and_empty_module_are_not_counted_as_findings(self):
        codes = ("UNKNOWN", "1481", "1002")
        data = StandardData(tuple(balance(code) for code in codes), ())
        report = scan_routed(data, codes, complete_vouchers=True, period_closed=True).as_report()
        self.assertEqual(report.findings, ())
        ledger = Ledger(data)
        for code, kind, label in (("UNKNOWN", "unmatched", "未匹配科目"), ("1481", "stub", "CAS42"),
                                  ("1002", "manual", "CAS31")):
            with self.subTest(code=code), closing(Workbook()) as book:
                local = report.for_subjects(ledger, (code,))
                self.assertIn((kind, label), {(item.kind, item.label) for item in local.coverage})
                self.assertTrue(all(item.scope_codes == (code,) for item in local.coverage))
                local.write(book)
                sheet = book[CAS_SHEET]
                self.assertEqual(sheet["B3"].value, 0)
                self.assertEqual(sheet["A8"].value, "待人工复核范围")
                self.assertIn(code, sheet["C9"].value)
                self.assertEqual(sheet.auto_filter.ref, "A5:K5")

    def test_partial_allowance_evidence_stays_with_the_affected_gross_accounts(self):
        data = StandardData((balance("1122"), balance("1231", credit=Decimal("12.00")), balance("1601")), ())
        report = scan_routed(data, ("1122", "1601"), complete_vouchers=True,
                             account_pairs={"1231": ("1121", "1122")}).as_report()
        ledger = Ledger(data)
        ar = report.for_subjects(ledger, ("1122",))
        gap, = (item for item in ar.coverage if item.kind == "deferred")
        self.assertEqual(gap.scope_codes, ("1122",))
        self.assertIn("缺少原值", gap.reason)
        self.assertFalse(any(item.kind == "deferred" for item in report.for_subjects(ledger, ("1601",)).coverage))

    def test_report_distributes_evidence_even_if_the_position_label_changes(self):
        data = StandardData((balance("1002", credit=Decimal("12.00")), balance("1601")), ())
        ledger = Ledger(data)
        report = CasReport(*scan_tb(data.tb, "1122"))
        finding, = report.findings
        updated = replace(report, findings=(replace(finding, position="合成位置"),))
        self.assertFalse(updated.for_subjects(ledger, ("1601",)).findings)
        self.assertEqual(updated.for_subjects(ledger, ("1002",)).findings, updated.findings)

    def test_two_observations_generate_one_master_candidate_per_source(self):
        credit = Decimal("12.00")
        data = StandardData(tuple(balance("1122", credit=credit, party=name) for name in ("甲", "乙")), ())
        groups = tuple(CounterpartyGroup("1122", name, f"标准科目余额表!{line}", -credit, "debit")
                       for line, name in enumerate(("甲", "乙"), 2))
        routed = scan_routed(data, ("1122",)).as_report()
        report = routed.merge(*scan_counterparties(groups, "1122", quantify=False))
        self.assertEqual(len(report.findings), 4)
        self.assertEqual(len(report.proposals()), 2)
        with closing(Workbook()) as book:
            build_master(book, Ledger(data), {"1122": "1122"}, report.proposals(), None)
            report.write(book)
            self.assertEqual(book[CAS_SHEET]["B3"].value, 4)
            self.assertEqual(book[PROPOSALS].max_row, 7)
            self.assertEqual([cell.value for cell in book[PROPOSALS]["A"][5:]], ["标准科目余额表第2行", "标准科目余额表第3行"])
            self.assertIsNone(book[PROPOSALS]["G6"].value)

    def test_master_reports_cross_subject_voucher_once_and_identifies_the_source(self):
        entries = (StandardGL(date(2026, 1, 1), "V1", "", "6001", Decimal("12.00"), ZERO, ""),
                   StandardGL(date(2026, 1, 1), "V1", "", "1122", ZERO, Decimal("11.00"), ""))
        data = StandardData((balance("6001"), balance("1122")), entries)
        report = scan_routed(data, ("1122", "6001"), complete_vouchers=True).as_report()
        ledger = Ledger(data)
        for codes in (("1122",), ("6001",), ("1122", "6001")):
            self.assertEqual(len(report.for_subjects(ledger, codes).findings), 1)
        with closing(Workbook()) as book:
            report.write(book)
            self.assertNotIn("科目底稿的序时账", book[CAS_SHEET]["A4"].value)
        with closing(Workbook()) as book:
            report.write(book, master=True)
            self.assertEqual(book[CAS_SHEET]["B3"].value, 1)
            self.assertIn("科目底稿的序时账", book[CAS_SHEET]["A4"].value)

    def test_group_replaces_only_its_own_matching_detail_proposals(self):
        rows = tuple(balance("1122", credit=Decimal(amount), party=party)
                     for amount, party in (("8.00", "甲"), ("7.00", "乙"), ("3.00", "甲")))
        data = StandardData(rows, ())
        writer = Mock()
        writer.reserve.return_value = Mock(first=6, total=8, width=7, column=1)
        filler = CounterpartyTB(writer, Ledger(data), ("1122",), "debit")
        filler.fill_detail()
        report = scan_routed(data, ("1122",)).as_report()
        other = replace(report.findings[0], credit="另一建议")
        report = report.merge(*scan_counterparties(filler.counterparty_groups, "1122", quantify=False))
        report = report.merge({}, (other,))
        self.assertEqual(len(report.findings), 6)
        candidates = report.proposals()
        self.assertEqual(len(candidates), 3)
        self.assertIn(other, candidates)
        self.assertEqual({item.group_sources: item.balance for item in candidates if item.group_sources},
                         {("标准科目余额表!2", "标准科目余额表!4"): Decimal("-11.00"), ("标准科目余额表!3",): Decimal("-7.00")})

    def test_master_includes_unselected_voucher_evidence_without_unselected_proposals(self):
        entries = (StandardGL(date(2026, 1, 1), "V1", "", "6001", ZERO, Decimal("11.00"), ""),)
        data = StandardData((balance("6001", credit=Decimal("11.00")), balance("1122")), entries)
        report = scan_routed(data, ("1122",), complete_vouchers=True, period_closed=True).as_report()
        ledger = Ledger(data)
        self.assertEqual(len(report.findings), 2)
        self.assertFalse(report.for_subjects(ledger, ("1122",)).findings)
        master = report.for_subjects(ledger, ("1122",), master=True)
        self.assertEqual([item.rule_id for item in master.findings], ["CAS00_GL_VOUCHER_BALANCE"])
        self.assertFalse(master.proposals())

    def test_named_parent_does_not_verify_the_name_of_a_child_record(self):
        rule_id = "CAS21_TB_RIGHT_OF_USE_ASSET_DIRECTION"
        codes = ("1601.01", "1601.02", "1002")
        tb = tuple(replace(balance(code, credit=Decimal("1.00")), level=2) for code in codes[:2])
        data = StandardData((*tb, balance("1002")), ())
        names = {"1601": "使用权资产", "1601.02": "使用权资产"}
        scan = scan_routed(data, codes, account_names=names, complete_vouchers=True)
        self.assertEqual([(item.rule_id, item.scope_codes) for item in scan.findings], [(rule_id, ("1601.02",))])
        self.assertIn(rule_id, scan.deferred_rule_ids)
        gap, = (item for item in scan.coverage if item.label == rule_id)
        self.assertEqual(gap.scope_codes, ("1601.01",))
        self.assertIn("上级科目 1601", gap.reason)
        report = scan.as_report().for_subjects(Ledger(data), ("1601.01",))
        with closing(Workbook()) as book:
            report.write(book)
            self.assertEqual(book[CAS_SHEET]["B3"].value, 0)
            self.assertEqual(book[CAS_SHEET]["A9"].value, "使用权资产原价余额方向")
            self.assertIn("1601.01", book[CAS_SHEET]["C9"].value)
        with_parent = replace(data, tb=(balance("1601"), *data.tb))
        confirmed = scan_routed(with_parent, ("1601", *codes), account_names=names, complete_vouchers=True)
        self.assertNotIn(rule_id, confirmed.deferred_rule_ids)

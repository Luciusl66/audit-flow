"""Summarize booked notes receivable by the two classes in the reviewed template."""

from collections import defaultdict
from dataclasses import dataclass
from itertools import chain
import re

from core.blueprint import matches_code
from core.excel_writer import literal
from core.fillers.base_filler import BalanceCheck, SubjectLayout
from core.schema import TB_SHEET, ZERO
from core.validation import turnover_issues


CLASSES = ("银行承兑汇票", "商业承兑汇票")
CLASS_NAMES = dict(zip((*CLASSES, "银行承兑", "商业承兑"), CLASSES * 2, strict=True))
ALLOWANCE_NAMES = {"坏账准备", "应收票据坏账准备"}
GROSS, ALLOWANCE = "账面余额", "坏账准备"
NO_AMOUNTS = (ZERO,) * 4
SOURCE_HEADERS = (
    "标准余额表行号", "科目编码", "科目名称", "辅助核算", "账面项目", "票据类别", "明细行号",
    "期初借方净额", "本期借方", "本期贷方", "期末借方净额",
)


def sum_amounts(records):
    return tuple(sum(column, ZERO) for column in zip(NO_AMOUNTS, *records, strict=True))


def amounts(row):
    return row.open_debit - row.open_credit, row.period_debit, row.period_credit, row.close_debit - row.close_credit


def account_parts(ledger, code):
    return {part.strip() for part in re.split(r"[.／/－—-]", ledger.name(code))}


def category(ledger, row):
    names = {row.aux_name}
    code = row.account_code
    while code is not None:
        names.update(account_parts(ledger, code))
        code = ledger.parents.get(code)
    found = {CLASS_NAMES[name] for name in names & CLASS_NAMES.keys()}
    return next(iter(found)) if len(found) == 1 else None


@dataclass(frozen=True)
class NotesLayout(SubjectLayout):
    sources: tuple
    warnings: tuple

    def write_sources(self, book):
        sheet = book.create_sheet("应收票据刷数来源")
        sheet.append(SOURCE_HEADERS)
        for row, source in enumerate(self.sources, 2):
            for col, value in enumerate(source, 1):
                cell = sheet.cell(row, col)
                literal(cell, value)
                if col >= 8:
                    cell.number_format = "#,##0.00;[Red](#,##0.00)"
        sheet.freeze_panes = "D2"
        sheet.auto_filter.ref = sheet.dimensions
        for column, width in zip("ABCDEFGHIJK", (20, 16, 28, 28, 14, 20, 14, 18, 18, 18, 18), strict=True):
            sheet.column_dimensions[column].width = width


class NotesReceivable:
    def __init__(self, writer, ledger, codes, normal_balance):
        self.writer, self.ledger, self.codes = writer, ledger, codes

    def collect(self):
        ledger = self.ledger
        gross_roots = {code for code in self.codes if matches_code(code, self.writer.blueprint.account_codes)}
        provisions = set(self.codes) - gross_roots
        groups, issues, sources = defaultdict(list), [], []
        for root in self.codes:
            by_code = {}
            codes = {row.account_code for _, row in ledger.members[root]}
            for code in sorted(codes, key=len):
                scope = by_code.get(ledger.parents.get(code))
                if scope is None and (root in provisions or account_parts(ledger, code) & ALLOWANCE_NAMES):
                    scope = code
                    provisions.add(code)
                by_code[code] = scope
            for line, row in ledger.leaves[root]:
                value = amounts(row)
                part = ALLOWANCE if by_code[row.account_code] else GROSS
                kind = category(ledger, row)
                index = CLASSES.index(kind) if kind else None
                if kind:
                    groups[part, kind].append(value)
                elif any(value):
                    issues.append((f"{TB_SHEET}!A{line}", "票据类别缺失或存在冲突，相关金额留待核对。", None))
                base = 10 if part == GROSS else 15
                sources.append((line, row.account_code, row.account_name, row.aux_name, part, kind,
                                base + index if index is not None else None, *value))
        return gross_roots, provisions, groups, issues, tuple(sources)

    def control(self, scopes):
        ledger = self.ledger
        lines = chain.from_iterable(ledger.current.controls[code] for code in scopes)
        return sum_amounts(amounts(ledger.data.tb[line - 2]) for line in lines)

    def populate(self):
        writer, ledger = self.writer, self.ledger
        guide, detail = (writer.blueprint.role(role) for role in ("summary", "detail"))
        gross_roots, provisions, groups, issues, sources = self.collect()
        checks, warnings = [], []

        def check(spec, address, amount, message):
            checks.append(BalanceCheck((spec.name, address), amount, message))

        def rollup(group, offset, detail_row, guide_row, sign):
            booked = sum_amounts(groups.get((group, CLASSES[offset]), ()))
            if (group, CLASSES[offset]) in groups:
                writer.amounts(detail, detail_row, booked[:3])
                writer.amounts(guide, guide_row, (sign * booked[0], sign * booked[3]))
            check(detail, f"E{detail_row}", booked[3], "票据分类明细期末滚动与余额表不一致")
            check(guide, f"E{guide_row}", sign * booked[3], "导引表票据分类余额与明细表不一致")
            return booked

        net_complete = True
        for offset, kind in enumerate(CLASSES):
            gross = rollup(GROSS, offset, 10 + offset, 9 + offset, 1)
            provision = rollup(ALLOWANCE, offset, 15 + offset, 14 + offset, -1)
            have_gross, have_provision = (group in groups for group in ((GROSS, kind), (ALLOWANCE, kind)))
            net_row = 20 + offset
            if have_gross and have_provision:
                net = sum_amounts((gross, provision))
                writer.amounts(detail, net_row, net[:3])
                check(detail, f"E{net_row}", net[3], "明细表票据净额与余额表不一致")
                check(guide, f"E{19 + offset}", net[3], "导引表票据净额与明细表不一致")
            elif have_gross or have_provision:
                net_complete = False
                warnings.append((kind, "缺少同类票据原值或准备的账表依据，明细表账面价值输入留空。导引表按原公式显示的差额待复核。"))
            else:
                warnings.append((kind, "科目余额表缺少该票据类别的可归集明细，该类输入留空。"))
        if not provisions:
            warnings.append((ALLOWANCE, "未取得可单独归属应收票据的坏账准备科目依据，准备输入留空。"))
        if not net_complete or not provisions:
            warnings.append(("账面价值", "原模板会将空白输入按零参与公式计算，显示结果须结合已取得的账表依据复核。"))

        nested = {code for code in provisions if ledger.owner(code) in gross_roots}
        gross_control = tuple(a - b for a, b in zip(self.control(gross_roots), self.control(nested), strict=True))
        provision_control = self.control(provisions)
        for amount_vector, detail_row, guide_row, sign in (
            (gross_control, 12, 11, 1), (provision_control, 17, 16, -1),
        ):
            for col, amount in zip("BCDE", amount_vector, strict=True):
                check(detail, f"{col}{detail_row}", amount, "票据明细合计与 TB 控制数不一致")
            for col, index in (("B", 0), ("C", 3)):
                check(guide, f"{col}{guide_row}", sign * amount_vector[index], "票据导引合计与 TB 控制数不一致")
        if net_complete and provisions:
            net_control = sum_amounts((gross_control, provision_control))
            for col, amount in zip("BCDE", net_control, strict=True):
                check(detail, f"{col}22", amount, "账面价值合计与 TB 控制数不一致")
            check(guide, "C21", net_control[3], "导引表账面价值与 TB 控制数不一致")
        issues.extend(turnover_issues(ledger, self.codes))
        issues.extend(ledger.grain_issues(set(self.codes)))
        return NotesLayout(frozenset(check.position for check in checks), tuple(checks), tuple(issues),
                           ((guide.name, "C11"), (detail.name, "E12"), gross_control[3]), (), sources, tuple(warnings))

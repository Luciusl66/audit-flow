"""Fill original counterparty schedules with booked amounts and supplied ageing evidence."""

from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal

from openpyxl.utils import column_index_from_string

from core.blueprint import matches_code
from core.excel_writer import literal
from core.fillers.base_filler import BalanceCheck, SubjectLayout
from core.schema import (
    AR_BUCKETS, PREPAYMENT_BUCKETS, TB_SHEET, ZERO, AuditError, ReceivableEvidence, StandardTB, amount_value, text_value,
)
from core.validation import turnover_issues
from core.workpaper_data import AMOUNT_FORMAT


SOURCE_HEADERS = (
    "标准余额表行号", "科目编码", "科目名称", "辅助核算", "单位编码", "账面项目", "明细表行号",
    "期初净额", "本期借方", "本期贷方", "期末净额",
)


def balances(tb_row):
    return (tb_row.open_debit - tb_row.open_credit, tb_row.period_debit, tb_row.period_credit,
            tb_row.close_debit - tb_row.close_credit)


def totals(vectors, width=4):
    result = [ZERO] * width
    for vector in vectors:
        for index, value in enumerate(vector):
            result[index] += value
    return tuple(result)


@dataclass(frozen=True)
class BookedRow:
    line: int
    source: StandardTB
    evidence: ReceivableEvidence
    provision: bool

    @property
    def amounts(self):
        return balances(self.source)

    def age(self, period):
        return self.evidence.opening if period == 0 else self.evidence.closing


def aging_total(rows, period):
    vectors = tuple(row.age(period) for row in rows)
    if not vectors or None in vectors:
        return None
    return totals(vectors, len(vectors[0]))


@dataclass(frozen=True)
class ReceivableLayout(SubjectLayout):
    sources: tuple
    warnings: tuple
    source_sheet: str
    source_headers: tuple

    def write_sources(self, book):
        sheet = book.create_sheet(self.source_sheet)
        sheet.append(self.source_headers)
        for row, record in enumerate(self.sources, 2):
            for col, value in enumerate(record, 1):
                cell = sheet.cell(row, col)
                literal(cell, value)
                if isinstance(value, Decimal):
                    cell.number_format = AMOUNT_FORMAT
        sheet.freeze_panes = "H2"
        sheet.auto_filter.ref = sheet.dimensions
        for column, width in zip("ABCDEFG", (20, 17, 26, 26, 17, 14, 15), strict=True):
            sheet.column_dimensions[column].width = width


class ReceivableOriginal:
    buckets = AR_BUCKETS
    provision_names = {"坏账准备", "应收账款坏账准备"}
    movement_columns = "GHIJ"
    age_columns = "NOPQRST"
    gross_total, provision_total, net_total = 15, 24, 33
    nature_column = None

    def __init__(self, writer, ledger, codes, normal_balance):
        self.writer, self.ledger, self.codes = writer, ledger, codes
        self.checks, self.issues, self.warnings = [], [], []

    @property
    def evidence_by_line(self):
        return self.ledger.data.receivable_evidence or {}

    def check(self, spec, address, amount, message):
        self.checks.append(BalanceCheck((spec.name, address), amount, message))

    def evidence(self, line, source, provision):
        evidence = self.evidence_by_line.get(line, ReceivableEvidence())
        sign = -1 if provision else 1
        try:
            if not isinstance(evidence, ReceivableEvidence):
                raise ValueError
            party_code = text_value(evidence.party_code, optional=True) or None
            nature = text_value(evidence.nature, optional=True) if self.nature_column else None
            for vector, booked in zip((evidence.opening, evidence.closing), balances(source)[::3], strict=True):
                if vector is None:
                    continue
                if (not isinstance(vector, tuple) or len(vector) != len(self.buckets) or any(
                        not isinstance(amount, Decimal) or amount != amount_value(amount) for amount in vector)):
                    raise ValueError
                difference = sum(vector, ZERO) - sign * booked
                if difference:
                    self.issues.append((f"{TB_SHEET}!A{line}", "来源账龄分档的合计与同一余额表行不一致。", difference))
        except ValueError:
            raise AuditError(f"{TB_SHEET}第 {line} 行的客商编码、款项性质或账龄依据格式无效。") from None
        return ReceivableEvidence(party_code, evidence.opening, evidence.closing, nature or None)

    def collect(self):
        ledger = self.ledger
        gross_roots = {code for code in self.codes if matches_code(code, self.writer.blueprint.account_codes)}
        provisions = set(self.codes) - gross_roots
        rows = []
        for root in self.codes:
            scopes = {}
            codes = {row.account_code for _, row in ledger.members[root]}
            for code in sorted(codes, key=len):
                scope = scopes.get(ledger.parents.get(code))
                if scope is None and (root in provisions or ledger.name(code) in self.provision_names):
                    scope = code
                    provisions.add(code)
                scopes[code] = scope
            for line, source in ledger.leaves[root]:
                provision = scopes[source.account_code] is not None
                rows.append(BookedRow(line, source, self.evidence(line, source, provision), provision))
        return rows, gross_roots, provisions

    def control(self, codes):
        ledger = self.ledger
        return totals(balances(ledger.data.tb[line - 2]) for code in codes for line in ledger.current.controls[code])

    def fill_detail(self, detail, rows, gross_control):
        groups = defaultdict(list)
        for row in rows:
            code, name = row.evidence.party_code, row.source.aux_name
            groups[code, name, row.evidence.nature, None if code or name else row.source.account_code].append(row)
        first, end = detail.data.min_row, detail.data.max_row
        last = self.writer.expand_detail(detail, end, len(groups) - (end - first + 1))
        closing_col = self.movement_columns[-1]
        aging_col = self.age_columns[-1]
        placements = {}
        for target, ((code, name, nature, _), members) in enumerate(groups.items(), first):
            self.writer.inputs(detail, target, 2, (code, name))
            if self.nature_column:
                self.writer.inputs(detail, target, self.nature_column, (nature,))
            amounts = totals(row.amounts for row in members)
            self.writer.inputs(detail, target, column_index_from_string(self.movement_columns[0]), amounts[:3])
            self.check(detail, f"{closing_col}{target}", amounts[3], "客商明细期末滚转与余额表不一致")
            if (age := aging_total(members, 1)) is not None:
                self.writer.inputs(detail, target, column_index_from_string(self.age_columns[0]), age)
                self.check(detail, f"{aging_col}{target}", amounts[3], "客商期末账龄合计与明细余额不一致")
            placements.update((row.line, target) for row in members)
        total = last + 1
        for column, control in zip(self.movement_columns, gross_control, strict=True):
            self.check(detail, f"{column}{total}", control, "明细合计与余额表控制数不一致")
        if (age := aging_total(rows, 1)) is not None:
            for column, amount in zip(self.age_columns[:-1], age, strict=True):
                self.check(detail, f"{column}{total}", amount, "明细账龄分档与来源合计不一致")
            self.check(detail, f"{aging_col}{total}", gross_control[3], "明细期末账龄与账面余额不一致")
        if any(name is None for _, name, _, _ in groups):
            self.warnings.append((detail.name, "账表缺少部分客商名称，明细保留可核对的账面金额，名称留空。"))
        if any(code is None for code, _, _, _ in groups):
            self.warnings.append((detail.name, "账表缺少部分已确认的单位编码，编码留空。"))
        if self.nature_column and any(nature is None for _, _, nature, _ in groups):
            self.warnings.append((detail.name, "部分款项性质缺少来源，相关输入留空。"))
        return total, placements

    def fill_guide(self, guide, rows, raw, provision_rows, provision_control):
        complete = {}
        for part, source_rows, total_row, control, sign in (
            ("账面余额", rows, self.gross_total, raw, 1),
            ("坏账准备", provision_rows, self.provision_total, provision_control, -1),
        ):
            start = total_row - len(self.buckets)
            for period, col, control_index, label in ((0, 2, 0, "期初"), (1, 3, 3, "期末")):
                values = aging_total(source_rows, period)
                complete[part, period] = values is not None
                if values is None:
                    self.warnings.append((guide.name, f"{part}{label}缺少与余额表勾稽的完整账龄依据，导引分档输入留空。"))
                    continue
                letter = "BC"[period]
                for offset, value in enumerate(values):
                    self.writer.inputs(guide, start + offset, col, (value,))
                    if period == 1:
                        self.check(guide, f"E{start + offset}", value, "导引期末账龄分档与来源不一致")
                self.check(guide, f"{letter}{total_row}", sign * control[control_index], "导引分档合计与余额表不一致")
        for period, col, index in ((0, "B", 0), (1, "C", 3)):
            if complete["账面余额", period] and complete["坏账准备", period]:
                self.check(guide, f"{col}{self.net_total}", raw[index] + provision_control[index], "导引账面价值与入账余额不一致")
        if not all(complete.values()):
            self.warnings.append((guide.name, "账面价值原公式会将空白准备或账面余额视为零，缺少分档依据的期间有待核对。"))
        return complete["账面余额", 1]

    def populate(self):
        writer, ledger = self.writer, self.ledger
        guide, detail = (writer.blueprint.role(role) for role in ("summary", "detail"))
        all_rows, gross_roots, provisions = self.collect()
        gross = [row for row in all_rows if not row.provision]
        provision = [row for row in all_rows if row.provision]
        nested = {code for code in provisions if ledger.owner(code) in gross_roots}
        gross_control = tuple(a - b for a, b in zip(self.control(gross_roots), self.control(nested), strict=True))
        provision_control = self.control(provisions)
        for label, observed, expected in zip(("期初", "借方", "贷方", "期末"),
                                             totals(row.amounts for row in provision), provision_control, strict=True):
            if observed != expected:
                self.issues.append((TB_SHEET, f"坏账准备来源{label}金额与账面控制数不一致。", observed - expected))
        total, placements = self.fill_detail(detail, gross, gross_control)
        guide_complete = self.fill_guide(guide, gross, gross_control, provision, provision_control)
        self.issues.extend(turnover_issues(ledger, self.codes))
        self.issues.extend(ledger.grain_issues(set(self.codes)))
        self.warnings.append((detail.name, "账龄检查和分类汇总沿用原公式。依据缺失时，零值、FALSE 或差异有待人工核对。"))
        if any(row.amounts[3] < ZERO for row in gross):
            self.warnings.append((detail.name, "有期末贷方余额按账面符号列示，重分类由审计人员另行核实。"))
        empty = (None,) * len(self.buckets)
        sources = tuple((row.line, row.source.account_code, row.source.account_name, row.source.aux_name,
                         row.evidence.party_code, "坏账准备" if row.provision else "账面余额",
                         placements.get(row.line), *row.amounts,
                         *(row.age(0) or empty), *(row.age(1) or empty),
                         *((row.evidence.nature,) if self.nature_column else ()))
                        for row in all_rows)
        headers = SOURCE_HEADERS + tuple(f"{period}{bucket}" for period in ("期初", "期末") for bucket in self.buckets)
        if self.nature_column:
            headers += ("款项性质",)
        comparison = ((guide.name, f"C{self.gross_total}") if guide_complete else None,
                      (detail.name, f"{self.movement_columns[-1]}{total}"), gross_control[3])
        return ReceivableLayout(frozenset(check.position for check in self.checks), tuple(self.checks),
                                tuple(self.issues), comparison, (), sources, tuple(self.warnings),
                                writer.blueprint.report_item + "刷数来源", headers)


class Prepayments(ReceivableOriginal):
    buckets = PREPAYMENT_BUCKETS
    provision_names = {"坏账准备", "预付账款坏账准备", "预付款项坏账准备"}
    movement_columns = "FGHI"
    age_columns = "MNOPQ"
    gross_total, provision_total, net_total = 13, 20, 27
    nature_column = 5

    @property
    def evidence_by_line(self):
        return self.ledger.data.prepayment_evidence or {}

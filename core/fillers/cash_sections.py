"""Load booked movements into the three original monetary-funds sections."""

from collections import defaultdict
from dataclasses import dataclass, replace

from core.accounts import ancestors
from core.cash_workpaper import DETAIL, GUIDE, SECTIONS, SOURCES, cash_category
from core.excel_writer import literal
from core.fillers.base_filler import BalanceCheck, SubjectLayout
from core.reconcile import check_excel
from core.schema import GL_SHEET, TB_SHEET, ZERO
from core.validation import turnover_issues
from core.workpaper_data import AMOUNT_FORMAT

LABELS = ("期初本位币", "本期借方", "本期贷方", "期末本位币")
SOURCE_HEADERS = ("明细表行号", "总账科目", "明细科目编码", "明细科目名称", "辅助核算",
                  "标准余额表行号", *LABELS)


def amounts(row):
    return row.open_debit - row.open_credit, row.period_debit, row.period_credit, row.close_debit - row.close_credit


def totals(data, lines):
    if not lines:
        return (ZERO,) * 4
    return tuple(sum(column, ZERO) for column in zip(*(amounts(data.tb[line - 2]) for line in lines), strict=True))


def auxiliary_issues(ledger, codes):
    """Compare GL by auxiliary key wherever the GL provides that dimension."""
    tb = defaultdict(dict)
    for code in codes:
        for line, row in ledger.leaves[code]:
            if row.aux_name is not None:
                tb[row.account_code].setdefault(row.aux_name, []).append(line)
    observed = defaultdict(lambda: defaultdict(list))
    for row in ledger.gl_rows(codes):
        if row.debit or row.credit:
            scope = next((c for c in (row.account_code, *ancestors(row.account_code))
                          if c in ledger.current.controls), None)
            if scope in tb:
                observed[scope][row.aux_name].append(row)
    for code, mappings in observed.items():
        named_keys = mappings.keys() - {""}
        if not named_keys:
            continue
        if "" in mappings:
            yield f"{GL_SHEET} / {code}", "部分序时账发生额缺少辅助核算，无法按辅助项目逐项对比", None
            continue
        for key in sorted(named_keys | tb[code].keys()):
            rows = mappings.get(key, ())
            expected = totals(ledger.data, tb[code].get(key, ()))[1:3]
            for side, field, amount in zip(("借方", "贷方"), ("debit", "credit"), expected, strict=True):
                difference = sum((getattr(row, field) for row in rows), ZERO) - amount
                if difference:
                    yield f"{GL_SHEET} / {code}", f"辅助核算本期{side}与科目余额表不一致", difference


def hierarchy_issues(ledger, codes):
    for root in codes:
        leaf_lines = defaultdict(list)
        for line, row in ledger.leaves[root]:
            code = row.account_code
            while code is not None:
                leaf_lines[code].append(line)
                code = ledger.parents.get(code)
        for code, leaves in leaf_lines.items():
            control = ledger.current.controls[code]
            if set(leaves) == set(control):
                continue
            for label, actual, expected in zip(LABELS, totals(ledger.data, leaves),
                                               totals(ledger.data, control), strict=True):
                if actual != expected:
                    yield f"{TB_SHEET} / {code}", f"明细{label}与同科目汇总不一致", actual - expected


def unrepresented_postings(ledger, roots):
    for code, rows in ledger.gl_by_root.items():
        if code not in roots and cash_category(code) and any(row.debit or row.credit for row in rows):
            yield f"{GL_SHEET} / {code}", "序时账有货币资金发生额，科目余额表缺少对应科目", None


@dataclass(frozen=True)
class CashLayout(SubjectLayout):
    sources: tuple
    empty_rate_positions: frozenset

    def check_health(self, actual, calculation):
        issues = tuple(item for item in calculation.issues
                       if not (item[0] in self.empty_rate_positions and item[1] == "#DIV/0!"))
        gate = check_excel(self, actual, replace(calculation, issues=issues))
        omitted = len(calculation.issues) - len(issues)
        if omitted:
            gate.add(DETAIL, f"原模板有 {omitted} 个汇率公式因原币金额为空而显示 #DIV/0!。", warning=True)
        return gate

    def write_sources(self, book):
        sheet = book.create_sheet(SOURCES)
        sheet.append(SOURCE_HEADERS)
        for row, record in enumerate(self.sources, 2):
            for column, value in enumerate(record, 1):
                cell = sheet.cell(row, column)
                literal(cell, value)
                if column >= 7:
                    cell.number_format = AMOUNT_FORMAT
        sheet.freeze_panes = "F2"
        sheet.auto_filter.ref = sheet.dimensions
        for column, width in zip("ABCDEFGHIJ", (14, 14, 18, 26, 26, 17, 16, 16, 16, 16), strict=True):
            sheet.column_dimensions[column].width = width


class CashSections:
    def __init__(self, writer, ledger, codes, normal_balance):
        self.writer, self.ledger, self.codes = writer, ledger, codes
        self.data = ledger.data

    def populate(self):
        writer, ledger = self.writer, self.ledger
        roots = defaultdict(list)
        for code in self.codes:
            roots[cash_category(code)].append(code)
        leaves = {category: tuple(record for code in codes for record in ledger.leaves[code])
                  for category, codes in roots.items()}
        writer.expand({code: len(rows) for code, rows in leaves.items()})
        checks, sources, empty_rates = [], [], set()
        for code, first, subtotal, guide_row in SECTIONS:
            first, subtotal = writer.moved_row(first), writer.moved_row(subtotal)
            records = []
            for row, (line, record) in enumerate(leaves.get(code, ()), first):
                opening, debit, credit, closing = amounts(record)
                records.append((opening, debit, credit))
                sources.append((row, code, record.account_code, record.account_name, record.aux_name,
                                line, opening, debit, credit, closing))
                checks.append(BalanceCheck((DETAIL, f"N{row}"), closing, "明细滚转与科目余额表期末不一致"))
            if records:
                writer.write_amounts(first, records)
            for row in range(first, subtotal):
                for column, denominator in zip("HMPT", "GLOS", strict=True):
                    original = writer.original_row(DETAIL, row)
                    # S is calculated from L and O, both outside the brush range.
                    columns = "LO" if denominator == "S" else denominator
                    if original is None or all(writer.template[DETAIL][f"{col}{original}"].value in (None, 0)
                                               for col in columns):
                        empty_rates.add(f"{DETAIL}!{column}{row}")
            lines = tuple(line for root in roots[code] for line in ledger.current.roots[root])
            expected = totals(self.data, lines)
            for column, label, amount in zip("IJKN", LABELS, expected, strict=True):
                checks.append(BalanceCheck((DETAIL, f"{column}{subtotal}"), amount, f"明细小计{label}与科目余额表不一致"))
            for column, amount in zip("BC", expected[::3], strict=True):
                checks.append(BalanceCheck((GUIDE, f"{column}{guide_row}"), amount, "导引表与科目余额表不一致"))
        aggregate = totals(self.data, tuple(line for code in self.codes for line in ledger.current.roots[code]))
        total_row = writer.moved_row(51)
        for column, label, amount in zip("IJKN", LABELS, aggregate, strict=True):
            checks.append(BalanceCheck((DETAIL, f"{column}{total_row}"), amount, f"明细合计{label}与科目余额表不一致"))
        checks.extend(BalanceCheck((GUIDE, f"{col}13"), amount, "导引表合计与科目余额表不一致")
                      for col, amount in zip("BC", aggregate[::3], strict=True))
        issues = (*hierarchy_issues(ledger, self.codes), *turnover_issues(ledger, self.codes),
                  *auxiliary_issues(ledger, self.codes), *unrepresented_postings(ledger, self.codes),
                  *ledger.grain_issues(set(self.codes)))
        return CashLayout(frozenset(writer.expected), tuple(checks), issues,
                          ((GUIDE, "C13"), (DETAIL, f"N{total_row}"), aggregate[3]), (),
                          tuple(sources), frozenset(empty_rates))

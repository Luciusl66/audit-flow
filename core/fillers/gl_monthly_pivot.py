"""Monthly signed turnover backed by Standard_GL and independently tied to TB."""

from collections import defaultdict

from core.accounts import amount_sides
from core.fillers.base_filler import BaseFiller, PERIOD, rounded, signed, total_formula
from core.schema import GL_SHEET, TB_SHEET, ZERO
from core.workpaper_data import ACCOUNT_KEY_PREFIX, raw_range, sum_by_key


class GLMonthlyPivot(BaseFiller):
    profit_gl = True

    def __init__(self, writer, ledger, codes, normal_balance):
        super().__init__(writer, ledger, codes, normal_balance)
        self.closing_sides = defaultdict(lambda: [ZERO, ZERO])
        for row in self.ledger.gl_rows(self.codes):
            if row.is_profit_close:
                amounts = self.closing_sides[self.ledger.owner(row.account_code)]
                amounts[0] += row.debit
                amounts[1] += row.credit

    def operating_sides(self, code):
        debit, credit = amount_sides(self.data.tb, self.ledger.current.roots[code], *PERIOD)
        close_debit, close_credit = self.closing_sides[code]
        return debit - close_debit, credit - close_credit

    def comparison_amount(self):
        return sum((signed(debit - credit, self.normal_balance) for debit, credit in
                    (self.operating_sides(code) for code in self.codes)), ZERO)

    def fill_summary(self):
        section = self.writer.reserve("summary", len(self.codes))
        aje_codes, aje_amounts = self.aje_scope()
        gl_count, tb_count = len(self.data.gl), len(self.data.tb)
        closing_filter = raw_range(GL_SHEET, "J", gl_count), "1"
        body = []
        for row, code in enumerate(self.codes, section.first):
            code_cell = section.cell(0, row)
            key = f'"{ACCOUNT_KEY_PREFIX}"&{code_cell}'
            posted = [sum_by_key(TB_SHEET, column, "M", key, tb_count) for column in "GH"]
            closing = [sum_by_key(GL_SHEET, column, "K", key, gl_count, *closing_filter) for column in "EF"]
            debit, credit = (section.cell(offset, row) for offset in (3, 4))
            positive, negative = (debit, credit) if self.normal_balance == "debit" else (credit, debit)
            current, adjustment = (section.cell(offset, row) for offset in (5, 6))
            body.append((code, self.ledger.name(code), None,
                         *(rounded(f"{gross}-{transfer}") for gross, transfer in zip(posted, closing, strict=True)),
                         rounded(f"{positive}-{negative}"),
                         rounded(f"SUMPRODUCT(--EXACT({aje_codes},{code_cell}),{aje_amounts})"),
                         rounded(f"{current}+{adjustment}"), None, None))
            expected_debit, expected_credit = self.operating_sides(code)
            self.control(section, 3, row, expected_debit, "经营借方与 TB 扣除结转后金额不一致")
            self.control(section, 4, row, expected_credit, "经营贷方与 TB 扣除结转后金额不一致")
            self.control(section, 5, row, signed(expected_debit - expected_credit, self.normal_balance),
                         "损益审定表与经营净发生额不一致")
            if len(self.ledger.current.exact.get((code, None), ())) > 1:
                self.issues.append((f"{TB_SHEET} / {code}", "同一总账科目存在多条无辅助核算的汇总行", None))
        self.fill_section(section, body, [None, None, None, *(total_formula(section, i) for i in range(3, 8)), None, None])
        self.control(section, self.comparison_column, section.total, self.comparison_amount(), "审定表合计与经营净发生额不一致")
        return section

    def fill_detail(self):
        codes = {row.account_code for root in self.codes for _, row in self.ledger.leaves[root]}
        monthly = defaultdict(lambda: ZERO)
        years = set()
        for row in self.ledger.gl_rows(self.codes):
            code = row.account_code
            years.add(row.date.year)
            if not row.is_profit_close:
                codes.add(code)
                monthly[code, row.date.month] += signed(row.debit - row.credit, self.normal_balance)
        if len(years) > 1:
            self.issues.append((GL_SHEET, "损益月度透视须使用同一年度序时账", None))
        section = self.writer.reserve("detail", len(codes))
        body = []
        gl_count = len(self.data.gl)
        dr, cr = "EF" if self.normal_balance == "debit" else "FE"
        for row, code in enumerate(sorted(codes), section.first):
            key = f'"{ACCOUNT_KEY_PREFIX}"&{section.cell(0, row)}'
            values = []
            for month in range(1, 13):
                criteria = raw_range(GL_SHEET, "I", gl_count), str(month), raw_range(GL_SHEET, "J", gl_count), "0"
                d, c = (sum_by_key(GL_SHEET, column, "H", key, gl_count, *criteria) for column in (dr, cr))
                values.append(rounded(f"{d}-{c}"))
                self.control(section, month + 1, row, monthly[code, month], "月份公式与 GL 发生额不一致")
            annual = rounded(f"SUM({section.cell(2, row)}:{section.cell(13, row)})")
            full = section.cell(14, section.total, fixed=True)
            ratio = f'=IF({full}=0,"",{section.cell(14, row)}/{full})'
            body.append((code, self.ledger.name(code), *values, annual, ratio))
        totals = [None, None, *(total_formula(section, offset) for offset in range(2, 15)),
                  f"=SUM({section.cell(15, section.first)}:{section.cell(15, section.total - 1)})"]
        self.fill_section(section, body, totals)
        self.control(section, 14, section.total, self.comparison_amount(), "GL 经营净发生额与 TB 扣除结转后金额不一致")
        return section.position(14, section.total)

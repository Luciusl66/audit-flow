"""Adapter using the exact generic headers in the supplied mock profiles."""

from collections import defaultdict
from dataclasses import replace

from adapters.base_adapter import BaseAdapter, convert_rows, mapped_rows, source_rows
from core.schema import (
    PRIOR_AMOUNT_FIELDS, StandardData, StandardGL, StandardPriorTB, StandardTB, TB_AMOUNT_FIELDS, account_code, account_level,
    amount_value, date_value, direction_value, optional_text, text_value,
)

TB_COLUMNS = {
    "account_code": "科目编码", "account_name": "科目名称", "level": "科目级次", "direction": "余额方向",
    "open_debit": "期初借方", "open_credit": "期初贷方",
    "period_debit": "本期借方", "period_credit": "本期贷方",
    "close_debit": "期末借方", "close_credit": "期末贷方", "aux_name": "往来单位",
}
GL_COLUMNS = {
    "date": "记账日期", "voucher_no": "凭证号", "summary": "摘要", "account_code": "科目编码",
    "debit": "借方金额", "credit": "贷方金额", "aux_name": "往来单位",
}
PRIOR_TB_COLUMNS = {
    "account_code": "科目编码", "account_name": "科目名称",
    "prior_audited_debit": "上年审定借方", "prior_audited_credit": "上年审定贷方",
    "aux_name": "往来单位",
}


def auxiliary(value):
    return optional_text(value) or None


def gl_amount(value):
    return amount_value(value, optional=True)


def profit_close(value):
    stage = text_value(value)
    if stage not in {"经营", "损益结转", "年度结转"}:
        raise ValueError
    return stage == "损益结转"


def classify_legacy_gl(records):
    """Recognize transfers between class 6 accounts and 4103 in this demo chart."""
    groups = defaultdict(list)
    for row in records:
        groups[row.date, row.voucher_no].append(row)
    closing = set()
    for voucher, rows in groups.items():
        codes = {row.account_code.split(".", 1)[0] for row in rows}
        if ("4103" in codes and len(codes) > 1 and all(code.startswith("6") for code in codes - {"4103"})
                and sum(row.debit - row.credit for row in rows) == 0):
            closing.add(voucher)
    return tuple(replace(row, is_profit_close=True) if (row.date, row.voucher_no) in closing else row
                 for row in records)


class Adapter(BaseAdapter):
    ar_account = "1122"
    tb_columns = TB_COLUMNS
    gl_columns = GL_COLUMNS
    blank_gl_amounts_are_zero = True
    # In this synthetic chart, 1231 covers trade receivables (1122) only. For a real
    # chart, use a mapping such as {"1231": ("1122",)} after the data owner confirms the scope.
    cas_allowance_pairs = {}

    def convert_prior_tb(self, prior_tb_path):
        types = {"account_code": account_code, "account_name": text_value, "aux_name": auxiliary,
                 **dict.fromkeys(PRIOR_AMOUNT_FIELDS, amount_value)}
        with source_rows(prior_tb_path, self.prior_tb_source) as rows:
            selected = mapped_rows(rows, PRIOR_TB_COLUMNS, "上年审定数", self.prior_tb_source.header_row,
                                   optional_fields=("aux_name",))
            return tuple(StandardPriorTB(**row) for row in convert_rows(selected, types, "上年审定数"))

    def transform(self, tb_path, gl_path):
        tb_types = {
            "account_code": account_code, "account_name": text_value, "level": account_level,
            "direction": direction_value, "aux_name": auxiliary,
            **dict.fromkeys(TB_AMOUNT_FIELDS, amount_value),
        }
        gl_types = {
            "date": date_value, "voucher_no": text_value, "summary": optional_text,
            "account_code": account_code, "debit": gl_amount, "credit": gl_amount, "aux_name": optional_text,
            "is_profit_close": profit_close,
        }
        with source_rows(tb_path, self.tb_source) as rows:
            selected = mapped_rows(rows, self.tb_columns, "TB", self.tb_source.header_row)
            tb = tuple(StandardTB(**row) for row in convert_rows(selected, tb_types, "TB"))
        with source_rows(gl_path, self.gl_source) as rows:
            selected = mapped_rows(rows, {**self.gl_columns, "is_profit_close": "业务阶段"}, "GL",
                                   self.gl_source.header_row, optional_fields=("is_profit_close",))
            normalized = convert_rows(selected, gl_types, "GL")
            first = next(normalized, None)
            if first is None:
                return StandardData(tb, ())
            gl = (StandardGL(**first), *(StandardGL(**row) for row in normalized))
            if "is_profit_close" not in first:
                gl = classify_legacy_gl(gl)
        return StandardData(tb, gl)

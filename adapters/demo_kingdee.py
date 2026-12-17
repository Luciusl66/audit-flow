"""Adapter using the exact generic headers in the supplied mock profiles."""

from collections import defaultdict
from dataclasses import replace

from adapters.base_adapter import BaseAdapter, convert_rows, mapped_rows, source_rows
from core.schema import (
    AR_BUCKETS, PREPAYMENT_BUCKETS, PRIOR_AMOUNT_FIELDS, AuditError, ReceivableEvidence, StandardData, StandardGL,
    StandardPriorTB, StandardTB,
    TB_AMOUNT_FIELDS, account_code, account_level, amount_value, date_value, direction_value, optional_text, text_value,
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
OPEN_AGING = tuple(f"ar_open_{index}" for index in range(6))
CLOSE_AGING = tuple(f"ar_close_{index}" for index in range(6))
AR_COLUMNS = {"party_code": "应收单位编码",
              **dict(zip(OPEN_AGING, (f"应收期初{label}" for label in AR_BUCKETS), strict=True)),
              **dict(zip(CLOSE_AGING, (f"应收期末{label}" for label in AR_BUCKETS), strict=True))}
PREPAY_OPEN = tuple(f"prepay_open_{i}" for i in range(len(PREPAYMENT_BUCKETS)))
PREPAY_CLOSE = tuple(f"prepay_close_{i}" for i in range(len(PREPAYMENT_BUCKETS)))
PREPAY_COLUMNS = {
    "supplier_code": "预付单位编码", "prepay_nature": "预付款项性质",
    **dict(zip(PREPAY_OPEN, (f"预付期初{label}" for label in PREPAYMENT_BUCKETS), strict=True)),
    **dict(zip(PREPAY_CLOSE, (f"预付期末{label}" for label in PREPAYMENT_BUCKETS), strict=True)),
}


def auxiliary(value):
    return optional_text(value) or None


def aging_amount(value):
    return None if value is None or isinstance(value, str) and not value.strip() else amount_value(value)


def aging_vector(row, fields, line):
    values = tuple(row.pop(field, None) for field in fields)
    if all(value is None for value in values):
        return None
    if any(value is None for value in values):
        raise AuditError(f"TB 第 {line} 行的账龄分档不完整。请提供同一期间的 {len(fields)} 档纯值金额。")
    return values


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
            "party_code": auxiliary,
            "supplier_code": auxiliary,
            "prepay_nature": auxiliary,
            **dict.fromkeys((*OPEN_AGING, *CLOSE_AGING, *PREPAY_OPEN, *PREPAY_CLOSE), aging_amount),
        }
        gl_types = {
            "date": date_value, "voucher_no": text_value, "summary": optional_text,
            "account_code": account_code, "debit": gl_amount, "credit": gl_amount, "aux_name": optional_text,
            "is_profit_close": profit_close,
        }
        evidence, prepayments, tb_rows = {}, {}, []
        optional = AR_COLUMNS | PREPAY_COLUMNS
        with source_rows(tb_path, self.tb_source) as rows:
            selected = mapped_rows(rows, self.tb_columns | optional, "TB", self.tb_source.header_row,
                                   optional_fields=optional)
            for line, mapped in selected:
                row, = convert_rows(((line, mapped),), tb_types, "TB")
                details = ReceivableEvidence(row.pop("party_code", None), aging_vector(row, OPEN_AGING, line),
                                             aging_vector(row, CLOSE_AGING, line))
                if details.party_code is not None or details.opening is not None or details.closing is not None:
                    evidence[len(tb_rows) + 2] = details
                if not PREPAY_COLUMNS.keys().isdisjoint(row):
                    prepay = ReceivableEvidence(row.pop("supplier_code", None), aging_vector(row, PREPAY_OPEN, line),
                                                aging_vector(row, PREPAY_CLOSE, line), row.pop("prepay_nature", None))
                    if prepay != ReceivableEvidence():
                        prepayments[len(tb_rows) + 2] = prepay
                tb_rows.append(StandardTB(**row))
        tb = tuple(tb_rows)
        with source_rows(gl_path, self.gl_source) as rows:
            selected = mapped_rows(rows, {**self.gl_columns, "is_profit_close": "业务阶段"}, "GL",
                                   self.gl_source.header_row, optional_fields=("is_profit_close",))
            normalized = convert_rows(selected, gl_types, "GL")
            first = next(normalized, None)
            if first is None:
                return StandardData(tb, (), receivable_evidence=evidence or None, prepayment_evidence=prepayments or None)
            gl = (StandardGL(**first), *(StandardGL(**row) for row in normalized))
            if "is_profit_close" not in first:
                gl = classify_legacy_gl(gl)
        return StandardData(tb, gl, receivable_evidence=evidence or None, prepayment_evidence=prepayments or None)

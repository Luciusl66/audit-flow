"""Chinese labels for user-facing workbooks and run reports."""

import re

from openpyxl.utils.cell import column_index_from_string


STATUS_TEXT = {"PASS": "通过", "FAILED": "未通过", "SKIPPED": "未执行"}

FIELD_LABELS = {
    "account_code": "科目编码", "account_name": "科目名称", "level": "科目级次", "direction": "余额方向",
    "open_debit": "期初借方", "open_credit": "期初贷方", "period_debit": "本期借方", "period_credit": "本期贷方",
    "close_debit": "期末借方", "close_credit": "期末贷方", "aux_name": "辅助核算", "account_key": "科目匹配键",
    "balance_key": "余额匹配键", "detail_key": "明细匹配键", "prior_audited_debit": "上年审定借方",
    "prior_audited_credit": "上年审定贷方", "date": "记账日期", "voucher_no": "凭证号", "summary": "摘要",
    "debit": "借方发生额", "credit": "贷方发生额", "month": "月份", "is_profit_close": "损益结转标记",
    "owner_key": "总账归属键",
}

RECALC_ENGINES = {"xlwings": "电子表格原生重算", "libreoffice": "办公套件重算",
                  "mock": "模拟重算", "none": "未重算", "unavailable": "重算不可用"}

_TERMS = {
    "Master TB": "项目总试算平衡表", "Master_TB": "项目总试算平衡表",
    "Raw_TB": "标准科目余额表", "Standard_TB": "标准科目余额表",
    "Standard_GL": "标准序时账", "Raw_Prior_TB": "标准上年审定余额表",
    "TB": "科目余额表", "GL": "序时账", "AJE": "审计调整", "RJE": "重分类调整", "ECL": "预期信用损失",
    "IPO": "首次公开发行", "U-Key": "网银安全密钥", "Word": "文字文档", "word": "文字文档",
    "Excel": "电子表格", "xlwings": "电子表格原生重算", "libreoffice": "办公套件重算", "soffice": "办公套件程序",
    "#REF!": "引用无效", "#VALUE!": "数值类型错误", "#N/A": "结果不可用", "#NAME?": "名称无效",
    "#DIV/0!": "除数为零", "#NUM!": "数值无效", "#NULL!": "范围交集为空", "#SPILL!": "结果溢出",
    "#CALC!": "计算错误", "#GETTING_DATA": "正在获取数据",
}
_TERM_PATTERN = re.compile(r"(?<![A-Za-z0-9_])(?:" + "|".join(
    re.escape(key) for key in sorted(_TERMS, key=len, reverse=True)) + r")(?![A-Za-z0-9_])")
_CELL_POSITION = re.compile(r"([\u3400-\u9fff][\u3400-\u9fff（）0-9]*)!([A-Z]{0,3})([1-9][0-9]*)(?![A-Za-z0-9])")


def field_labels(fields):
    return tuple(FIELD_LABELS[field] for field in fields)


def explanation(text):
    """Translate generated descriptions and technical markers without rewriting source data."""
    return _TERM_PATTERN.sub(lambda match: _TERMS[match[0]], text) if isinstance(text, str) else text


def position_label(position):
    if not isinstance(position, str):
        return position

    def label(match):
        sheet, column, row = match.groups()
        suffix = f"第{column_index_from_string(column)}列" if column else ""
        return f"{sheet}第{row}行{suffix}"

    return _CELL_POSITION.sub(label, explanation(position))


def translated_template_labels(book):
    """Translate literal explanations on reviewed native templates only."""
    assertions = str.maketrans("ABCDEF", "甲乙丙丁戊己")
    for sheet in book:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.data_type != "s" or not isinstance(cell.value, str):
                    continue
                text = cell.value
                if sheet.title == "程序表" and cell.column == 1 and re.fullmatch(r"[A-F]+", text):
                    result = text.translate(assertions)
                else:
                    text = text.replace("网银密钥（U Key）", "网银密钥").replace("word文档", "文字文档")
                    if sheet.title == "程序表" and cell.coordinate == "C82":
                        text = re.sub(r"^l(?=[）)])", "1", text)
                    result = explanation(text)
                if result != cell.value:
                    yield sheet.title, cell.row, cell.column, result

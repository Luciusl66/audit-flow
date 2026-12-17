"""Render screening evidence and coverage without including pending checks in hits."""

from itertools import chain

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from core.excel_writer import literal
from core.schema import GL_SHEET
from core.workbook_text import explanation, position_label

CAS_SHEET = "01_准则异常与调整建议"

RULE_TITLES = {
    "CAS00_GL_VOUCHER_BALANCE": "凭证借贷平衡",
    "CAS00_TB_POST_CLOSE_PNL": "损益结转后余额",
    "CAS00_TB_CASH_DIRECTION": "货币资金余额方向",
    "CAS01_TB_INVENTORY_DIRECTION": "存货余额方向",
    "CAS02_TB_EQUITY_INVESTMENT_DIRECTION": "长期股权投资余额方向",
    "CAS04_TB_PPE_DIRECTION": "固定资产原价余额方向",
    "CAS06_TB_INTANGIBLE_DIRECTION": "无形资产原值余额方向",
    "CAS08_GL_IMPAIRMENT_REVERSAL_KEYWORD": "减值准备冲回摘要",
    "CAS09_TB_PAYROLL_LIABILITY_DIRECTION": "应付职工薪酬余额方向",
    "CAS13_TB_PROVISION_DIRECTION": "预计负债余额方向",
    "CAS14_TB_AR_CONTRACT_LIABILITY": "应收账款与合同负债列报",
    "CAS14_TB_CONTRACT_LIABILITY_DIRECTION": "合同负债余额方向",
    "CAS16_TB_DEFERRED_GRANT_DIRECTION": "政府补助递延收益余额方向",
    "CAS18_TB_DEFERRED_TAX_ASSET_DIRECTION": "递延所得税资产余额方向",
    "CAS18_TB_DEFERRED_TAX_LIABILITY_DIRECTION": "递延所得税负债余额方向",
    "CAS19_TB_CURRENCY_EXCHANGE_UNCLOSED": "货币兑换结转余额",
    "CAS21_TB_RIGHT_OF_USE_ASSET_DIRECTION": "使用权资产原价余额方向",
    "CAS21_TB_LEASE_CONTRA_DIRECTION": "租赁累计折旧或减值准备余额方向",
    "CAS21_TB_LESSOR_FINANCE_LEASE_ASSET_DIRECTION": "出租人融资租赁资产余额方向",
    "CAS22_TB_AR_ALLOWANCE_EXCEEDS_GROSS": "应收账款坏账准备与原值",
    "CAS28_TB_PRIOR_PERIOD_ADJUSTMENT_UNCLOSED": "以前年度损益调整结转余额",
    "CAS30_TB_AP_PREPAYMENT": "应付账款与预付款项列报",
}


def display_rule(label):
    if label in RULE_TITLES:
        return RULE_TITLES[label]
    if label.startswith("CAS") and label[3:].isdigit():
        return f"企业会计准则第{int(label[3:])}号"
    return explanation(label)


def coverage_rows(items):
    for item in items:
        # Avoid Excel's cell text limit and keep long account lists visible.
        text = ""
        for code in item.scope_codes:
            if text and len(text) + len(code) > 120:
                yield display_rule(item.label), f"{explanation(item.reason)}，待数据持有人复核。范围为{text}。"
                text = ""
            text = f"{text}、{code}" if text else code
        yield display_rule(item.label), f"{explanation(item.reason)}，待数据持有人复核。范围为{text or '全账套'}。"


def write_section(sheet, title, rows, header_fill, header_font, body_font, wrapped):
    header = sheet.max_row + 2
    for row, (label, reason) in enumerate(chain((title,), rows), header):
        sheet.merge_cells(f"A{row}:B{row}")
        sheet.merge_cells(f"C{row}:K{row}")
        for column, value in ((1, label), (3, reason)):
            cell = sheet.cell(row, column)
            literal(cell, value)
            cell.alignment = wrapped
            if row == header:
                cell.fill = header_fill
                cell.font = header_font
            else:
                cell.font = body_font
        sheet.row_dimensions[row].height = 24 if row == header else 46


def write_cas_sheet(book, rules, findings, *, deferred_rule_ids=(), coverage=(), master=False):
    sheet = book.create_sheet(CAS_SHEET, 1)
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.tabColor = "9B682F"
    sheet["A2"] = "准则异常与调整建议"
    sheet["A2"].font = Font(name="Microsoft YaHei", size=15, bold=True, color="18324A")
    sheet["A3"], sheet["B3"] = "命中项", len(findings)
    sheet["A4"] = "按报告期与适用准则复核。分录为草案，期末净额借正贷负。"
    if master and any(str(item.position).startswith(f"{GL_SHEET}!") for item in findings):
        sheet["A4"] = f"{sheet['A4'].value}{GL_SHEET} 行号对应本批次科目底稿的序时账。"
    sheet.append(("异常类型", "位置", "科目 / 客商", "期末净额", "应收原值", "异常及复核要点",
                  "准则依据", "建议类型", "借方", "贷方", "待确认金额"))
    body_font = Font(name="Microsoft YaHei", size=10, color="24384A")
    for row, finding in enumerate(findings, 6):
        rule = rules[finding.rule_id]
        record = (RULE_TITLES.get(finding.rule_id) or explanation(rule.label), position_label(finding.position),
                  finding.subject, finding.balance, finding.gross, explanation(f"{finding.detail} {rule.review}"),
                  explanation(rule.basis), explanation(finding.entry_type), explanation(finding.debit),
                  explanation(finding.credit), finding.draft_amount)
        for column, value in enumerate(record, 1):
            cell = sheet.cell(row, column)
            literal(cell, value)
            cell.font = body_font
            cell.alignment = Alignment(vertical="center", wrap_text=isinstance(value, str))
            # GL keyword alerts have no ending balance, so the formatted cell stays blank.
            if column in (4, 5, 11):
                cell.number_format = '#,##0.00;(#,##0.00);0.00'
        sheet.row_dimensions[row].height = 78
    if not findings:
        sheet["A6"] = "已执行的规则未命中异常。" if deferred_rule_ids or coverage else "当前扫描规则未命中异常。"
    for column, width in enumerate((27, 20, 32, 16, 16, 55, 40, 19, 19, 19, 16), 1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    header_fill = PatternFill("solid", fgColor="263F56")
    header_font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
    wrapped = Alignment(vertical="center", wrap_text=True)
    for cell in sheet[5]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = wrapped
    sheet.row_dimensions[5].height = 24
    sheet.freeze_panes = "C6"
    sheet.auto_filter.ref = f"A5:K{max(5, 5 + len(findings))}"
    pending = [item for item in coverage if item.kind == "deferred"]
    manual = [item for item in coverage if item.kind != "deferred"]
    represented = {item.label for item in pending}
    note = "缺少上下文确认、已确认配对或一级汇总行，待数据持有人复核。"
    rows = [*coverage_rows(pending), *((display_rule(key), note) for key in deferred_rule_ids if key not in represented)]
    if rows:
        write_section(sheet, ("待核规则", "待核说明"), rows, header_fill, header_font, body_font, wrapped)
    if manual:
        write_section(sheet, ("待人工复核范围", "覆盖说明"), coverage_rows(manual),
                      header_fill, header_font, body_font, wrapped)

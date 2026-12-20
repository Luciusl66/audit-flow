"""Read-only audit gates using exact Decimal cents and Office formula caches."""

from dataclasses import dataclass, field, replace
from decimal import Decimal, InvalidOperation

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from core.accounts import net_sides
from core.fill_workpaper import DETAIL, SUMMARY, literal
from core.schema import CENT, PRIOR_AMOUNT_FIELDS, PRIOR_TB_SHEET, TB_AMOUNT_FIELDS, TB_SHEET, ZERO
from core.workbook_text import FIELD_LABELS, RECALC_ENGINES, STATUS_TEXT, explanation, position_label

REPORT = "00_自动勾稽与校验报告"
DIFF_FORMAT = '#,##0.00;(#,##0.00);0.00'
FAIL_LIMIT = 100


@dataclass
class Gate:
    name: str
    scope: str
    failed: int = 0
    warnings: int = 0
    findings: list = field(default_factory=list)
    skipped: str = ""
    limit: int | None = FAIL_LIMIT

    def add(self, position, message, difference=None, *, warning=False):
        if warning:
            self.warnings += 1
        else:
            self.failed += 1
        if warning or self.limit is None or self.failed <= self.limit:
            self.findings.append((position, message, difference, warning))

    @property
    def truncation(self):
        shown = len(self.findings) - self.warnings
        if self.failed > shown:
            return f"异常总数 {self.failed}，展示 {shown} 条，已截断 {self.failed-shown} 条。"
        return ""

    def compare(self, position, message, actual, expected):
        difference = actual - expected
        if difference != ZERO:
            self.add(position, message, difference)

    @property
    def status(self):
        return "FAILED" if self.failed else "SKIPPED" if self.skipped else "PASS"


def gates_passed(gates):
    return all(gate.status != "FAILED" for gate in gates)


def combine_gates(gates):
    first = gates[0]
    return Gate(first.name, first.scope, sum(gate.failed for gate in gates), sum(gate.warnings for gate in gates),
                [item for gate in gates for item in gate.findings], first.skipped, first.limit)


@dataclass(frozen=True)
class OpeningDifference:
    code: str
    name: str
    auxiliary: str | None
    position: str
    opening: Decimal | None
    prior: Decimal | None
    review_only_reason: str = ""

    @property
    def label(self):
        return " / ".join(filter(None, (self.code, self.name, self.auxiliary)))

    @property
    def difference(self):
        if self.opening is not None and self.prior is not None:
            return self.opening - self.prior
        return None


def opening_differences(ledger):
    data = ledger.data
    if data.prior_tb is None:
        return ()
    result = []
    keys = ledger.current.exact.keys() | ledger.prior.exact.keys()
    for code, auxiliary in sorted(keys, key=lambda pair: (pair[0], pair[1] or "")):
        key = code, auxiliary
        current = ledger.current.exact.get(key)
        prior = ledger.prior.exact.get(key)
        current_lines = current or (ledger.current.controls.get(code, ()) if auxiliary is None else ())
        prior_lines = prior or (ledger.prior.controls.get(code, ()) if auxiliary is None else ())
        opening = net_sides(data.tb, current_lines, "open_debit", "open_credit") if current_lines else None
        previous = net_sides(data.prior_tb, prior_lines, *PRIOR_AMOUNT_FIELDS) if prior_lines else None
        if opening == previous or (opening in (None, ZERO) and previous in (None, ZERO)):
            continue
        if current:
            source, name = f"{TB_SHEET}!{current[0]}", data.tb[current[0] - 2].account_name
        else:
            source, name = f"{PRIOR_TB_SHEET}!{prior[0]}", data.prior_tb[prior[0] - 2].account_name
        result.append(OpeningDifference(code, name, auxiliary, source, opening, previous))

    # Keep diagnostics at every grain. Only the lowest reported grain can carry a draft amount.
    aggregate_codes = {item.code for item in result if item.auxiliary is not None}
    for parents in (ledger.parents, ledger.prior_parents):
        for item in result:
            parent = parents.get(item.code)
            while parent is not None:
                aggregate_codes.add(parent)
                parent = parents.get(parent)
    ambiguous_roots = {ledger.owner(code) for index in (ledger.current, ledger.prior)
                       for code, _ in index.ambiguous_auxiliary}
    for index, item in enumerate(result):
        if ledger.owner(item.code) in ambiguous_roots:
            reason = "本科目所属汇总范围的辅助核算粒度待确认。"
        elif item.auxiliary is None and item.code in aggregate_codes:
            reason = "相关下级或辅助差异已列示，请在底层核查后再确认汇总调整。"
        else:
            continue
        result[index] = replace(item, review_only_reason=reason)
    return tuple(result)


def check_opening(data, differences):
    if data.prior_tb is None:
        return Gate("5. 期初滚存勾稽", "未提供上年审定数", skipped="未提供上年审定数")
    gate = Gate("5. 期初滚存勾稽", "科目及辅助核算的本期未审期初减上年审定期末。借正贷负。容差 0.00。", limit=None)
    for item in differences:
        if item.difference is None:
            missing = "本期未审期初" if item.opening is None else "上年审定期末"
            gate.add(item.label, f"缺少可比的{missing}余额。请核对相同科目和辅助核算范围。")
            continue
        gate.add(item.label, f"本期未审期初 {money(item.opening)} − 上年审定期末 {money(item.prior)}。"
                 "核查是否存在上期审计调整未入账。", item.difference)
    return gate


def check_conservation(data, source_count, source):
    gate = Gate("1. 清洗前后守恒", "原始 TB 和标准 TB 的行数及六列借贷金额。容差 0.00。")
    row_difference = len(data.tb) - source_count
    if row_difference:
        gate.add("Standard_TB", f"清洗前后数据行数不一致（行数差：{row_difference:+d}）")
    controls = {}
    for name in TB_AMOUNT_FIELDS:
        original = source[name]
        standard = sum((getattr(row, name) for row in data.tb), ZERO)
        controls[name] = original, standard, standard - original
        gate.compare(name, "清洗前后金额不守恒", standard, original)
    return gate, controls


def check_coverage(data, coverage):
    gate = Gate("2. 未映射兜底", "保留所有标准化记录，逐一告警未纳入当前应收底稿的科目。")
    for code in coverage.uncovered_codes:
        gate.add(code, "TB 科目未纳入当前应收底稿，保留在 Raw_TB", warning=True)
    for code in sorted({row.account_code for row in data.gl} - coverage.tb_codes):
        gate.add(code, "GL 科目在 TB 中缺失，保留在 Standard_GL", warning=True)
    return gate


def check_batch_coverage(data, ledger, owners):
    gate = Gate("2. 未映射兜底", "保留所有标准化记录，逐一告警未纳入本次科目底稿的科目。")
    for code in sorted(set(ledger.current.roots) - owners.keys()):
        gate.add(code, "TB 科目未纳入本次底稿，保留在 Raw_TB 和 Master TB", warning=True)
    for code in sorted({row.account_code for row in data.gl} - ledger.by_code.keys()):
        gate.add(code, "GL 科目在 TB 中缺失，保留在 Standard_GL", warning=True)
    return gate


def cached_money(cache):
    number = cache.number() if cache is not None else None
    if number is None:
        return None
    try:
        cents = number.quantize(CENT)
    except InvalidOperation:
        return number
    # Excel serializes binary64. Restore cents only if they encode the same
    # binary value, leaving any representable difference available to the gate.
    return cents if float(number) == float(cents) else number


def check_cross(data, coverage, layout, calculation):
    gate = Gate("3. 跨表勾稽", "审定表未审数、明细期末合计及 Raw_TB 一级科目期末净额。")
    for position, issue, difference in coverage.grain_issues:
        gate.add(position, issue, difference)
    root_amount = None
    if len(coverage.root_rows) != 1:
        gate.add("Raw_TB", "目标一级科目须有且仅有一条无辅助核算的余额行")
    else:
        root = data.tb[coverage.root_rows[0] - 2]
        root_amount = root.close_debit - root.close_credit
    if not coverage.detail_rows:
        gate.add(DETAIL, "未匹配到可供勾稽的明细行")

    def numeric(sheet, coordinate):
        cache = calculation.caches.get((sheet, coordinate))
        number = cached_money(cache)
        if number is None:
            gate.add(f"{sheet}!{coordinate}", "缺少可用于勾稽的重算金额")
        return number

    summary = numeric(SUMMARY, f"B{layout.summary_start + 3}")
    detail = numeric(DETAIL, f"F{layout.detail_total}")
    if root_amount is not None:
        if summary is not None:
            gate.compare(SUMMARY, "未审数与一级科目期末净额不一致", summary, root_amount)
        if detail is not None:
            gate.compare(DETAIL, "明细合计与一级科目期末净额不一致", detail, root_amount)
    if summary is not None and detail is not None:
        gate.compare(SUMMARY, "未审数与明细合计不一致", summary, detail)

    for line, source in enumerate(coverage.detail_rows, layout.detail_start):
        close = numeric(DETAIL, f"F{line}")
        if close is not None:
            record = data.tb[source - 2]
            gate.compare(f"{DETAIL}!F{line}", "逐行滚转与源明细期末净额不一致",
                         close, record.close_debit - record.close_credit)
    return gate, (summary, detail, root_amount)


def check_excel(layout, actual, calculation):
    gate = Gate("4. 公式健康度", "展示页预期单元格须为公式，重算后检查错误值和缺失缓存。")
    for sheet, address in sorted(layout.required_formulas()):
        formula = actual.get((sheet, address))
        if not isinstance(formula, str) or not formula.startswith("="):
            gate.add(f"{sheet}!{address}", "预期公式缺失或单元格为静态值")
    if calculation.backend in {"none", "unavailable"}:
        gate.add("公式重算", calculation.note or "缺少受支持的本地重算结果")
    for position, issue in calculation.issues:
        if calculation.backend not in {"none", "unavailable"} or issue == "公式包含 #REF!":
            gate.add(position, issue)
    return gate


def check_calculated(gate, calculation, checks):
    for check in checks:
        name, address = check.position
        cache = calculation.caches.get(check.position)
        position = f"{name}!{address}"
        if isinstance(check.expected, str):
            if cache is None or cache.kind != "str" or cache.value != check.expected:
                gate.add(position, check.message)
        else:
            number = cached_money(cache)
            if number is None:
                gate.add(position, "缺少可用于勾稽的重算金额")
            else:
                gate.compare(position, check.message, number, check.expected)


def check_subject(layout, calculation):
    gate = Gate("3. 跨表勾稽", "核对审定表、原型明细及对应的 TB 或 GL 控制数。容差 0.00。")
    for position, issue, difference in layout.issues:
        gate.add(position, issue, difference)
    check_calculated(gate, calculation, layout.checks)
    summary, detail, raw = layout.comparison
    caches = (calculation.caches.get(key) for key in (summary, detail))
    balances = tuple(cached_money(cache) for cache in caches)
    if None not in balances:
        gate.compare(f"{summary[0]}!{summary[1]}", "审定表与明细表控制数不一致", *balances)
    return gate, (*balances, raw)


def run_gates(data, source, coverage, layout, actual, calculation):
    conservation, controls = check_conservation(data, *source)
    cross, balances = check_cross(data, coverage, layout, calculation)
    gates = (conservation, check_coverage(data, coverage), cross, check_excel(layout, actual, calculation))
    return gates, controls, balances


def money(value):
    if value is None:
        return "未取得"
    return f"{value:.2f}" if value == value.quantize(Decimal("0.01")) else format(value, "f")


def console_lines(gates, controls, balances, *, show_amounts):
    lines = [f"门禁 {index} {STATUS_TEXT[gate.status]}" + (f"（{gate.skipped}）" if gate.skipped else "")
             + f" | {gate.name[3:]} | 异常={gate.failed} 告警={gate.warnings}"
             + (f" | {gate.truncation}" if gate.truncation else "")
             for index, gate in enumerate(gates, 1)]
    if show_amounts:
        totals = [f"  {FIELD_LABELS[name]} | 原始合计={money(raw)} 标准合计={money(standard)} 差额={money(diff)}"
                  for name, (raw, standard, diff) in controls.items()]
        lines[1:1] = totals
        if balances is not None:
            summary, detail, root = balances
            difference = summary - detail if summary is not None and detail is not None else None
            root_diff = detail - root if detail is not None and root is not None else None
            lines.insert(3 + len(totals), f"  未审数={money(summary)} 明细={money(detail)} 一级科目={money(root)} "
                         f"未审数与明细差额={money(difference)} 明细与一级科目差额={money(root_diff)}")
        if len(gates) >= 5:
            for position, issue, difference, _ in gates[4].findings:
                lines.append(f"  {position_label(position)} | {explanation(issue)} | 差额={money(difference)}")
    lines.append("通过" if gates_passed(gates) else "未通过")
    return lines


BATCH_COMPARISON_HEADERS = ("审定表控制数", "明细表控制数", "科目余额表控制数", "审定表－明细表", "明细表－科目余额表")


def write_report(book, gates, controls, balances, calculation, *, comparison_headers=None):
    sheet = book.create_sheet(REPORT, 0)
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.tabColor = "344A62"
    passed = gates_passed(gates)
    sheet.append([])
    sheet.append(["自动勾稽与校验报告"])
    sheet.append(["总体结论", "通过" if passed else "未通过"])
    sheet.append(["重算方式", RECALC_ENGINES.get(calculation.backend, "本地重算"), None,
                  "记录生成时的校验结果。编辑底稿后应重新复核。", explanation(calculation.note) or None])
    sheet.append([])
    sheet.append(["门禁", "结果", "异常数", "告警数", "检查范围"])
    for gate in gates:
        status = STATUS_TEXT[gate.status] + (f"（{explanation(gate.skipped)}）" if gate.skipped else "")
        sheet.append([explanation(gate.name), status, gate.failed, gate.warnings, explanation(gate.scope)])
    if len(gates) == 4:
        sheet.append([])
    sheet.append(["金额字段", "原始合计", "标准合计", "差额", "比较口径"])
    for name, (raw, standard, diff) in controls.items():
        sheet.append([FIELD_LABELS[name], raw, standard, diff, "差额须为 0.00"])
        for cell in sheet[sheet.max_row][1:4]:
            cell.number_format = DIFF_FORMAT
    sheet.append([])
    if balances is None:
        sheet.append(["项目借贷试算"])
        sheet.append(["各阶段借贷差额及平衡校验见项目总试算平衡表。"])
    else:
        sheet.append(comparison_headers or ["审定表未审数", "明细表期末合计", "科目余额表一级期末净额",
                                           "审定表－明细表", "明细表－科目余额表"])
        summary, detail, root = balances
        sheet.append([summary, detail, root, summary - detail if summary is not None and detail is not None else None,
                      detail - root if detail is not None and root is not None else None])
        for cell in sheet[sheet.max_row]:
            cell.number_format = DIFF_FORMAT
    sheet.append([])
    sheet.append(["位置或科目", "门禁", "类别", "差异", "问题说明"])
    for number, gate in enumerate(gates, 1):
        for position, message, difference, warning in gate.findings:
            sheet.append([None, number, "告警" if warning else "异常", difference, explanation(message)])
            shown_position = FIELD_LABELS.get(position, position) if isinstance(position, str) else position
            literal(sheet.cell(sheet.max_row, 1), position_label(shown_position))
            if difference is not None:
                sheet.cell(sheet.max_row, 4).number_format = DIFF_FORMAT
        if gate.truncation:
            sheet.append([None, number, "异常", None, gate.truncation])
    for index, width in enumerate((36, 29, 25, 24, 70), 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    for row in sheet.iter_rows(min_row=3):
        for cell in row:
            cell.font = Font(name="Microsoft YaHei", size=10, color="24384A")
            cell.alignment = Alignment(vertical="center")
        sheet.row_dimensions[row[0].row].height = 21
    if calculation.note:
        for cell in sheet[4][3:5]:
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        sheet.row_dimensions[4].height = 35
    sheet["A2"].font = Font(name="Microsoft YaHei", size=15, bold=True, color="18324A")
    for index in (6, 12, 20, 23):
        for cell in sheet[index]:
            cell.fill = PatternFill("solid", fgColor="263F56")
            cell.font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
    for cell in (sheet["B3"], *(sheet[f"B{row}"] for row in range(7, 7 + len(gates)))):
        if cell.value == "未通过":
            cell.fill = PatternFill("solid", fgColor="FCE4D9")
            cell.font = Font(name="Microsoft YaHei", size=10, bold=True, color="9C2D1C")
    sheet.freeze_panes = "B7"
    book.active = sheet

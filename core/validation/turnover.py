"""Reconcile independent source totals and comparable posting levels."""

from collections import defaultdict
from decimal import Decimal

from core.accounts import amount_sides, ancestors, net_sides
from core.schema import GL_SHEET, TB_SHEET, ZERO


def check_gl_conservation(gate, data, source):
    """Supplement the existing TB conservation gate without changing its control table."""
    if source is None:
        gate.add(GL_SHEET, "Adapter 未配置 gl_columns，未独立核对原始 GL 行数和借贷合计。", warning=True)
        return
    count, totals = source
    gate.scope += " 同时核对原始 GL 与标准 GL 的行数及借贷合计。"
    difference = len(data.gl) - count
    if difference:
        gate.add(GL_SHEET, f"GL 清洗前后数据行数不一致（行数差：{difference:+d}）")
    debit = credit = ZERO
    for row in data.gl:
        debit += row.debit
        credit += row.credit
    gate.compare(f"{GL_SHEET} / debit", "GL 清洗前后借方金额不守恒", debit, totals["debit"])
    gate.compare(f"{GL_SHEET} / credit", "GL 清洗前后贷方金额不守恒", credit, totals["credit"])


def receivable_issues(data, coverage):
    """Tie legacy AR detail to its independent level-one TB row before Excel recalculation."""
    if len(coverage.root_rows) != 1 or not coverage.detail_rows:
        # The legacy cross-check already reports missing or ambiguous source rows.
        return
    root = data.tb[coverage.root_rows[0] - 2]
    opening = net_sides(data.tb, coverage.detail_rows, "open_debit", "open_credit")
    debit, credit = amount_sides(data.tb, coverage.detail_rows, "period_debit", "period_credit")
    for label, actual, expected in (
        ("期初净额", opening, root.open_debit - root.open_credit),
        ("本期借方", debit, root.period_debit),
        ("本期贷方", credit, root.period_credit),
    ):
        if actual != expected:
            yield f"{TB_SHEET} / {root.account_code}", f"应收明细{label}与一级科目不一致", actual - expected


def auxiliary_issues(ledger, roots, observed, aux_mapped):
    """Use leaf detail even when the same account has an authoritative subtotal."""
    expected = defaultdict(lambda: defaultdict(list))
    for root in roots:
        for line, row in ledger.leaves[root]:
            if row.aux_name is not None:
                expected[row.account_code][row.aux_name].append(line)
    for code in sorted(expected.keys() | observed.keys()):
        position = f"{GL_SHEET} / {code}"
        amounts = observed[code]
        named = amounts.keys() - {""}
        if not expected[code]:
            if named:
                yield position, "序时账有辅助发生额，余额表缺少对应辅助明细。", None
            continue
        if "" in amounts or not aux_mapped and any(
                ledger.data.tb[i-2].period_debit or ledger.data.tb[i-2].period_credit
                for lines in expected[code].values() for i in lines):
            if named:
                reason = "部分序时账发生额缺少辅助核算。"
            elif aux_mapped:
                reason = "序时账发生额未填写辅助核算。"
            else:
                reason = "序时账未提供辅助核算列，未核对辅助项目发生额。"
            yield position, reason, None
        for key in sorted(named | expected[code].keys()):
            lines = expected[code].get(key, ())
            source = amount_sides(ledger.data.tb, lines, "period_debit", "period_credit")
            actual = amounts.get(key, (ZERO, ZERO))
            where = position + (f" / 辅助明细 TB {lines[0]}" if lines else " / 未匹配辅助项目")
            if not lines and not any(actual):
                yield where, "序时账辅助项目在余额表无对应明细。", None
            for a, b, side in zip(actual, source, ("借方", "贷方"), strict=True):
                if a != b:
                    yield where, f"辅助核算本期{side}与科目余额表不一致", a - b


def turnover_issues(ledger, roots, *, aux_mapped=True):
    """Compare each GL side to TB at every observable level of the selected accounts."""
    roots = frozenset(roots) & ledger.current.roots.keys()
    controls = ledger.current.controls
    parents = ledger.parents
    debit, credit = defaultdict(Decimal), defaultdict(Decimal)
    postings_at_scope, postings_below = set(), set()
    observed = defaultdict(lambda: defaultdict(lambda: [ZERO, ZERO]))
    # A more detailed GL code belongs to the nearest known TB account.
    scopes = {}
    for row in ledger.gl_rows(roots):
        code = row.account_code
        if code not in scopes:
            scopes[code] = next(prefix for prefix in (code, *ancestors(code)) if prefix in controls)
        scope = scopes[code]
        debit[scope] += row.debit
        credit[scope] += row.credit
        if row.debit != ZERO or row.credit != ZERO:
            postings_at_scope.add(scope)
            amounts = observed[scope][row.aux_name]
            amounts[0] += row.debit
            amounts[1] += row.credit

    # Include TB accounts without any GL entries. An empty GL only reconciles to zero turnover.
    codes = {row.account_code for root in roots for _, row in ledger.members[root]}
    ordered = sorted(codes, key=lambda code: (len(code), code))
    for code in reversed(ordered):
        parent = parents.get(code)
        if parent is not None:
            debit[parent] += debit[code]
            credit[parent] += credit[code]
            if code in postings_at_scope or code in postings_below:
                postings_below.add(parent)

    coarser_only = set()
    for code in ordered:
        position = f"{GL_SHEET} / {code}"
        if code in postings_at_scope and code in postings_below:
            yield position, "GL 同时存在本科目及下级发生额，须核对明细发生额的可比口径。", None
        parent = parents.get(code)
        if parent in postings_at_scope or parent in coarser_only:
            # GL posted at an ancestor cannot be attributed to individual children.
            coarser_only.add(code)
            continue
        source = amount_sides(ledger.data.tb, controls[code], "period_debit", "period_credit")
        for expected, actual, side in zip(source, (debit[code], credit[code]), ("借方", "贷方"), strict=True):
            if actual != expected:
                yield position, f"GL 全年{side}与 TB 本期发生额不一致", actual - expected
    yield from auxiliary_issues(ledger, roots, observed, aux_mapped)

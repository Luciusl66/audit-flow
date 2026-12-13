"""Apply reviewed rule modules, keeping evidence separate from coverage gaps."""

from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal
from itertools import chain
from string import Template

from core.accounts import leaf_rows
from core.cas.common import (CoverageGap, Finding, Observation, Rule, allowance_accounts, code_list,
                             matches, net, subject, subjects)
from core.cas.scope import CasReport
from core.cas_routing import (ROOT, CasRoute, account_hierarchy, confirmed_account_names,
                              load_routed_modules, matches_account, route_cas)
from core.schema import AuditError, GL_SHEET, TB_SHEET, ZERO, account_code

CONTEXT_NOTES = {
    "complete_vouchers": "凭证完整性尚未确认",
    "period_closed": "损益结转尚未确认",
    "currency_exchange_closed": "外币折算和汇兑结转尚未确认",
}


@dataclass(frozen=True)
class MissingEvidence:
    reason: str
    scope_codes: tuple[str, ...] = ()


@dataclass(frozen=True)
class RoutedScan:
    route: CasRoute
    rules: dict[str, Rule]
    findings: tuple[Finding, ...]
    deferred_rule_ids: tuple[str, ...]
    coverage: tuple[CoverageGap, ...] = ()

    def as_report(self):
        return CasReport(self.rules, self.findings, self.coverage)


def voucher_differences(gl, tolerance):
    totals = {}
    for index, record in enumerate(gl, 2):
        key = (record.date, record.voucher_no)
        first, total, codes = totals.get(key) or (index, ZERO, set())
        codes.add(record.account_code)
        totals[key] = (first, total + record.debit - record.credit, codes)
    for index, difference, codes in totals.values():
        if abs(difference) > tolerance:
            yield Observation(f"{GL_SHEET}!{index}", "凭证借贷平衡", None,
                              {"difference": f"{difference:.2f}"}, tuple(sorted(codes)))


def post_close_balances(tb, selected_account, tolerance, *, root_only=False):
    selected = [(i, record) for i, record in enumerate(tb, 2) if selected_account(record.account_code)]
    if root_only:
        roots = [(i, record) for i, record in selected if record.level == 1 and record.aux_name is None]
        if selected and not roots:
            yield MissingEvidence("缺少无辅助核算的一级汇总行")
        selected = roots
    for index, record in leaf_rows(selected):
        balance = net(record)
        if abs(balance) > tolerance:
            debit, credit = ((record.account_name, "本年利润") if balance < ZERO else
                             ("本年利润", record.account_name))
            variables = {"account_code": record.account_code, "balance": f"{balance:.2f}",
                         "debit_account": debit, "credit_account": credit, "amount": f"{abs(balance):.2f}"}
            yield Observation(f"{TB_SHEET}!{index}", subject(record), balance, variables, (record.account_code,))


def direction_observations(tb, selected_account, condition, tolerance):
    rows = ((i, row) for i, row in enumerate(tb, 2) if selected_account(row.account_code))
    for index, row in leaf_rows(rows):
        balance = net(row)
        if abs(balance) <= tolerance or condition.get("require_auxiliary") and not row.aux_name:
            continue
        direction = "credit" if balance < ZERO else "debit"
        matched = (direction == condition["trigger_direction"] if "trigger_direction" in condition
                   else direction != condition["expected_direction"])
        if matched:
            yield Observation(f"{TB_SHEET}!{index}", subject(row), balance, {
                "account_code": row.account_code, "balance": f"{balance:.2f}"}, (row.account_code,))


def summary_observations(gl, selected_account, keywords):
    for index, row in enumerate(gl, 2):
        if selected_account(row.account_code):
            keyword = next((word for word in keywords if word in row.summary), None)
            if keyword is not None:
                yield Observation(f"{GL_SHEET}!{index}", row.account_code, None, {
                    "account_code": row.account_code, "keyword": keyword}, (row.account_code,))


def contra_observations(tb, selected_account, gross_account, condition, tolerance, pairs):
    rows = tuple(enumerate(tb, 2))
    allowance_rows = leaf_rows((index, row) for index, row in rows if selected_account(row.account_code))
    ordered = sorted(pairs, key=len, reverse=True)
    groups = defaultdict(list)
    by_auxiliary = condition["grouping"] == "auxiliary"
    missing_pair = False
    for index, row in allowance_rows:
        key = next((prefix for prefix in ordered if matches(row, prefix)), None)
        if key is not None:
            groups[pairs[key], row.aux_name if by_auxiliary else None].append((index, row))
        elif net(row) < ZERO:
            missing_pair = True
    if missing_pair:
        yield MissingEvidence("部分备抵科目缺少已确认配对")
    for (codes, auxiliary), group in groups.items():
        provision = -sum((net(row) for _, row in group), ZERO)
        if provision <= ZERO:
            continue
        original = {
            index: row for index, row in subjects(rows, codes)
            if gross_account(row.account_code)
            and (not by_auxiliary or row.aux_name == auxiliary)
        }
        if ((by_auxiliary and auxiliary is None)
                or any(not any(matches(row, code) for row in original.values()) for code in codes)):
            yield MissingEvidence("配对范围缺少原值或辅助核算信息",
                                  allowance_accounts(group, codes, original.items()))
            continue
        gross = sum((max(net(row), ZERO) for row in original.values()), ZERO)
        excess = provision - gross
        if excess > tolerance:
            index, row = group[0]
            yield Observation(f"{TB_SHEET}!{index}（组内 {len(group)} 行）", subject(row), -provision, {
                "balance": f"{-provision:.2f}", "gross": f"{gross:.2f}", "excess": f"{excess:.2f}"},
                allowance_accounts(group, codes, original.items()))


def routed_observations(data, rule, pairs, account_matches):
    condition = rule["condition"]
    check = rule["check_type"]

    def selected_account(code):
        return account_matches(rule["account_pattern"], code)

    if check == "gl_keyword_alert":
        return summary_observations(data.gl, selected_account, condition["keywords"])
    tolerance = Decimal(condition["tolerance"])
    if check == "debit_credit_balance":
        return voucher_differences(data.gl, tolerance)
    if check == "period_end_nonzero":
        return post_close_balances(data.tb, selected_account, tolerance, root_only=condition.get("root_only", False))
    if check == "contra_exceeds_gross":
        def gross_account(code):
            return account_matches(condition["gross_account_pattern"], code)

        return contra_observations(data.tb, selected_account, gross_account, condition, tolerance, pairs)
    return direction_observations(data.tb, selected_account, condition, tolerance)


def coverage_gaps(route, modules):
    if route.unmatched_codes:
        yield CoverageGap("unmatched", "未匹配科目", "未匹配科目专属路由，需核实适用准则", route.unmatched_codes)
    for module in modules:
        if module.rules:
            continue
        label = f"CAS{module.cas_no:02d}"
        if module.status == "stub":
            yield CoverageGap("stub", label, "占位模块，尚未提炼规则", module.scope_codes)
        else:
            yield CoverageGap("manual", label, "无自动规则，需按实务卡片取证", module.scope_codes)


def deferred_check(rule, reason, tb_codes, account_matches, scope=()):
    """A voucher check is global. Scoped checks only apply where a target is present."""
    if not scope and rule["check_type"] != "debit_credit_balance":
        pattern = rule["account_pattern"]
        gross = rule["condition"].get("gross_account_pattern")
        scope = tuple(code for code in tb_codes if account_matches(pattern, code)
                      or gross and account_matches(gross, code))
        if not scope:
            return None
    return CoverageGap("deferred", rule["rule_id"], reason, scope)


def missing_named_rows(tb_codes, route, approved_names):
    """A named parent selects modules but cannot supply evidence for its children."""
    descendants = defaultdict(list)
    if route.named_codes:
        present = set(tb_codes)
        for code in tb_codes:
            if code in approved_names:
                continue
            parent = next((key for key in account_hierarchy(code)[1:] if key in route.named_codes), None)
            if parent is not None and parent not in present:
                descendants[parent].append(code)
    return descendants


def scan_routed(data, account_codes, *, complete_vouchers=False, period_closed=False,
                currency_exchange_closed=False, account_pairs=None, account_names=None, project_root=ROOT):
    """Screen selected modules with explicitly confirmed ledger and receivable scope."""
    approved_names = confirmed_account_names(account_names)
    route = route_cas(account_codes, account_names=approved_names, project_root=project_root)
    context = {"complete_vouchers": complete_vouchers, "period_closed": period_closed,
               "currency_exchange_closed": currency_exchange_closed}

    def account_matches(pattern, code):
        if pattern["type"] == "names":
            return code in route.named_codes and matches_account(pattern, code, approved_names)
        return ((not route.named_codes or route.named_codes.isdisjoint(account_hierarchy(code)))
                and matches_account(pattern, code))

    try:
        pairs = {account_code(prefix): tuple(sorted(code_list(codes)))
                 for prefix, codes in (account_pairs or {}).items()}
    except (TypeError, ValueError, AttributeError):
        raise AuditError("CAS 备抵科目配对无效。请核对已确认的应收范围。") from None
    modules = load_routed_modules(route)
    tb_codes = tuple(dict.fromkeys(row.account_code for row in data.tb))
    missing_parents = missing_named_rows(tb_codes, route, approved_names)
    rules, findings, deferred = {}, [], {}
    for rule in chain.from_iterable(module.rules for module in modules):
        rule_id = rule["rule_id"]
        rules[rule_id] = Rule((), f"{rule['severity']} {rule_id}", rule["cas_ref"], "")
        pattern = rule["account_pattern"]
        if pattern["type"] == "names":
            for parent, children in missing_parents.items():
                if account_matches(pattern, parent):
                    reason = f"缺少已确认名称的上级科目 {parent} 记录，需逐项确认下级编码的科目名称"
                    deferred[CoverageGap("deferred", rule_id, reason, tuple(children))] = None
        condition = rule["condition"]
        required = condition.get("requires_context")
        if required is not None and context[required] is not True:
            reason = CONTEXT_NOTES[required]
        elif rule["check_type"] == "contra_exceeds_gross" and not pairs:
            reason = "缺少已确认的备抵与原值科目配对"
        else:
            reason = None
        if reason:
            if gap := deferred_check(rule, reason, tb_codes, account_matches):
                deferred[gap] = None
            continue
        for observation in routed_observations(data, rule, pairs, account_matches):
            if isinstance(observation, MissingEvidence):
                if gap := deferred_check(rule, observation.reason, tb_codes, account_matches, observation.scope_codes):
                    deferred[gap] = None
                continue
            position, label, balance = observation.position, observation.label, observation.balance
            variables = observation.variables
            detail = Template(rule["message_template"]).substitute(variables)
            entry = rule["suggested_entry"]
            gross = Decimal(variables["gross"]) if "gross" in variables else None
            if entry is None:
                findings.append(Finding(rule_id, position, label, balance, detail, gross=gross,
                                        scope_codes=observation.scope_codes,
                                        ledger_wide=rule["check_type"] == "debit_credit_balance"))
                continue
            debit, credit = (Template(entry[field]).substitute(variables) for field in ("debit", "credit"))
            amount = Decimal(Template(entry["amount"]).substitute(variables)) if entry["amount"] else None
            findings.append(Finding(rule_id, position, label, balance, detail,
                                    f"{entry['type']} 待复核", debit, credit, amount, gross,
                                    scope_codes=observation.scope_codes))
    ids = tuple(dict.fromkeys(gap.label for gap in deferred))
    return RoutedScan(route, rules, tuple(findings), ids, (*deferred, *coverage_gaps(route, modules)))

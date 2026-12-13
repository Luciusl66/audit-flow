"""General trial balance rules, counterparty checks and opening differences."""

from collections import defaultdict

from yaml import YAMLError, safe_load

from core.cas.common import Finding, Rule, allowance_accounts, code_list, matches, net, subject, subjects
from core.cas_routing import ROOT
from core.schema import AuditError, TB_SHEET, ZERO, account_code

DEFAULT_RULES = ROOT / "rules" / "cas_general.yaml"
RULE_IDS = ("AR_CREDIT", "AP_DEBIT", "CASH_DIRECTION", "PPE_DIRECTION", "PL_UNCLOSED", "AR_ALLOWANCE")
POSTING_RULES = {"AR_CREDIT", "AP_DEBIT", "AR_ALLOWANCE"}


def load_rules(path, account_pairs):
    try:
        with path.open(encoding="utf-8") as file:
            config = safe_load(file)
        rules = {}
        for key in RULE_IDS:
            source = config["rules"][key]
            labels = [source[field] for field in ("label", "basis", "review")]
            posting = [source[field] for field in ("debit", "credit")] if key in POSTING_RULES else []
            if not all(isinstance(value, str) and value.strip() for value in labels + posting):
                raise ValueError
            rules[key] = Rule(code_list(source["prefixes"]), *labels, *posting)
        pairs = {}
        for mapping in (config.get("allowance_pairs", {}), account_pairs or {}):
            for prefix, receivables in mapping.items():
                pairs[account_code(prefix)] = tuple(sorted(code_list(receivables)))
        return rules, pairs
    except (OSError, YAMLError, KeyError, TypeError, AttributeError, ValueError):
        raise AuditError("CAS 规则配置无效。请检查规则文件或已核对的备抵科目配对。") from None


def reclass_findings(rows, key, rule, ar_account):
    prefixes = (*rule.prefixes, ar_account) if key == "AR_CREDIT" else rule.prefixes
    for index, record in subjects(rows, prefixes):
        balance = net(record)
        is_reversed = balance < ZERO if key == "AR_CREDIT" else balance > ZERO
        if is_reversed:
            evidence = ("按该客商核查往来款性质。" if record.aux_name else
                        "当前行无客商标识，先取得往来明细后确定重分类金额。")
            yield Finding(key, f"{TB_SHEET}!{index}", subject(record), balance, evidence, "RJE 待确认",
                          rule.debit, rule.credit, abs(balance) if record.aux_name else None,
                          scope_codes=(record.account_code,))


def direction_findings(rows, key, rule):
    for index, record in subjects(rows, rule.prefixes):
        balance = net(record)
        issues = []
        if balance < ZERO:
            issues.append("期末为贷方净额")
        if record.close_debit < ZERO:
            issues.append("期末借方栏为负数")
        if record.close_credit < ZERO:
            issues.append("期末贷方栏为负数")
        if issues:
            yield Finding(key, f"{TB_SHEET}!{index}", subject(record), balance,
                          "。".join(issues) + "。", "AJE 待查", scope_codes=(record.account_code,))


def closing_findings(rows, rule):
    for index, record in subjects(rows, rule.prefixes):
        balance = net(record)
        if balance != ZERO:
            debit, credit = ((record.account_name, "本年利润") if balance < ZERO else
                             ("本年利润", record.account_name))
            yield Finding("PL_UNCLOSED", f"{TB_SHEET}!{index}", subject(record), balance,
                          "导出结转状态待确认。", "结转分录待确认", debit, credit, scope_codes=(record.account_code,))


def check_allowance_scope(group, gross_rows, prefixes, rule, auxiliary=None):
    balance = sum((net(record) for _, record in group), ZERO)
    if balance >= ZERO:
        return
    position = f"{TB_SHEET}!{group[0][0]}（组内 {len(group)} 行）"
    codes = "、".join(sorted({record.account_code for _, record in group}))
    label = f"{codes}（配对应收 {'、'.join(prefixes)}）"
    if auxiliary is not None:
        label += f" / {auxiliary}"
    scope = allowance_accounts(group, prefixes, gross_rows)
    if not gross_rows:
        yield Finding("AR_ALLOWANCE", position, label, balance, "未取得配对范围内的应收原值。", scope_codes=scope)
        return
    gross = sum((max(net(record), ZERO) for _, record in gross_rows), ZERO)
    if -balance > gross:
        excess = -balance - gross
        yield Finding("AR_ALLOWANCE", position, label, balance,
                      f"准备贷方净额超过配对范围内的应收借方原值 {excess:.2f}。原值按同范围明细筛查。",
                      "AJE 待重算", rule.debit, rule.credit, gross=gross, scope_codes=scope)


def allowance_findings(rows, rule, pairs):
    key = "AR_ALLOWANCE"
    grouped = defaultdict(list)
    ordered = sorted(pairs, key=len, reverse=True)
    allowance = subjects(rows, (*rule.prefixes, *pairs))
    for index, record in allowance:
        prefix = next((code for code in ordered if matches(record, code)), None)
        if prefix is not None:
            grouped[pairs[prefix]].append((index, record))
        elif net(record) < ZERO:
            yield Finding(key, f"{TB_SHEET}!{index}", subject(record), net(record),
                          "准备归属缺少已确认配对。先按对应应收款项或组合拆分，待补足原值。",
                          scope_codes=(record.account_code,))
    for prefixes, group in grouped.items():
        gross_rows = list(subjects(rows, prefixes))
        if gross_rows and any(not any(matches(row, prefix) for _, row in gross_rows) for prefix in prefixes):
            # A partial base cannot establish that the provision exceeds the full paired scope.
            if sum((net(row) for _, row in group), ZERO) < ZERO:
                scope = allowance_accounts(group, prefixes, gross_rows)
                yield Finding(key, f"{TB_SHEET}!{group[0][0]}（组内 {len(group)} 行）",
                              "、".join(prefixes), None, "未取得全部配对科目的应收原值，请补齐后复核。",
                              scope_codes=scope)
            continue
        if not gross_rows or any(record.aux_name is None for _, record in group + gross_rows):
            yield from check_allowance_scope(group, gross_rows, prefixes, rule)
            continue
        allowance_by_party = defaultdict(list)
        gross_by_party = defaultdict(list)
        for index, record in group:
            allowance_by_party[record.aux_name].append((index, record))
        for index, record in gross_rows:
            gross_by_party[record.aux_name].append((index, record))
        for party, party_group in allowance_by_party.items():
            yield from check_allowance_scope(party_group, gross_by_party.get(party, []), prefixes, rule, party)


def scan_tb(tb, ar_account, *, account_pairs=None, rules_path=DEFAULT_RULES, exclude_reclass=()):
    """Screen the full Raw_TB population. Findings need accounting review before posting."""
    rules, pairs = load_rules(rules_path, account_pairs)
    rows = tuple(enumerate(tb, 2))
    findings = []
    for key in ("AR_CREDIT", "AP_DEBIT"):
        findings.extend(finding for finding in reclass_findings(rows, key, rules[key], ar_account)
                        if finding.position not in exclude_reclass)
    for key in ("CASH_DIRECTION", "PPE_DIRECTION"):
        findings.extend(direction_findings(rows, key, rules[key]))
    findings.extend(closing_findings(rows, rules["PL_UNCLOSED"]))
    findings.extend(allowance_findings(rows, rules["AR_ALLOWANCE"], pairs))
    return rules, tuple(findings)


def scan_counterparties(groups, ar_account, *, quantify=True):
    """Apply the existing receivable/payable rules to the same groups shown in the schedule."""
    if not groups:
        return {}, ()
    source, _ = load_rules(DEFAULT_RULES, None)
    rules, findings = {}, []
    for group in groups:
        if group.closing >= ZERO:
            continue
        code = group.account_code
        if group.normal_balance == "debit" and code in (*source["AR_CREDIT"].prefixes, ar_account):
            key = "AR_CREDIT"
        elif group.normal_balance == "credit" and code in source["AP_DEBIT"].prefixes:
            key = "AP_DEBIT"
        else:
            key = "COUNTERPARTY_DIRECTION"
        rule = source.get(key) or Rule((), "往来余额方向待核", "",
                                       "核对同一客商的合同、收付款和业务性质后确定重分类及对方科目。")
        rules[key] = rule
        balance = group.closing if group.normal_balance == "debit" else -group.closing
        label = f"{code} / {group.party}" if group.party else code
        detail = ("客商归集后余额与科目正常方向相反。" if group.party
                  else "余额与科目正常方向相反。先取得客商明细。")
        amount = abs(balance) if quantify and group.party and key in source else None
        sources = tuple(f"{TB_SHEET}!{line}" for line in getattr(group, "source_rows", ())) or (group.source,)
        position = group.source if len(sources) == 1 else f"{group.source}（组内 {len(sources)} 行）"
        findings.append(Finding(key, position, label, balance, detail, "RJE 待确认", rule.debit, rule.credit,
                                amount, scope_codes=(code,), group_sources=sources))
    return rules, tuple(findings)


def opening_suggestions(differences):
    key = "OPENING_ROLLFORWARD"
    rule = Rule((), "期初滚存差异", "本期未审期初及上年审定期末",
                "核对上期已批准分录和本期入账记录。若确认漏记，按原分录核实对方科目后办理期初滚调。")
    findings = []
    for item in differences:
        difference = item.difference
        if difference is None:
            missing = "本期未审期初" if item.opening is None else "上年审定期末"
            detail = f"缺少可比的{missing}余额。请补齐明细或核对科目及辅助核算映射。"
            findings.append(Finding(key, item.position, item.label, None, detail, "期初明细待补", scope_codes=(item.code,)))
            continue
        if item.review_only_reason:
            detail = f"期初差异 {difference:.2f}。{item.review_only_reason}"
            findings.append(Finding(key, item.position, item.label, None, detail, "期初滚存待核对", scope_codes=(item.code,)))
            continue
        counterpart = "待核实对方科目"
        debit, credit = (counterpart, item.label) if difference > ZERO else (item.label, counterpart)
        detail = (f"期初差异 {difference:.2f}。核查是否属于上期审计调整未入账。"
                  "建议分录以本期未审期初调整到上年审定期末为方向。")
        findings.append(Finding(key, item.position, item.label, None, detail, "期初滚调待复核",
                                debit, credit, abs(difference), scope_codes=(item.code,)))
    return ({key: rule} if findings else {}), tuple(findings)

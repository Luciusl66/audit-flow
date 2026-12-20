"""The ledger produces rows, never Excel coordinates. All balances are debit-positive."""
from collections import defaultdict
from dataclasses import dataclass, replace
from decimal import Decimal

from core.accounts import Ledger, net_sides
from core.reconcile import Gate, check_conservation, check_opening, opening_differences
from core.schema import PRIOR_AMOUNT_FIELDS, ZERO
from core.validation import check_gl_conservation, turnover_issues
from core.v2.boundary import require


@dataclass(frozen=True)
class Row:
    code: str
    name: str
    aux: str | None
    opening: Decimal
    debit: Decimal
    credit: Decimal
    closing: Decimal
    prior: Decimal | None
    source: str


def balance(rows, indices):
    return (net_sides(rows, indices, "open_debit", "open_credit"),
            sum((rows[i-2].period_debit for i in indices), ZERO),
            sum((rows[i-2].period_credit for i in indices), ZERO),
            net_sides(rows, indices, "close_debit", "close_credit"))


def preflight(imported, complete):
    data, controls = imported.data, imported.controls
    ledger = Ledger(data)
    base_count = len(imported.lines["tb"])
    conservation, _ = check_conservation(replace(data, tb=data.tb[:base_count]), *controls["tb"])
    start = base_count
    parents = set(ledger.parents.values())
    for key, lines in imported.lines.items():
        if key.startswith("aux_tb"):
            count, totals = controls[key]
            rows = data.tb[start:start+len(lines)]
            start += len(lines)
            require(all(r.account_code not in parents for r in rows), "独立辅助余额仅允许挂接到末级科目。")
            conservation.compare(key, "辅助余额行数不符", len(rows), count)
            for field, value in totals.items():
                conservation.compare(key, "辅助余额金额不守恒", sum(getattr(r, field) for r in rows), value)
    conservation.compare("余额表", "合并后行数不符", len(data.tb), start)
    check_gl_conservation(conservation, data, controls["gl"])
    if data.prior_tb:
        count, totals = controls["prior"]
        conservation.compare("上年", "上年行数不符", len(data.prior_tb), count)
        for field, value in totals.items():
            conservation.compare("上年", "上年金额不符", sum(getattr(r, field) for r in data.prior_tb), value)
    coverage = Gate("2. 科目覆盖", "每笔序时账必须可定位至余额表")
    cross = Gate("3. 账表勾稽", "借正贷负，逐科目核对本期发生额和余额滚转")
    vouchers = defaultdict(Decimal)
    for i, r in enumerate(data.gl, 2):
        if r.account_code not in ledger.by_code:
            coverage.add(f"GL {i}", "缺少对应余额表科目")
        vouchers[r.date, r.voucher_no] += r.debit - r.credit
    if complete:
        for (day, number), v in vouchers.items():
            cross.compare(f"凭证 {day.isoformat()} / {number}", "凭证借贷不平", v, ZERO)
        opening, debit, credit, closing = balance(data.tb, [i for group in ledger.current.roots.values() for i in group])
        for key, n in (("期初", opening), ("发生额", debit-credit), ("期末", closing)):
            cross.compare(key, "全账借贷不平", n, ZERO)
    else:
        cross.add("范围", "未确认全账及完整凭证，未核对整套借贷平衡", warning=True)
    for issue in ledger.grain_issues():
        cross.add(*issue)
    for issue in turnover_issues(ledger, ledger.current.roots, aux_mapped=imported.aux_mapped):
        cross.add(*issue)
    for i, r in enumerate(data.tb, 2):
        cross.compare(f"TB {i}", "余额滚转差异", r.open_debit-r.open_credit+r.period_debit-r.period_credit,
                      r.close_debit-r.close_credit)
    children = defaultdict(list)
    for child, parent in ledger.parents.items():
        children[parent].extend(ledger.current.controls[child])
    for code, rows in ledger.by_code.items():
        require(len({r.level for _, r in rows}) == 1, "同一科目级次冲突。")
        detail = children[code] or [i for i, r in rows if r.aux_name]
        if detail:
            for label, a, b in zip(("期初", "借方", "贷方", "期末"), balance(data.tb, detail),
                                   balance(data.tb, ledger.current.controls[code]), strict=True):
                cross.compare(code, f"下级或辅助汇总与{label}不符", a, b)
    return ledger, [conservation, coverage, cross, Gate("4. 公式与写入", "公式、缓存与逐格金额回读"),
                    check_opening(data, opening_differences(ledger))]


def paper(ledger, lines, kind, roots):
    require(kind in ("detail", "summary") and roots and set(roots) <= ledger.current.roots.keys(),
            "底稿科目范围未匹配。")
    sources = [f"TB {n}" for n in lines["tb"]]
    sources.extend(f"{source.upper()} {n}" for source, numbers in lines.items() if source.startswith("aux_tb")
                   for n in numbers)
    for code in roots:
        groups = [(code, None, ledger.current.roots[code])] if kind == "summary" else [
            (r.account_code, r.aux_name, (i,)) for i, r in ledger.leaves[code]]
        for key, aux, indices in groups:
            prior = ledger.prior.controls.get(key) if aux is None else ledger.prior.exact.get((key, aux))
            previous = net_sides(ledger.data.prior_tb, prior, *PRIOR_AMOUNT_FIELDS) if prior else None
            yield Row(key, ledger.name(key), aux, *balance(ledger.data.tb, indices), previous,
                      ", ".join(sources[i-2] for i in indices))

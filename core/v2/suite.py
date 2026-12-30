"""Bind confirmed roots once, then derive the six schedules from standard records."""
from collections import defaultdict
from dataclasses import dataclass

from core.schema import ZERO
from core.v2.boundary import require
from core.v2.catalog import ITEMS, VERSION, MONTHS, candidates
from core.v2.model import Row, paper
from core.v2.report_items import canonical


@dataclass(frozen=True)
class SuitePlan:
    mapping: dict


def propose_suite(ledger, choose):
    bindings = {}
    for code in ledger.current.roots:
        name = ledger.name(code)
        options = candidates(name)
        line = ledger.by_code[code][0][0]
        item = options[0] if len(options) == 1 else choose(line, options)
        bindings[code] = [name, item]
    return {"version": VERSION, "roots": bindings}


def validate_suite(ledger, mapping):
    require(isinstance(mapping, dict) and mapping.keys() == {"version", "roots"}
            and mapping["version"] == VERSION and isinstance(mapping["roots"], dict)
            and mapping["roots"].keys() == ledger.current.roots.keys() and mapping["roots"],
            "六册版本或一级科目范围变化，需重新确认。")
    seen = set()
    for code, pair in mapping["roots"].items():
        name = ledger.name(code)
        line = ledger.by_code[code][0][0]
        require(all(r.level == 1 and r.account_name == name for _, r in ledger.by_code[code])
                and canonical(name) not in seen, f"标准余额表第 {line} 行一级科目重名或层级异常。")
        seen.add(canonical(name))
        options = candidates(name)
        require(isinstance(pair, list) and len(pair) == 2 and pair[0] == name
                and isinstance(pair[1], str) and pair[1] in (options or ITEMS),
                f"标准余额表第 {line} 行归属无效或名称变化。")


@dataclass(frozen=True)
class Entry:
    row: Row
    values: tuple
    months: tuple = ()


@dataclass(frozen=True)
class Group:
    control: Row
    values: tuple
    entries: list


def balance_values(row):
    return row.prior, row.opening, row.debit, row.credit, row.closing


def profit_group(item, control, rows, postings, gates, complete):
    # All GL rows participate in turnover checks. Only explicitly classified
    # closing vouchers are excluded from the period result and monthly breakdown.
    by_key = defaultdict(list)
    keys = {(row.code, row.aux or "") for row in rows}
    for tx in postings:
        key = tx.account_code, tx.aux_name or ""
        if key in keys:
            by_key[key].append(tx)
    entries = []
    for row in rows:
        group = by_key[row.code, row.aux or ""]
        months = [ZERO] * 12
        if (sum((t.debit for t in group), ZERO), sum((t.credit for t in group), ZERO)) != (row.debit, row.credit):
            gates[2].add(row.source, "损益明细借贷发生额无法逐户核对，未填该行发生额")
            entries.append(Entry(row, (None, None)))
            continue
        for tx in group:
            if not tx.is_profit_close:
                months[tx.date.month - 1] += item.sign * (tx.debit - tx.credit)
        amount = item.sign * (row.debit - row.credit - sum(
            (t.debit - t.credit for t in group if t.is_profit_close), ZERO))
        require(sum(months, ZERO) == amount, "损益分月发生额不符。")
        # A prior balance is not a prior year's turnover.
        monthly = tuple(months) if complete and MONTHS[0] in item.extras else ()
        entries.append(Entry(row, (None, amount), monthly))
    unbound = [tx for tx in postings if (tx.account_code, tx.aux_name or "") not in keys]
    if unbound:
        gates[2].add(control.code, "序时账未匹配损益明细，未填本项目相关一级科目")
        entries = [Entry(row, (None, None)) for row in rows]
    net = sum((t.debit - t.credit for t in postings if not t.is_profit_close), ZERO)
    return Group(control, (None, item.sign * net), entries)


def schedules(ledger, imported, plan, gates, complete):
    validate_suite(ledger, plan.mapping)
    roots = ledger.current.roots
    details = defaultdict(list)
    for row in paper(ledger, imported.lines, "detail", roots):
        details[ledger.owner(row.code)].append(row)
    result = defaultdict(list)
    for control in paper(ledger, imported.lines, "summary", roots):
        code = control.code
        item = ITEMS[plan.mapping["roots"][code][1]]
        rows = details[code]
        require(rows, "一级科目缺少可用明细。")
        if item.profit:
            group = profit_group(item, control, rows, ledger.gl_by_root.get(code, ()), gates, complete)
        else:
            group = Group(control, balance_values(control), [Entry(r, balance_values(r)) for r in rows])
        for i, expected in enumerate(group.values):
            values = [entry.values[i] for entry in group.entries]
            if expected is not None and None not in values:
                gates[2].compare(code, f"{item.name} 第 {i+1} 金额列明细与一级控制数不符",
                                 sum(values, ZERO), expected)
        result[item.name].append(group)
    return result

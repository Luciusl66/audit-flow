"""Keep detailed monetary evidence off the console for private sources."""

from core.master_tb import STAGES
from core.reconcile import cached_money, console_lines, money


def print_batch(gates, controls, results, skipped, roll_findings, master, master_health,
                master_layout, master_calculation, show_amounts):
    cross, health = gates[2:4]
    lines = console_lines(gates, controls, None, show_amounts=show_amounts)
    for line in lines[:-1]:
        print(line)
    if show_amounts:
        for position, issue, difference, _ in (*cross.findings, *health.findings):
            print(f"  {position} | {issue}" + (f" | diff={money(difference)}" if difference is not None else ""))
        for finding in roll_findings:
            if finding.draft_amount is not None:
                print(f"  期初滚调建议 | 借={finding.debit} | 贷={finding.credit} | 金额={money(finding.draft_amount)} | 待复核")
    for code in skipped:
        print(f"SUBJECT {code} SKIPPED | 本期 TB 无匹配科目")
    for result in results:
        code, archetype = result.code, result.archetype
        cross, health, local_opening, balances = result.cross, result.health, result.opening, result.balances
        line = f"SUBJECT {code} {archetype} | gate3={cross.status} gate4={health.status} gate5={local_opening.status}"
        if show_amounts:
            summary, detail, raw = balances
            diff = detail - raw if detail is not None else None
            line += f" | summary={money(summary)} detail={money(detail)} raw={money(raw)} diff={money(diff)}"
        print(line)
    print(f"MASTER TB {master.status} | 公式健康度={master_health.status} | backend={master_calculation.backend}")
    if show_amounts:
        for stage, check in zip(STAGES, master_layout.differences, strict=True):
            cache = master_calculation.caches.get(check.position)
            diff = "SKIPPED" if check.expected == "" and cache and cache.value == "" else money(cached_money(cache))
            print(f"  {stage}借贷差额={diff}")
    print(lines[-1])

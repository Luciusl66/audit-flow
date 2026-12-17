"""Keep detailed monetary evidence off the console for private sources."""

from core.master_tb import STAGES
from core.reconcile import cached_money, console_lines, money
from core.workbook_text import RECALC_ENGINES, STATUS_TEXT, explanation, position_label


def print_batch(gates, controls, results, skipped, roll_findings, master, master_health,
                master_layout, master_calculation, show_amounts):
    cross, health = gates[2:4]
    lines = console_lines(gates, controls, None, show_amounts=show_amounts)
    for line in lines[:-1]:
        print(line)
    if show_amounts:
        for position, issue, difference, _ in (*cross.findings, *health.findings):
            print(f"  {position_label(position)} | {explanation(issue)}"
                  + (f" | 差额={money(difference)}" if difference is not None else ""))
        for finding in roll_findings:
            if finding.draft_amount is not None:
                print(f"  期初滚调建议 | 借={finding.debit} | 贷={finding.credit} | 金额={money(finding.draft_amount)} | 待复核")
    for item in skipped:
        print(f"底稿 {item} 未执行 | 本期科目余额表无匹配科目")
    for result in results:
        cross, health, local_opening, balances = result.cross, result.health, result.opening, result.balances
        line = (f"底稿 {result.output_name.removesuffix('.xlsx')} | 跨表勾稽={STATUS_TEXT[cross.status]} "
                f"公式检查={STATUS_TEXT[health.status]} 期初勾稽={STATUS_TEXT[local_opening.status]}")
        if show_amounts:
            summary, detail, raw = balances
            diff = detail - raw if detail is not None else None
            line += f" | 汇总={money(summary)} 明细={money(detail)} 科目余额表={money(raw)} 差额={money(diff)}"
        print(line)
    print(f"项目总试算平衡表 {STATUS_TEXT[master.status]} | 公式检查={STATUS_TEXT[master_health.status]}"
          f" | 重算方式={RECALC_ENGINES.get(master_calculation.backend, '本地重算')}")
    if show_amounts:
        for stage, check in zip(STAGES, master_layout.differences, strict=True):
            cache = master_calculation.caches.get(check.position)
            diff = "未执行" if check.expected == "" and cache and cache.value == "" else money(cached_money(cache))
            print(f"  {stage}借贷差额={diff}")
    print(lines[-1])

"""Two independent balanced synthetic ledgers. No operator records as inputs."""
from dataclasses import replace
from datetime import date
from decimal import Decimal

from core.accounts import Ledger
from core.schema import StandardData, StandardGL, StandardTB, ZERO, validate
from core.v2.boundary import require
from core.v2.model import paper
from core.v2.report_items import COMPONENTS, aggregate, binding, by_name
from core.validation import turnover_issues


def example(item, scenario, *, components=None, credit_normal=False, children=2, codes=None, contra="X999"):
    names = components or COMPONENTS.get(item, (item,))
    mapping = binding(item, list(names))
    prefix = ("A", "Z")[scenario]
    tb, gl = [], []
    for j, name in enumerate(names, 1):
        code = codes[name] if codes else f"{prefix}{j:03d}"
        parts = []
        for k in range(1, (children+1 if len(names) == 1 else 2)):
            child = f"{code}.{k}" if len(names) == 1 else code
            factor = Decimal((10*j+k)*(scenario+1))
            opening = Decimal("10.03") * factor
            debit, credit = Decimal("3.02")*factor, Decimal("1.01")*factor
            label = f"合成明细{k}" if child != code else name
            parts.append(StandardTB(child, label, 1 if child == code else 2, "借", opening, ZERO,
                                    debit, credit, opening+debit-credit, ZERO))
            day = date(2025, k, 1)
            for side, d, c in (("D", debit, ZERO), ("C", ZERO, credit)):
                number = f"S{j}{k}{side}"
                gl.append(StandardGL(day, number, "合成", child, d, c, ""))
                gl.append(StandardGL(day, number, "合成", contra, c, d, ""))
        if len(parts) > 1:
            tb.append(StandardTB(code, name, 1, "借", sum(p.open_debit for p in parts), ZERO,
                                 sum(p.period_debit for p in parts), sum(p.period_credit for p in parts),
                                 sum(p.close_debit for p in parts), ZERO))
        tb.extend(parts)
    tops = [r for r in tb if r.level == 1]
    tb.append(StandardTB(contra, "合成对方科目", 1, "贷", ZERO, sum(p.open_debit for p in tops),
                         sum(p.period_credit for p in tops), sum(p.period_debit for p in tops),
                         ZERO, sum(p.close_debit for p in tops)))
    if credit_normal:
        tb = [replace(t, direction="贷" if t.open_debit else "借",
                      open_debit=t.open_credit, open_credit=t.open_debit,
                      period_debit=t.period_credit, period_credit=t.period_debit,
                      close_debit=t.close_credit, close_credit=t.close_debit) for t in tb]
        gl = [replace(g, debit=g.credit, credit=g.debit) for g in gl]
    data = StandardData(tuple(tb), tuple(gl))
    validate(data)
    ledger = Ledger(data)
    roots = by_name(ledger, mapping)
    require(not list(turnover_issues(ledger, ledger.current.roots)))
    lines = {"tb": list(range(2, len(tb)+2))}
    detail = list(paper(ledger, lines, "detail", roots))
    summary = aggregate(item, tuple(paper(ledger, lines, "summary", roots)))
    if credit_normal:
        def presentation(r):
            return replace(r, opening=-r.opening, closing=-r.closing)
        detail, summary = list(map(presentation, detail)), presentation(summary)
    require(all(sum(getattr(r, f) for r in detail) == getattr(summary, f)
                for f in ("opening", "debit", "credit", "closing")))
    monthly = []
    for month in range(1, 13):
        records = [r for r in ledger.gl_rows(roots) if r.date.month == month]
        monthly.append({k: sum((getattr(r, k) for r in records), ZERO) for k in ("debit", "credit")})
    return dict(roots=roots, mapping=mapping, summary=summary, detail=detail, monthly=monthly)


def proposals(entry, data):
    """Do not independently fill a guide when it already has a source schedule."""
    candidates = [s for s in entry["sheets"] if "inputs" in s]
    primary = [s for s in candidates if s["role"] in ("detail", "monthly")]
    require(len(primary or candidates) == 1, "多个同类数据区，须确认口径")
    page, = primary or candidates
    role = page["role"]
    records = data["monthly"] if role == "monthly" else data["detail"]
    require(len(records) == page["count"], "明细行数与已识别空白区域不匹配")
    planned = {}
    for n, record in enumerate(records):
        row = page["start"] + n
        values = record if role == "monthly" else vars(record) | {"current": record.debit-record.credit}
        keys = list(page["inputs"])
        if role != "monthly":
            keys += [key for key in ("name", "code") if key in page["columns"]]
        for key in keys:
            value = values[key]
            if key == "name":
                value = f"合成明细{n+1}"
            planned[page["index"], row, page["columns"][key]] = value
    return page, planned

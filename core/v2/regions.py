"""Conservative structural mapping for blank financial statement templates.

Coordinates in this module are one-based. A proposal never authorizes a real-data
write. Unknown, evidence-dependent and ambiguous regions are deliberately omitted.
"""
import re
from collections import defaultdict

from core.v2.templates import LOOKUP

DENY = re.compile("函证|监盘|盘点|抽查|检查|测试|控制|凭证|抽样|核查|披露|附注|程序表|合同检查|截止|"
                  "访谈|审批|询证|替代程序|审计结论|清查|计价|账龄分析|期后|减值测试|BOM|分摊", re.I)
SPECIAL = re.compile("测算|折旧|摊销|重算|重估|单项资产|资产卡片|计息|利息计算|固定资产明细")
SUM = re.compile(r"^(?:[一二三四五六七八九十0-9.、()（）]+)?(?:合计|小计|总计|净额|共计)$")
FIELDS = LOOKUP | {
    "项目": "name", "科目": "name", "项目科目": "name", "科目项目": "name", "明细科目": "name",
    "单位名称": "name", "客户名称": "name", "供应商名称": "name", "名称": "name",
    "期初账面余额": "opening", "期末账面余额": "closing", "期初数": "opening", "期末数": "closing",
    "期初金额": "opening", "期末金额": "closing", "本期数": "current", "本年数": "current",
    "本期发生额": "current", "上期数": "previous", "上年数": "previous",
    "月份": "month", "月": "month", "借方数": "debit", "贷方数": "credit",
    "借方金额": "debit", "贷方金额": "credit", "借方": "debit", "贷方": "credit",
}
SUBHEAD = re.compile("调整前|调整后|审计调整|调整金额|重分类|未审|审定|比例|索引|^金额$|^备注$|"
                     "^账面余额$|原币|本位币|坏账|减值|^汇率$|^借方$|^贷方$|^序号$|^索引号$")


def compact(v):
    if not isinstance(v, str) or v.startswith("=") or len(v) > 80:
        return ""
    return re.sub(r"[\s()（）:：/、]", "", v)


def role(title, rows):
    label = compact(title)
    if "目录" in label or "索引表" in label:
        return "index"
    titles = [compact(v) for r in rows[:5] for v in r if isinstance(v, str) and len(v) < 50]
    subject = " ".join([label, *(x for x in titles if x.endswith(("表", "记录", "测试", "检查")))])
    if DENY.search(subject):
        return "excluded"
    if SPECIAL.search(subject):
        return "special"
    if re.search("导引表|引导表|审定表|余额汇总表", subject):
        return "guide"
    if re.search("月度|分月|各月", subject):
        return "monthly"
    if "明细表" in subject:
        return "detail"
    return "unknown"


def _columns(row):
    found = defaultdict(list)
    for col, v in enumerate(row, 1):
        label = compact(v)
        key = FIELDS.get(label)
        if not key:
            match = re.fullmatch(r"(?:本期|本年)?(借方|贷方)(?:发生|发生额|数|金额|发生数)?", label)
            if match:
                key = FIELDS[match[1]]
            elif label.startswith(("项目", "科目")) and "科目" in label and len(label) <= 10:
                key = "name"
        if key:
            found[key].append(col)
    return {k: v[0] for k, v in found.items() if len(v) == 1}


def _empty(v):
    return v is None or v == ""


def detect_region(title, rows, formulas, merges=(), *, visible=True):
    """Use actual header semantics, merge boundaries and repeated data slots."""
    kind = role(title, rows) if visible else "hidden"
    report = {"role": kind, "reason": "不在基础刷数范围"}
    if kind not in ("detail", "guide", "monthly"):
        return report
    report["reason"] = "未定位唯一的基础金额区域"
    anchors = []
    for i, row in enumerate(rows[:35], 1):
        cols = _columns(row)
        if "month" in cols and ("debit" in cols or "credit" in cols or "closing" in cols):
            report.update(role="monthly", reason="需确认月份、发生额口径或分项归属")
            if {"debit", "credit"} <= cols.keys():
                anchors.append((i, cols))
        elif ("opening" in cols and "closing" in cols or "current" in cols) and (
                "name" in cols or "code" in cols or {"debit", "credit"} <= cols.keys()):
            anchors.append((i, cols))
    if len(anchors) != 1:
        return report
    first, cols = anchors[0]
    last = first
    for r1, c1, r2, c2 in merges:
        if r1 == first and c1 in cols.values():
            last = max(last, r2)
    for i in range(first+1, min(first+4, len(rows))+1):
        if any(SUBHEAD.search(compact(v)) for v in rows[i-1]) and not any(
                SUM.fullmatch(compact(v)) for v in rows[i-1]):
            last = max(last, i)
        else:
            break
    report.update(header=first, end=last, columns=cols)
    if last-first > 4:
        return report
    if "month" in cols:
        kind = "monthly"
        if not {"debit", "credit"} <= cols.keys():
            return report
    if "current" in cols and ("debit" in cols or "credit" in cols):
        return report
    # Use only the unadjusted side, never a provision, adjusted amount or a ratio.
    for field, col in cols.items():
        if field not in ("opening", "closing", "debit", "credit", "current"):
            continue
        under = [compact(r[col-1]) for r in rows[first:last] if col <= len(r)]
        if any(re.search("调整后|审定|调整金额|审计调整|比例|外币|原币|减值|准备|重分类", v) for v in under):
            report["reason"] = "金额列含多币种、准备或调整口径"
            return report
    amt = [k for k in ("opening", "debit", "credit", "closing", "current") if k in cols]
    if ("debit" in cols) != ("credit" in cols):
        return report
    if any(any(compact(v) in ("原币金额", "原币", "本位币金额") for v in row) for row in rows[first-1:last]):
        report["reason"] = "原币与本位币须人工确认"
        return report
    slots, bound, blocked, linked = [], None, False, []
    for i, row in enumerate(rows[last:], last+1):
        def value(c):
            return row[c-1] if 0 < c <= len(row) else None
        left = min(cols[k] for k in amt)
        labels = [compact(v) for v in row[:left]]
        if any(SUM.fullmatch(v) for v in labels):
            if slots or linked:
                bound = i
                break
            continue
        if any(re.search("审计说明|审计结论|审计程序|复核意见|审计调整事项|填表说明|^注[0-9]*$", t) for t in labels):
            break
        fixed = [k for k in amt if (i, cols[k]) in formulas]
        if any(not _empty(value(cols[k])) for k in amt if k not in fixed):
            blocked = True
            continue
        keys = [k for k in amt if k not in fixed]
        if not keys:
            linked.append(i)
            continue
        if kind == "guide" and any((i, col) in formulas for col in cols.values()):
            continue
        if kind == "monthly":
            month = str(value(cols["month"])).strip().removesuffix("月").removesuffix(".0")
            if not re.fullmatch("0?[1-9]|1[0-2]", month):
                continue
            keys = [k for k in keys if k in ("debit", "credit")]
            if len(keys) != 2:
                continue
        elif any(not _empty(value(c)) or (i, c) in formulas for c in range(1, left)
                 if not (isinstance(value(c), (float, int)) and c not in cols.values())):
            # Fixed item rows cannot be assigned an arbitrary synthetic customer.
            continue
        if any(k in fixed for k in ("opening", "debit", "credit", "current")):
            continue
        if not keys:
            continue
        if any(r1 <= i <= r2 and any(c1 <= cols[k] <= c2 for k in keys)
               for r1, c1, r2, c2 in merges):
            continue
        slots.append((i, keys))
    report.update(total=bound, linked=len(linked))
    if blocked:
        report["reason"] = "金额区已有常量或混合记录"
    elif not slots and linked:
        report["reason"] = "原有公式取数，须由明细驱动"
    elif not slots:
        report["reason"] = "没有可确认的空白输入行"
    elif not bound:
        report["reason"] = "未识别下方合计边界"
    elif kind == "monthly" and (len(slots) != 12 or
            [str(rows[i-1][cols["month"]-1]).strip().removesuffix("月").removesuffix(".0").lstrip("0")
             for i, _ in slots] != list(map(str, range(1, 13)))):
        report["reason"] = "月份不连续或缺少可写的借贷列"
    else:
        length = 12 if kind == "monthly" else 2
        for pos in range(len(slots)-length+1):
            section = slots[pos:pos+length]
            if all(i == section[0][0]+n and keys == section[0][1] for n, (i, keys) in enumerate(section)):
                report.update(start=section[0][0], count=length, inputs=section[0][1], reason="候选数据区")
                break
        else:
            report["reason"] = "连续空白行不足或公式分布不一致"
    return report


def trace_components(item, pages, tables, links, formulas, *, mapping=None):
    """Match a named guide row to its detail subtotal by two independent references."""
    from core.v2.report_items import COMPONENTS, binding, canonical

    if mapping is not None:
        if canonical(mapping["item"]) != canonical(item):
            return []
        names = binding(item, mapping["accounts"])["accounts"]
    else:
        names = COMPONENTS.get(item, ())
    if not names:
        return []
    details = {s["index"] for s in pages if s["role"] == "detail"}
    sections, seen = {}, set()
    for guide in pages:
        if guide["role"] != "guide" or not {"opening", "closing", "name"} <= guide.get("columns", {}).keys():
            continue
        cols, tab = guide["columns"], guide["index"]
        for r, row in enumerate(tables[tab], 1):
            if len(row) < cols["name"]:
                continue
            name = canonical(compact(row[cols["name"]-1]))
            if name not in names:
                continue
            if name in seen:
                return []
            seen.add(name)
            a = links.get((tab, r, cols["opening"]))
            b = links.get((tab, r, cols["closing"]))
            if not a or not b or a[:2] != b[:2] or a[0] not in details or a[2] == b[2]:
                continue
            dest, total, first = a
            grid = tables[dest]
            if total > len(grid) or not any(SUM.fullmatch(compact(v)) for v in grid[total-1]):
                continue
            if a not in formulas or b not in formulas:
                continue
            for h in range(total-1, 0, -1):
                fields = _columns(grid[h-1])
                if "opening" not in fields or "closing" not in fields:
                    continue
                if not fields["opening"] <= first < fields["closing"] <= b[2]:
                    break
                header_end = h
                if (first, b[2]) != (fields["opening"], fields["closing"]):
                    markers = [m for m in range(h+1, min(h+5, total))
                               if len(grid[m-1]) >= b[2] and
                               all(compact(grid[m-1][col-1]) in ("本位币金额", "本币金额", "人民币金额")
                                   for col in (first, b[2]))]
                    if len(markers) != 1:
                        break
                    header_end = markers[0]
                else:
                    while header_end < total-1 and any(SUBHEAD.search(compact(v)) for v in grid[header_end]):
                        header_end += 1
                amounts = {"opening": first, "closing": b[2]}
                if {"debit", "credit"} <= fields.keys():
                    amounts.update(debit=fields["debit"], credit=fields["credit"])
                if len(set(amounts.values())) != len(amounts) or header_end+1 >= total:
                    break
                sections[name] = dict(component=name, guide=tab, guide_row=r, detail=dest,
                                      first=header_end+1, total=total, columns=amounts,
                                      references={"opening": a[2], "closing": b[2]})
                break
    if set(sections) != set(names) or len({(s["detail"], s["total"]) for s in sections.values()}) != len(names):
        return []
    return [sections[n] for n in names]

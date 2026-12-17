"""Name-based financial statement grouping, independent of firm and ledger numbering."""
from collections import defaultdict
from pathlib import PurePath
import re
import unicodedata

from core.v2.boundary import require
from core.v2.model import Row

# Suggestions only. Confirm the actual scope, presentation and any reclassifications locally.
COMPONENTS = {
    "货币资金": ("库存现金", "银行存款", "其他货币资金"),
    "营业收入": ("主营业务收入", "其他业务收入"),
    "营业成本": ("主营业务成本", "其他业务成本"),
}
ALIASES = {"现金": "库存现金", "其它货币资金": "其他货币资金", "其它业务收入": "其他业务收入",
           "其它业务成本": "其他业务成本", "预付账款": "预付款项", "预收账款": "预收款项"}


def normal(text):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text))


def is_reference(path):
    """Skip explicitly labelled reference tables, including a whole example folder."""
    return any("参考表" in normal(part) for part in str(path).replace("\\", "/").split("/"))


def identity(filename):
    """Index is display metadata only. Never pass it to an account lookup."""
    text = normal(PurePath(filename).stem)
    found = re.match(r"^(?:[A-Za-z]*\d+(?:[.-]\d+)*)(?=[^\d]|$)", text)
    index = found[0] if found else ""
    text = text[len(index):].strip("-._、")
    text = re.sub(r"(?:基础表格|基础表|导引表|审定表|余额明细表|发生额明细表|明细表|工作底稿|底稿)(?:\(\d+\))?$", "", text)
    return index, text.strip("-._、")


def canonical(text):
    key = normal(text)
    return ALIASES.get(key, key)


def binding(item, names):
    require(isinstance(item, str) and normal(item) and isinstance(names, list) and names
            and all(isinstance(n, str) and normal(n) for n in names), "须确认报表项目和实际科目名称。")
    keys = [canonical(n) for n in names]
    require(len(set(keys)) == len(keys), "重复或同义科目，请核对名称。")
    return {"item": normal(item), "accounts": keys}


def by_name(ledger, spec):
    require(isinstance(spec, dict) and set(spec) == {"item", "accounts"})
    spec = binding(spec["item"], spec["accounts"])
    index = defaultdict(list)
    for code in ledger.current.roots:
        entries = ledger.by_code[code]
        names = {canonical(r.account_name) for _, r in entries}
        if not names.isdisjoint(spec["accounts"]):
            require(len(names) == 1 and all(r.level == 1 for _, r in entries), "一级科目名称或层级冲突。")
            index[next(iter(names))].append(code)
    result = []
    for key in spec["accounts"]:
        require(len(index[key]) == 1, "报表项目所需科目缺失或重名，请重新确认映射。")
        result.append(index[key][0])
    return result


def ordered_rows(labels, schedules):
    """A guide is either one report total or a permutation of all confirmed roots."""
    require(all(isinstance(v, str) and normal(v) and not v.startswith("=") for v in labels),
            "固定项目名称不完整或含公式。")
    keys = list(map(canonical, labels))
    item, = schedules["item"]
    if keys == [canonical(item.name)]:
        return (item,)
    records = {canonical(r.name): r for r in schedules["summary"]}
    require(len(set(keys)) == len(keys) == len(records) == len(schedules["summary"])
            and set(keys) == set(records), "固定项目与已确认科目名称不一一对应。")
    return tuple(records[k] for k in keys)


def aggregate(item, rows):
    require(rows, "没有可归集的一级科目。")
    return Row("", item, None, *(sum(getattr(r, field) for r in rows)
                                 for field in ("opening", "debit", "credit", "closing")),
               None if any(r.prior is None for r in rows) else sum(r.prior for r in rows),
               " / ".join(r.source for r in rows))

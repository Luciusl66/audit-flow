"""Finite, explicitly selected transformations on one source row at a time."""
import re

from core.schema import AuditError, account_code, account_level, optional_text, text_value
from core.v2.boundary import require

ENCODINGS = ("utf-8-sig", "utf-8", "gb18030")
SUBTOTALS = ("合计", "总计", "小计")
SKIPPABLE = (*SUBTOTALS, "本月合计", "本年累计", "过次页", "承前页")
BASE_CURRENCIES = ("人民币", "CNY", "综合本位币")
OPTIONS = {
    "gl": {"fill_down", "join_voucher", "aux_columns", "code_name_split"},
    "tb": {"aux_columns", "code_name_split", "infer_level", "infer_direction"},
    "prior": set(),
}


def subset(items, allowed):
    require(type(items) is list and items and all(x in allowed for x in items)
            and len(set(items)) == len(items), "清洗选项不在允许范围内。")


def derived(kind, rules, width):
    """Map generated roles to their input columns. Never reuse a monetary column."""
    require(type(rules) is dict and rules.keys() <= OPTIONS[kind] | {"currency_filter", "skip_keywords"},
            "未知或不适用的清洗选项。")
    result = {}
    if "fill_down" in rules:
        subset(rules["fill_down"], ("date", "voucher_no"))
    if "skip_keywords" in rules:
        subset(rules["skip_keywords"], SKIPPABLE)
    if "join_voucher" in rules:
        opt = rules["join_voucher"]
        require(type(opt) is dict and set(opt) == {"word_col", "num_col", "sep"}
                and opt["sep"] in ("", "-", " "))
        result["voucher_no"] = [opt["word_col"], opt["num_col"]]
    if "aux_columns" in rules:
        opt = rules["aux_columns"]
        require(type(opt) is dict and set(opt) == {"mode", "cols", "sep"}
                and opt["mode"] in ("first_non_empty", "join") and type(opt["cols"]) is list
                and opt["cols"] and opt["sep"] in (" / ", "/", "-", " ", "|"))
        result["aux_name"] = opt["cols"]
    if "code_name_split" in rules:
        opt = rules["code_name_split"]
        require(type(opt) is dict and set(opt) == {"mode", "col"}
                and opt["mode"] in ("bracket", "space", "slash"))
        result.update(account_code=[opt["col"]], account_name=[])
    if "infer_level" in rules:
        opt = rules["infer_level"]
        require(type(opt) is dict and opt.get("mode") in ("delimiter", "lengths"))
        if opt["mode"] == "lengths":
            require(set(opt) == {"pattern", "mode"} and type(opt["pattern"]) is list and opt["pattern"]
                    and all(type(n) is int and n > 0 for n in opt["pattern"]) and sum(opt["pattern"]) <= 64)
        else:
            require(set(opt) == {"mode"})
        result["level"] = []
    if "infer_direction" in rules:
        opt = rules["infer_direction"]
        require(type(opt) is dict and set(opt) == {"mode", "by_root"} and opt["mode"] == "confirmed_map"
                and type(opt["by_root"]) is dict and opt["by_root"])
        try:
            require(all(k == account_code(k) and d in ("借", "贷", "平") for k, d in opt["by_root"].items()))
        except ValueError:
            raise AuditError("一级科目方向表无效。") from None
        result["direction"] = []
    if "currency_filter" in rules:
        opt = rules["currency_filter"]
        require(type(opt) is dict and set(opt) == {"col", "keep"})
        subset(opt["keep"], BASE_CURRENCIES)
        result["currency"] = [opt["col"]]
    indexes = [i for columns in result.values() for i in columns]
    require(all(type(i) is int and 0 <= i < width for i in indexes) and len(set(indexes)) == len(indexes),
            "清洗列越界或重复。")
    return result


def present(value):
    return value is not None and bool(str(value).strip())


def normalized_code(value):
    return account_code(str(value) if type(value) is int else value)


def level_and_root(code, option):
    if option["mode"] == "delimiter":
        parts = re.split(r"[._/-]", code)
        require(all(parts), "科目编码层级分隔无效。")
        return len(parts), parts[0]
    length = 0
    for level, size in enumerate(option["pattern"], 1):
        length += size
        if length == len(code):
            return level, code[:option["pattern"][0]]
    raise AuditError("科目编码长度与已确认层级规则不符。")


def clean_row(row, item, rules, previous, subtotals):
    """Return a fixed exclusion reason, or finish the mapped record in place."""
    def at(i):
        return row[i] if i < len(row) else None

    split = rules.get("code_name_split")
    if split:
        item["account_code"] = at(split["col"])
    code, name = item.get("account_code"), item.get("account_name")
    skip = rules.get("skip_keywords", ())
    for token in (code, name):
        if token in SUBTOTALS or token in skip:
            require(not present(code) or code == token, "带科目编码的汇总行须人工核对。")
            require(token in skip or subtotals == "exclude", "发现汇总行，请确认汇总范围。")
            previous.clear()
            return "确认排除的汇总行 " + token
    if "currency_filter" in rules:
        opt = rules["currency_filter"]
        currency = text_value(at(opt["col"]))
        if currency not in opt["keep"]:
            previous.clear()
            return "币种不在确认保留范围"
        item["currency"] = "CNY"
    if split:
        raw = text_value(code)
        pattern = {"bracket": r"\[([^]]+)\](.+)", "space": r"(\S+)\s+(.+)", "slash": r"([^/]+)/(.+)"}[split["mode"]]
        match = re.fullmatch(pattern, raw)
        require(match, "无法按指定模式拆分科目。")
        item["account_code"], item["account_name"] = account_code(match[1]), text_value(match[2])
    if "infer_level" in rules or "infer_direction" in rules:
        code = normalized_code(item["account_code"])
        root = None
        if "infer_level" in rules:
            item["level"], root = level_and_root(code, rules["infer_level"])
        if "infer_direction" in rules:
            confirmed = rules["infer_direction"]["by_root"]
            if root is None and account_level(item["level"]) == 1:
                root = code
            if root is None:
                matches = [key for key in confirmed if code.startswith(key)]
                require(len(matches) == 1, "未找到唯一确认的一级科目。")
                root = matches[0]
            require(root in confirmed, "缺少确认的一级科目方向。")
            item["direction"] = confirmed[root]
    if "aux_columns" in rules:
        opt = rules["aux_columns"]
        names = [optional_text(at(i)) for i in opt["cols"]]
        if opt["mode"] == "first_non_empty":
            require(sum(bool(v) for v in names) <= 1, "多个辅助列同时非空。")
            item["aux_name"] = next((v for v in names if v), "")
        else:
            require(not any(opt["sep"] in v for v in names) and all(names) == any(names),
                    "辅助名称缺项或与拼接分隔符冲突。")
            item["aux_name"] = opt["sep"].join(names) if any(names) else ""
    if "join_voucher" in rules:
        opt = rules["join_voucher"]
        word, number = at(opt["word_col"]), at(opt["num_col"])
        require(present(word) == present(number), "凭证字、号必须同时提供。")
        item["voucher_no"] = (text_value(word) + opt["sep"] + text_value(str(number) if type(number) is int else number)
                              if present(word) else "")
    fill = rules.get("fill_down", ())
    if fill:
        require(any(present(item.get(k)) for k in ("account_code", "debit", "credit")), "无可继承的凭证行。")
        if not present(item.get("voucher_no")) and present(item.get("date")):
            require(item["date"] == previous.get("date"), "日期变化时不得沿用凭证号。")
        for field in fill:
            if not present(item.get(field)):
                require(present(previous.get(field)), "首行或分隔后缺少可继承的日期或凭证号。")
                item[field] = previous[field]
        previous.update(date=item["date"], voucher_no=item["voucher_no"])
    return None

"""Bounded, passive table reader and versioned column maps. No code in profiles."""
from dataclasses import dataclass
from datetime import datetime
import json
import re

from openpyxl import load_workbook

from adapters.base_adapter import source_rows
from core.masker import HEADER_HINTS
from core.schema import (AuditError, StandardData, StandardTB, StandardGL, StandardPriorTB, TB_AMOUNT_FIELDS,
                         PRIOR_AMOUNT_FIELDS, account_code, account_level, amount_value, direction_value,
                         date_value, text_value, optional_text, validate, ZERO)
from core.v2.boundary import digest, inspect_xlsx, require

ALIASES = HEADER_HINTS | {
    "科目编号": "account_code", "科目": "account_name", "层级": "level", "方向": "direction",
    "期初余额": "opening", "期末余额": "closing", "期初方向": "open_side", "期末方向": "close_side",
    "期初余额方向": "open_side", "期末余额方向": "close_side", "借方": "debit", "贷方": "credit",
    "日期": "date", "凭证字号": "voucher_no", "摘要内容": "summary", "辅助项目": "aux_name",
    "币种": "currency", "金额单位": "unit", "期间": "period", "会计年度": "period",
    "本期借方发生额": "period_debit", "本期贷方发生额": "period_credit",
    "借方发生额": "period_debit", "贷方发生额": "period_credit",
    "上年期末审定借方": "prior_audited_debit", "上年期末审定贷方": "prior_audited_credit",
}
for prefix, key in (("期初余额", "open"), ("本期发生额", "period"), ("期末余额", "close")):
    for side, field in (("借方", "debit"), ("贷方", "credit")):
        ALIASES[prefix + side] = ALIASES[prefix + side + "金额"] = key + "_" + field

COMMON = {"account_code", "aux_name", "currency", "unit", "period"}
REQUIRED = {"tb": ("account_code", "account_name", "level", "direction", "period_debit", "period_credit"),
            "gl": ("account_code", "date", "voucher_no", "debit", "credit"),
            "prior": ("account_code", "account_name", *PRIOR_AMOUNT_FIELDS)}
LAYOUTS = {"split": ("open_debit", "open_credit", "close_debit", "close_credit"),
           "signed": ("opening", "closing"), "directed": ("opening", "closing", "open_side", "close_side")}
AMOUNTS = {"tb": TB_AMOUNT_FIELDS, "gl": ("debit", "credit"), "prior": PRIOR_AMOUNT_FIELDS}
UNITS = {"元": 1, "千元": 1000, "万元": 10000}
DATES = {"YYYY-MM-DD": "%Y-%m-%d", "YYYY/MM/DD": "%Y/%m/%d", "YYYYMMDD": "%Y%m%d"}


NAMES = {key: label for label, key in reversed(list(ALIASES.items())) if not label.isascii()}
NAMES.update(opening="期初余额", closing="期末余额", open_side="期初方向", close_side="期末方向")


def clean(value):
    return re.sub(r"\s+", "", str(value or ""))


def headers(rows, end, depth):
    grid = rows[end-depth:end]
    return tuple("".join(clean(row[i]) if i < len(row) else "" for row in grid)
                 for i in range(max(map(len, grid))))


def candidates(labels, kind):
    result = {}
    for i, label in enumerate(labels):
        key = ALIASES.get(label)
        if kind == "gl":
            key = {"period_debit": "debit", "period_credit": "credit"}.get(key, key)
        if key:
            result.setdefault(key, []).append(i)
    return result


def tables(path):
    require(path.stat().st_size <= 40_000_000, "文件过大，请拆分后复核。")
    if path.suffix.lower() == ".csv":
        with source_rows(path) as rows:
            data = []
            for row in rows:
                require(len(row) <= 256 and len(data) < 200000, "超出表格规模限制。")
                data.append(tuple(c.value for c in row))
            return [data]
    require(path.suffix.lower() == ".xlsx", "请使用纯值 XLSX 或 UTF-8 CSV。")
    inspect_xlsx(path)
    book = load_workbook(path, keep_links=False)
    try:
        result = []
        for sheet in book:
            require(sheet.max_column <= 256 and sheet.max_row * sheet.max_column <= 2_000_000, "超出表格规模限制。")
            require(all(c.data_type not in {"f", "e"} for row in sheet for c in row), "账表含公式或错误，请导出纯值。")
            rows = [list(row) for row in sheet.values]
            for area in sheet.merged_cells.ranges:
                require(area.max_row <= 30 and area.max_row == area.min_row, "跨行合并须人工整理。")
                row = rows[area.min_row - 1]
                for i in range(area.min_col, area.max_col):
                    row[i] = row[area.min_col - 1]
            result.append(rows)
        return result
    finally:
        book.close()


def detect(sheets, kind):
    options = []
    for index, data in enumerate(sheets):
        for end in range(1, min(len(data), 30) + 1):
            for depth in range(1, min(2, end) + 1):
                labels = headers(data, end, depth)
                keys = set(candidates(labels, kind))
                score = len(keys.intersection(REQUIRED[kind]))
                if kind == "tb":
                    score += len(keys.intersection(set().union(*LAYOUTS.values())))
                if score >= 2:
                    options.append((score, index, end, depth, labels))
    require(options, "无法定位表头，请在本地指定工作表和表头。")
    best = [o for o in options if o[0] == max(x[0] for x in options)]
    require(len(best) == 1, "多个表头候选，请手工选择。")
    return best[0][1:]


def fingerprint(labels, kind):
    # Do not hash custom labels, titles, counts or data values into a shareable profile.
    roles = [ALIASES.get(label, "?") for label in labels]
    return digest(json.dumps([kind, roles]).encode())


def propose(path, kind, layout="split", ask=None):
    sheets = tables(path)
    try:
        sheet, end, depth, labels = detect(sheets, kind)
    except AuditError:
        if not ask:
            raise
        sheet = int(ask("工作表序号（从 1 起）")) - 1
        end = int(ask("表头最后一行行号"))
        depth = int(ask("表头层数（1 或 2）"))
        require(0 <= sheet < len(sheets) and 1 <= depth <= 2 and depth <= end <= len(sheets[sheet]))
        labels = headers(sheets[sheet], end, depth)
    possible = candidates(labels, kind)
    needed = REQUIRED[kind] + (LAYOUTS[layout] if kind == "tb" else ())
    mapping = {}
    for field in (*needed, "aux_name", "currency", "unit", "period", *(("summary",) if kind == "gl" else ())):
        choices = possible.get(field, [])
        if len(choices) == 1:
            mapping[field] = choices[0]
        elif ask and (choices or field in needed or field == "aux_name"):
            col = ask(f"{kind} {NAMES.get(field, field)} 对应列号（从 1 起，选填项可留空）")
            if col:
                mapping[field] = int(col) - 1
        else:
            require(not choices and field not in needed, f"{kind} 字段 {field} 缺失或有多个候选。")
    return dict(format=path.suffix.lower(), sheet=sheet, header=end, depth=depth, start=end+1,
                columns=mapping, roles=fingerprint(labels, kind), headers=list(labels))


def check_profile(config, kinds):
    require(type(config) is dict and set(config) == {"version", "year", "unit", "currency", "layout",
            "date", "blank_zero", "subtotals", "complete", "confirmed", "tables"}, "适配配置字段错误。")
    require(type(config["version"]) is int and config["version"] == 1 and config["confirmed"] is True
            and type(config["year"]) is int and 1901 <= config["year"] <= 9999
            and config["unit"] in UNITS and config["currency"] == "CNY" and config["layout"] in LAYOUTS
            and config["date"] in DATES and config["subtotals"] in ("reject", "exclude")
            and all(type(config[k]) is bool for k in ("blank_zero", "complete"))
            and set(kinds) in ({"gl", "tb"}, {"gl", "tb", "prior"})
            and set(config["tables"]) == set(kinds), "期间、币种、口径或配置版本未确认。")
    for kind, spec in config["tables"].items():
        require(set(spec) == {"format", "sheet", "header", "depth", "start", "columns", "roles", "headers"})
        require(all(type(spec[k]) is int for k in ("sheet", "header", "depth", "start"))
                and spec["sheet"] >= 0 and 1 <= spec["depth"] <= 2 and spec["depth"] <= spec["header"] <= 30
                and spec["start"] == spec["header"] + 1 and spec["format"] in (".csv", ".xlsx"))
        fields = set(REQUIRED[kind])
        if kind == "tb":
            fields.update(LAYOUTS[config["layout"]])
        allowed = fields | COMMON | ({"summary"} if kind == "gl" else set())
        cols = spec["columns"]
        require(fields <= cols.keys() <= allowed and all(type(i) is int and 0 <= i < len(spec["headers"])
                for i in cols.values()) and len(set(cols.values())) == len(cols), "字段缺失、越界或重复映射。")
        known = candidates(spec["headers"], kind)
        for key, indices in known.items():
            if key in allowed:
                require(cols.get(key) in indices, "字段与已知列冲突。")
            elif key in set().union(*LAYOUTS.values()) and kind == "tb":
                raise AuditError("余额口径冲突，请保留一种余额结构。")


def records(path, kind, cfg):
    spec = cfg["tables"][kind]
    require(path.suffix.lower() == spec["format"])
    data = tables(path)[spec["sheet"]]
    labels = headers(data, spec["header"], spec["depth"])
    require(list(labels) == spec["headers"] and fingerprint(labels, kind) == spec["roles"],
            "表头或顺序发生变化，请重新确认映射。")
    for line, row in enumerate(data[spec["start"]-1:], spec["start"]):
        if not any(v is not None and str(v).strip() for v in row):
            continue
        require(not any(v is not None and str(v).strip() for v in row[len(labels):]), "存在表头之外的记录。")
        item = {key: row[i] if i < len(row) else None for key, i in spec["columns"].items()}
        if any(item.get(k) in ("合计", "总计", "小计") for k in ("account_code", "account_name")):
            require(item.get("account_code") in (None, "", "合计", "总计", "小计"), "带科目编码的汇总行须人工核对。")
            require(cfg["subtotals"] == "exclude", "发现汇总行，请确认汇总范围。")
            yield line, None
            continue
        year = cfg["year"] - (kind == "prior")
        require(str(item.get("period", year)) == str(year) and item.get("unit", cfg["unit"]) == cfg["unit"]
                and item.get("currency", "CNY") in ("CNY", "人民币"), f"{kind} 第 {line} 行期间、币种或单位不符。")
        yield line, item


def amounts(item, kind, cfg):
    def money(field):
        value = item[field]
        if isinstance(value, str):
            value = value.replace("，", ",")
        return amount_value(amount_value(value, optional=cfg["blank_zero"]) * UNITS[cfg["unit"]])

    if kind != "tb" or cfg["layout"] == "split":
        return {k: money(k) for k in AMOUNTS[kind]}
    out = {k: money(k) for k in ("period_debit", "period_credit")}
    for prefix, key in (("open", "opening"), ("close", "closing")):
        n = money(key)
        if cfg["layout"] == "directed":
            side = direction_value(item[prefix + "_side"])
            require(n >= ZERO and (side != "平" or n == ZERO), "方向与余额矛盾。")
            if side == "贷":
                n = -n
        out[prefix+"_debit"], out[prefix+"_credit"] = max(n, ZERO), max(-n, ZERO)
    return out


def convert(item, kind, cfg):
    code = account_code(str(item["account_code"]) if type(item["account_code"]) is int else item["account_code"])
    aux = optional_text(item.get("aux_name"))
    values = amounts(item, kind, cfg)
    if kind == "gl":
        day = item["date"]
        if isinstance(day, str):
            day = datetime.strptime(day.strip(), DATES[cfg["date"]])
        day = date_value(day)
        require(day.year == cfg["year"], "序时账日期跨年。")
        voucher = item["voucher_no"]
        return StandardGL(day, text_value(str(voucher) if type(voucher) is int else voucher),
                          optional_text(item.get("summary")), code, aux_name=aux, **values)
    name = text_value(item["account_name"])
    if kind == "prior":
        return StandardPriorTB(code, name, aux_name=aux or None, **values)
    return StandardTB(code, name, account_level(item["level"]), direction_value(item["direction"]),
                      aux_name=aux or None, **values)


@dataclass(frozen=True)
class Import:
    data: StandardData
    controls: dict
    lines: dict
    excluded: dict


def adapt(paths, config):
    check_profile(config, paths)
    controls, lines, excluded, normalized = {}, {}, {}, {}
    for kind, path in paths.items():
        require(path.stat().st_size <= 40_000_000)
        initial = digest(path.read_bytes())
        # Two independent reads. Never derive the source totals from StandardData.
        totals = dict.fromkeys(AMOUNTS[kind], ZERO)
        source_lines, excluded[kind] = [], []
        for line, item in records(path, kind, config):
            if item is None:
                excluded[kind].append(line)
                continue
            source_lines.append(line)
            try:
                for field, value in amounts(item, kind, config).items():
                    totals[field] += value
            except ValueError:
                raise AuditError(f"{kind} 第 {line} 行金额无效。") from None
        controls[kind] = len(source_lines), totals
        rows, lines[kind], seen = [], [], set()
        for line, item in records(path, kind, config):
            if item is None:
                continue
            try:
                row = convert(item, kind, config)
            except ValueError:
                raise AuditError(f"{kind} 第 {line} 行字段无效。") from None
            key = row if kind == "gl" else (row.account_code, row.aux_name)
            require(key not in seen, f"{kind} 第 {line} 行疑似重复，请复核。")
            seen.add(key)
            rows.append(row)
            lines[kind].append(line)
        require(digest(path.read_bytes()) == initial, "两次读取之间账表已更改。")
        require(rows and lines[kind] == source_lines, "未找到数据或两次读取行号不一致。")
        normalized[kind] = tuple(rows)
    data = StandardData(normalized["tb"], normalized["gl"], normalized.get("prior"))
    validate(data)
    return Import(data, controls, lines, excluded)

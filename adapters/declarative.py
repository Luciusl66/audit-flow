"""Bounded, passive table reader and versioned column maps. No code in profiles."""
from dataclasses import dataclass
from datetime import datetime
import json
from pathlib import Path
import re

from openpyxl import load_workbook

from adapters.base_adapter import SourceTable, source_rows
from adapters.cleaning import ENCODINGS, clean_row, derived, normalized_code
from core.masker import HEADER_HINTS
from core.schema import (AuditError, StandardData, StandardTB, StandardGL, StandardPriorTB, TB_AMOUNT_FIELDS,
                         PRIOR_AMOUNT_FIELDS, account_level, amount_value, direction_value,
                         date_value, text_value, optional_text, validate, ZERO)
from core.v2.boundary import digest, inspect_xlsx, require

ALIASES = HEADER_HINTS | {
    "科目编号": "account_code", "科目": "account_name", "层级": "level", "方向": "direction",
    "期初余额": "opening", "期末余额": "closing", "期初方向": "open_side", "期末方向": "close_side",
    "期初余额方向": "open_side", "期末余额方向": "close_side", "借方": "debit", "贷方": "credit",
    "日期": "date", "凭证字号": "voucher_no", "摘要内容": "summary", "辅助项目": "aux_name",
    "损益结转标记": "is_profit_close",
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


@dataclass(frozen=True)
class SheetData:
    rows: list
    merges: tuple = ()


def headers(rows, end, depth, merges=()):
    require(1 <= depth <= end <= len(rows), "表头位置无效。")
    grid = [list(row) for row in rows[end-depth:end]]
    for left, first, right, last in merges:
        if end-depth < first <= end:
            require(first == last, "跨行合并须人工整理。")
            row = grid[first - (end-depth) - 1]
            row[left-1:right] = [row[left-1]] * (right-left+1)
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


def tables(path, encoding="utf-8-sig"):
    require(path.stat().st_size <= 40_000_000, "文件过大，请拆分后复核。")
    if path.suffix.lower() == ".csv":
        require(encoding in ENCODINGS, "不支持该 CSV 编码。")
        with source_rows(path, SourceTable(encoding=encoding)) as rows:
            data = []
            for row in rows:
                require(len(row) <= 256 and len(data) < 200000, "超出表格规模限制。")
                data.append(tuple(c.value for c in row))
            return [SheetData(data)]
    if path.suffix.lower() == ".xls":
        from adapters.passive_xls import read_values
        return [SheetData(rows) for rows in read_values(path)]
    require(path.suffix.lower() == ".xlsx", "请使用纯值 XLSX、受控 XLS 或 CSV。")
    inspect_xlsx(path)
    book = load_workbook(path, keep_links=False)
    try:
        result = []
        for sheet in book:
            require(sheet.max_column <= 256 and sheet.max_row * sheet.max_column <= 2_000_000, "超出表格规模限制。")
            require(all(c.data_type not in {"f", "e"} for row in sheet for c in row), "账表含公式或错误，请导出纯值。")
            merges = tuple(area.bounds for area in sheet.merged_cells.ranges)
            require(all(first == last <= 30 for _, first, _, last in merges),
                    "数据区或跨行合并须人工整理。")
            result.append(SheetData(list(sheet.values), merges))
        return result
    finally:
        book.close()


def detect(sheets, kind):
    options = []
    for index, data in enumerate(sheets):
        for end in range(1, min(len(data.rows), 30) + 1):
            for depth in range(1, min(2, end) + 1):
                labels = headers(data.rows, end, depth, data.merges)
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


def propose(path, kind, layout="split", ask=None, *, clean=None, encoding=None, presets=False):
    original = kind
    kind = "tb" if kind == "aux_tb" else kind
    sheets = tables(path, encoding or "utf-8-sig")
    try:
        sheet, end, depth, labels = detect(sheets, kind)
    except AuditError:
        if not ask:
            raise
        sheet = int(ask("工作表序号（从 1 起）")) - 1
        end = int(ask("表头最后一行行号"))
        depth = int(ask("表头层数（1 或 2）"))
        require(0 <= sheet < len(sheets) and 1 <= depth <= 2 and depth <= end <= 30)
        labels = headers(sheets[sheet].rows, end, depth, sheets[sheet].merges)
    if presets and clean is None:
        for file in sorted(Path(__file__).with_name("presets").glob("*.json")):
            preset = json.loads(file.read_text(encoding="utf8"))
            if preset["kind"] == original and preset["headers"] == list(labels):
                if ask and ask(f"匹配公开预设 {file.stem}，采用候选清洗规则 {preset['clean']}（是/否）") == "是":
                    clean = preset["clean"]
                break
    possible = candidates(labels, kind)
    generated = derived(kind, clean or {}, len(labels))
    needed = REQUIRED[kind] + (LAYOUTS[layout] if kind == "tb" else ())
    mapping = {}
    optional_gl = ("summary", "is_profit_close") if kind == "gl" else ()
    for field in (*needed, "aux_name", "currency", "unit", "period", *optional_gl):
        if field in generated:
            continue
        choices = possible.get(field, [])
        if len(choices) == 1:
            mapping[field] = choices[0]
        elif ask and (choices or field in needed or field == "aux_name"):
            col = ask(f"{kind} {NAMES.get(field, field)} 对应列号（从 1 起，选填项可留空）")
            if col:
                mapping[field] = int(col) - 1
        else:
            require(not choices and field not in needed, f"{kind} 字段 {field} 缺失或有多个候选。")
    spec = dict(format=path.suffix.lower(), sheet=sheet, header=end, depth=depth, start=end+1,
                columns=mapping, roles=fingerprint(labels, kind), headers=list(labels))
    if clean is not None:
        spec["clean"] = clean
    if encoding is not None:
        spec["encoding"] = encoding
    return spec


def table_specs(tables):
    for key, value in tables.items():
        if key == "aux_tb":
            items = value if type(value) is list else [value]
            require(1 <= len(items) <= 20, "请分批核对辅助余额表。")
            for i, item in enumerate(items, 1):
                yield ("aux_tb" if i == 1 else f"aux_tb_{i}"), "tb", item
        else:
            yield key, key, value


def check_profile(config, kinds):
    require(type(config) is dict and set(config) == {"version", "year", "unit", "currency", "layout",
            "date", "blank_zero", "subtotals", "complete", "confirmed", "tables"}, "适配配置字段错误。")
    v2 = config["version"] == 2
    require(type(config["version"]) is int and config["version"] in (1, 2) and config["confirmed"] is True
            and type(config["year"]) is int and 1901 <= config["year"] <= 9999
            and config["unit"] in UNITS and config["currency"] == "CNY" and config["layout"] in LAYOUTS
            and config["date"] in DATES and config["subtotals"] in ("reject", "exclude")
            and all(type(config[k]) is bool for k in ("blank_zero", "complete"))
            and {"gl", "tb"} <= set(kinds) <= ({"gl", "tb", "prior", "aux_tb"} if v2 else {"gl", "tb", "prior"})
            and type(config["tables"]) is dict
            and set(config["tables"]) == set(kinds), "期间、币种、口径或配置版本未确认。")
    for source, kind, spec in table_specs(config["tables"]):
        required = {"format", "sheet", "header", "depth", "start", "columns", "roles", "headers"}
        require(type(spec) is dict and required <= spec.keys() <= (required | {"clean", "encoding"} if v2 else required)
                and type(spec["headers"]) is list and 0 < len(spec["headers"]) <= 256
                and all(type(v) is str for v in spec["headers"]) and type(spec["columns"]) is dict)
        if "encoding" in spec:
            require(spec["format"] == ".csv" and spec["encoding"] in ENCODINGS)
        require(all(type(spec[k]) is int for k in ("sheet", "header", "depth", "start"))
                and spec["sheet"] >= 0 and 1 <= spec["depth"] <= 2 and spec["depth"] <= spec["header"] <= 30
                and spec["start"] == spec["header"] + 1
                and (spec["format"] in (".csv", ".xlsx") or v2 and spec["format"] == ".xls"))
        fields = set(REQUIRED[kind])
        if kind == "tb":
            fields.update(LAYOUTS[config["layout"]])
        if source != kind:
            fields.add("aux_name")
        allowed = fields | COMMON | ({"summary", "is_profit_close"} if kind == "gl" else set())
        cols = spec["columns"]
        generated = derived(kind, spec.get("clean", {}), len(spec["headers"]))
        consumed = {i for indices in generated.values() for i in indices}
        require(all(type(i) is int and 0 <= i < len(spec["headers"]) for i in cols.values())
                and cols.keys().isdisjoint(generated) and consumed.isdisjoint(cols.values())
                and fields - generated.keys() <= cols.keys() <= allowed
                and len(set(cols.values())) == len(cols), "字段缺失、越界或重复映射。")
        known = candidates(spec["headers"], kind)
        for key, indices in known.items():
            if key in generated:
                require(set(indices) <= set(generated[key]), "清洗与已有字段冲突。")
            elif key in allowed:
                require(cols.get(key) in indices, "字段与已知列冲突。")
            elif key in set().union(*LAYOUTS.values()) and kind == "tb":
                raise AuditError("余额口径冲突，请保留一种余额结构。")


def records(path, kind, cfg, spec=None, excluded=None):
    spec = spec or cfg["tables"][kind]
    require(path.suffix.lower() == spec["format"])
    sheets = tables(path, spec.get("encoding", "utf-8-sig"))
    require(spec["sheet"] < len(sheets), "工作表序号无效。")
    data = sheets[spec["sheet"]]
    require(all(last < spec["start"] for _, _, _, last in data.merges),
            "数据区包含合并单元格，请取消合并后重新导出。")
    labels = headers(data.rows, spec["header"], spec["depth"], data.merges)
    require(list(labels) == spec["headers"] and fingerprint(labels, kind) == spec["roles"],
            "表头或顺序发生变化，请重新确认映射。")
    previous = {}
    for line, row in enumerate(data.rows[spec["start"]-1:], spec["start"]):
        if not any(v is not None and str(v).strip() for v in row):
            previous.clear()
            continue
        require(not any(v is not None and str(v).strip() for v in row[len(labels):]), "存在表头之外的记录。")
        item = {key: row[i] if i < len(row) else None for key, i in spec["columns"].items()}
        try:
            reason = clean_row(row, item, spec.get("clean", {}), previous, cfg["subtotals"])
        except ValueError:
            raise AuditError(f"{kind} 第 {line} 行清洗字段无效。") from None
        if reason:
            if excluded is not None:
                excluded[line] = reason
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
    code = normalized_code(item["account_code"])
    aux = optional_text(item.get("aux_name"))
    values = amounts(item, kind, cfg)
    if kind == "gl":
        day = item["date"]
        if isinstance(day, str):
            day = datetime.strptime(day.strip(), DATES[cfg["date"]])
        day = date_value(day)
        require(day.year == cfg["year"], "序时账日期跨年。")
        voucher = item["voucher_no"]
        flag = item.get("is_profit_close", "否")
        if flag not in ("是", "否"):
            raise ValueError
        return StandardGL(day, text_value(str(voucher) if type(voucher) is int else voucher),
                          optional_text(item.get("summary")), code, aux_name=aux,
                          is_profit_close=flag == "是", **values)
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
    aux_mapped: bool
    source_rows: dict
    digests: dict


def adapt(paths, config):
    check_profile(config, paths)
    controls, lines, excluded, normalized, digests = {}, {}, {}, {}, {}
    files = {k: p for k, _, p in table_specs(paths)}
    specs = list(table_specs(config["tables"]))
    require(set(files) == {k for k, _, _ in specs} and len(set(files.values())) == len(files),
            "请核对独立账表文件数量及顺序。")
    for source, kind, spec in specs:
        path = files[source]
        require(path.stat().st_size <= 40_000_000)
        initial = digests[source] = digest(path.read_bytes())
        # Two independent reads. Never derive the source totals from StandardData.
        totals = dict.fromkeys(AMOUNTS[kind], ZERO)
        source_lines, excluded[source] = [], {}
        for line, item in records(path, kind, config, spec, excluded[source]):
            if item is None:
                continue
            source_lines.append(line)
            try:
                for field, value in amounts(item, kind, config).items():
                    totals[field] += value
            except ValueError:
                raise AuditError(f"{source} 第 {line} 行金额无效。") from None
        controls[source] = len(source_lines), totals
        rows, lines[source], seen, skipped = [], [], set(), {}
        for line, item in records(path, kind, config, spec, skipped):
            if item is None:
                continue
            try:
                row = convert(item, kind, config)
            except ValueError:
                raise AuditError(f"{source} 第 {line} 行字段无效。") from None
            key = row if kind == "gl" else (row.account_code, row.aux_name)
            require(key not in seen, f"{source} 第 {line} 行疑似重复，请复核。")
            seen.add(key)
            rows.append(row)
            lines[source].append(line)
        require(digest(path.read_bytes()) == initial, "两次读取之间账表已更改。")
        require(rows and lines[source] == source_lines and skipped == excluded[source],
                "未找到数据或两次读取行号不一致。")
        normalized[source] = tuple(rows)
    tb = normalized["tb"]
    direct = {r.account_code: r for r in tb if r.aux_name is None}
    detailed = {r.account_code for r in tb if r.aux_name is not None}
    extra, seen = [], set()
    for source, rows in normalized.items():
        if not source.startswith("aux_tb"):
            continue
        for row in rows:
            code = row.account_code
            require(code not in detailed and (code, row.aux_name) not in seen, "重复提供辅助明细粒度。")
            require(row.aux_name and code in direct and row.level == direct[code].level
                    and row.direction == direct[code].direction and row.account_name == direct[code].account_name,
                    "辅助余额缺少项目或与总账科目、层级、方向不匹配。")
            seen.add((code, row.aux_name))
            extra.append(row)
    stages = {}
    for row in normalized["gl"]:
        key = row.date, row.voucher_no
        require(stages.setdefault(key, row.is_profit_close) == row.is_profit_close,
                "同一凭证损益结转标记不一致。")
    data = StandardData(tb + tuple(extra), normalized["gl"], normalized.get("prior"))
    validate(data)
    gl = config["tables"]["gl"]
    mapped = "aux_name" in gl["columns"] or "aux_columns" in gl.get("clean", {})
    return Import(data, controls, lines, excluded, mapped, normalized, digests)

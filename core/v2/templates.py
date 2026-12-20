"""Classify blank workbooks, bind only approved slots, re-open all generated copies."""
from copy import copy
from decimal import Decimal
from io import BytesIO
import json
import re
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

from adapters.declarative import clean, headers
from core.excel_writer import finish_openpyxl, literal
from core.recalc import formulas
from core.v2.boundary import digest, entries, inspect_xlsx, local, require
from core.v2.formula import evaluate, verify_total
from core.v2.report_items import is_reference, ordered_rows

C = re.compile("检查|函证|监盘|盘点|抽查|测试|控制|合同|分摊|BOM|结论表|程序表|账龄|评估|核查|清单|凭证|抽样", re.I)
B = re.compile("测算|折旧|利息|摊销|资产卡片|单项资产|固定资产明细")
TITLES = {"summary": ("导引表", "审定表", "引导表", "余额汇总表"),
          "detail": ("余额明细表", "发生额明细表", "科目明细表", "明细表", "明细清单表")}
LABELS = {
    "code": ("科目编码", "科目代码", "科目编号", "会计科目编码"),
    "name": ("科目名称", "会计科目", "项目名称", "明细项目", "项目", "科目"),
    "aux": ("往来单位", "辅助核算", "辅助项目", "客商"),
    "opening": ("期初余额", "期初未审数", "年初余额", "期初未审余额"),
    "debit": ("本期借方", "本期借方发生额", "借方发生额", "本期发生额借方"),
    "credit": ("本期贷方", "本期贷方发生额", "贷方发生额", "本期发生额贷方"),
    "closing": ("期末未审数", "期末未审余额", "期末余额", "期末账面余额", "未审数"),
    "prior": ("上年审定数", "上年审定余额", "上年期末审定数"),
    "source": ("来源行", "数据来源"),
}
LOOKUP = {label: key for key, labels in LABELS.items() for label in labels}
MONEY = {"opening", "debit", "credit", "closing", "prior"}
FORBIDDEN_HEADER = re.compile("审定|调整后|审计调整|重分类|调整金额|审计结论|坏账|减值|比例|变动率|外币|原币|汇率")
UNADJUSTED = {"未审", "未审数", "未审余额", "调整前", "调整前余额", "账面", "账面数", "账面余额"}
GROUP_FIELDS = {"期初余额": {"opening"}, "期末余额": {"closing"}, "本期发生额": {"debit", "credit"}}


def header_field(parent, child):
    """Keep a parent group attached even when the child looks like a complete label."""
    if not parent:
        return LOOKUP.get(child)
    joined = parent + child
    field = LOOKUP.get(joined) or LOOKUP.get(child)
    if field not in MONEY or not child:
        return field
    if (field == "prior" or FORBIDDEN_HEADER.search(joined)
            or parent not in UNADJUSTED and field not in GROUP_FIELDS.get(parent, ())):
        return None
    return field


def sources(root, paths):
    """Never extract untrusted paths. Only yield an opaque workbook and candidate name."""
    count = size = 0
    for name in paths:
        path = local(root, name)
        stack = [path]
        while stack:
            path = stack.pop()
            if is_reference(path.relative_to(root)):
                continue
            if path.is_dir():
                stack.extend(local(root, p.relative_to(root).as_posix()) for p in sorted(path.iterdir(), reverse=True))
                continue
            require(path.stat().st_size <= 50_000_000, "模板过大。")
            if path.suffix.lower() == ".zip":
                with ZipFile(path) as archive:
                    for part in entries(archive):
                        if is_reference(part.filename):
                            continue
                        require(part.filename.lower().endswith((".xlsx", ".xls")), "压缩包仅允许 Excel 模板。")
                        count += 1
                        size += part.file_size
                        require(count <= 100 and size <= 100_000_000, "请分批导入。")
                        yield part.filename, archive.read(part)
            else:
                require(path.suffix.lower() in (".xlsx", ".xls"), "文件夹仅允许 Excel 模板。")
                count += 1
                size += path.stat().st_size
                require(count <= 100 and size <= 100_000_000, "请分批导入。")
                yield path.relative_to(root).as_posix(), path.read_bytes()


def classify(sheet, filename):
    rows = [list(row) for row in sheet.iter_rows(max_row=min(sheet.max_row, 30), values_only=True)]
    titles = set()
    groups = {}
    for area in sheet.merged_cells.ranges:
        if area.min_row > len(rows):
            continue
        text = clean(rows[area.min_row-1][area.min_col-1])
        if (area.min_col == 1 and area.max_col == sheet.max_column and area.min_row == area.max_row
                and any(t in text for names in TITLES.values() for t in names)):
            titles.add(area.min_row)
        elif area.min_col != area.max_col or area.min_row != area.max_row:
            for col in range(area.min_col, area.max_col+1):
                groups.setdefault(col, []).append((area.min_row, text))
        for i in range(area.min_row, min(area.max_row, len(rows))+1):
            for j in range(area.min_col, area.max_col+1):
                rows[i-1][j-1] = text
    rows = [["公式占位" if isinstance(v, str) and v.startswith('=') else v for v in row] for row in rows]
    title = " ".join([filename, sheet.title, *(clean(v) for row in rows[:6] for v in row if v)])
    if C.search(title) or sheet.sheet_state != "visible":
        return {"class": "C", "reason": "程序类或隐藏页"}
    if B.search(title):
        return {"class": "B", "reason": "专项已冻结"}
    roles = [kind for kind, names in TITLES.items()
             if any(t in sheet.title or any(t in clean(v) for r in rows[:6] for v in r) for t in names)]
    if len(roles) != 1:
        return {"class": "C", "reason": "类型不明"}
    candidates = []
    for end in range(1, len(rows)+1):
        # Never take the first tier as a complete header when a second tier follows.
        if end in titles or end < len(rows) and any(
                clean(v) in LOOKUP or clean(v) in {"借方", "贷方"} for v in rows[end]):
            continue
        children = headers(rows, end, 1)
        parents = headers(rows, end-1, 1) if end > 1 and end-1 not in titles else [""] * len(children)
        for depth in range(1, min(2, end)+1):
            if depth == 2 and not any(v in LOOKUP or v in {"借方", "贷方"} for v in children):
                continue
            fields = []
            for col, (parent, child) in enumerate(zip(parents, children, strict=True), 1):
                field = header_field(parent, child) if child or depth == 2 else None
                if field in MONEY:
                    if any(r < end-1 and text and text not in UNADJUSTED
                           and field not in GROUP_FIELDS.get(text, ()) for r, text in groups.get(col, ())):
                        field = None
                    if depth == 1 and not LOOKUP.get(child):
                        field = None
                fields.append(field)
            cols = {k: i for i, k in enumerate(fields, 1) if k}
            if ("code" in cols or "name" in cols) and ("closing" in cols or {"debit", "credit"} <= cols.keys()):
                require(len(cols) == sum(bool(v) for v in fields), "模板列存在多个候选。")
                candidates.append((end, cols))
    if not candidates:
        return {"class": "C", "reason": "缺少科目标识或可用金额列，审定、调整及含义不明分组不写入"}
    end, cols = max(candidates, key=lambda c: len(c[1]))
    require(all((e, m) == (end, cols) for e, m in candidates if len(m) == len(cols)), "存在多个数据区域。")
    totals = [i for i in range(end+1, sheet.max_row+1)
              if any(clean(c.value) in {"合计", "总计", "小计"} for c in sheet[i])]
    require(len(totals) <= 1, "多个小计区须人工适配。")
    total = totals[0] if totals else None
    if not total and any(c.value is not None for row in sheet.iter_rows(min_row=end+1) for c in row):
        return {"class": "C", "reason": "无明确空白区"}
    return {"class": "A", "kind": roles[0], "start": end+1, "total": total, "columns": cols}


def open_template(blob):
    inspect_xlsx(BytesIO(blob), template=True)
    book = load_workbook(BytesIO(blob), keep_links=False)
    require(not book.defined_names, "命名区域需专门复核。")
    for sheet in book:
        require(not sheet.defined_names and sheet.max_row * sheet.max_column <= 500000
                and not sheet.conditional_formatting and not sheet.data_validations.count,
                "含命名区域、条件格式或验证的复杂模板需人工复核。")
        require(not any(c.data_type == "e" for row in sheet for c in row), "原模板含错误值。")
    return book


def analyze(blob, filename):
    book = open_template(blob)
    try:
        plan = {s.title: classify(s, filename) for s in book}
        key = digest(json.dumps(plan, sort_keys=True).encode())
        return {"version": 1, "sha256": digest(blob), "shape": key, "sheets": plan}
    finally:
        book.close()


def render(blob, plan, schedules, folder):
    book = open_template(blob)
    before = formulas(book)
    writes, checks, totals = {}, {}, []
    try:
        for name, spec in plan["sheets"].items():
            if spec["class"] != "A":
                continue
            sheet = book[name]
            start, total = spec["start"], spec["total"]
            rows = schedules[spec["kind"]]
            cols = spec["columns"]
            preserve = set()
            if total and "name" in cols and "item" in schedules and spec["kind"] == "summary":
                labels = [sheet.cell(i, cols["name"]).value for i in range(start, total)]
                if any(v is not None for v in labels):
                    rows = ordered_rows(labels, schedules)
                    preserve = {cols[k] for k in ("name", "code") if k in cols}
            if "code" not in cols and not preserve:
                require("item" in schedules, "无科目编码列的模板须按项目名称确认映射。")
                if spec["kind"] == "summary":
                    rows = schedules["item"]
            require(rows and (total is None or start+len(rows) <= total), "空白行不足，不移动合计或引用。")
            if total is None and start+len(rows)-1 > sheet.max_row:
                require(not before and not sheet.print_area and not sheet.auto_filter.ref,
                        "含公式或引用的模板不能自动向下追加。")
            if total:
                require(not any(sheet.row_dimensions[i].hidden for i in range(start, total)), "数据区包含隐藏行。")
                written_end = start + len(rows) - 1
                for i in range(start, total):
                    for cell in sheet[i]:
                        if i > written_end:
                            require(cell.value is None, "明细区闲置行包含残余公式或记录，请清理后重新导入。")
                        elif cell.data_type == "f":
                            require(cell.column in cols.values() and cell.column not in preserve,
                                    "明细区存在未绑定的公式，缺少独立核对数。")
                        else:
                            require(cell.value is None or cell.column in preserve, "模板明细区已有记录。")
            for i, row in enumerate(rows, start):
                for field, col in cols.items():
                    if col in preserve:
                        continue
                    cell = sheet.cell(i, col)
                    value = getattr(row, field)
                    require(not isinstance(cell, MergedCell) and cell.coordinate not in sheet.merged_cells,
                            "禁止写入合并区域。")
                    key = (name, cell.coordinate)
                    if cell.data_type == "f":
                        require(field in MONEY and value is not None, "缺少受保护公式的独立核对数。")
                        checks[key] = value
                    elif value is not None:
                        require(cell.value is None, "禁止覆盖模板已有内容。")
                        if not total and i > start and not cell.has_style:
                            cell._style = copy(sheet.cell(start, col)._style)
                        literal(cell, value)
                        writes[key] = value
            if total:
                for field in MONEY.intersection(cols):
                    cell = sheet.cell(total, cols[field])
                    if cell.data_type == "f":
                        values = [getattr(r, field) for r in rows]
                        require(None not in values, "合计缺少数据来源。")
                        checks[name, cell.coordinate] = sum(values, Decimal(0))
                        totals.append((cell, start, written_end, checks[name, cell.coordinate]))
                    else:
                        require(cell.value is None, "原模板合计区已有常数。")
        expected, caches = evaluate(book)
        for cell, start, written_end, control in totals:
            verify_total(cell, start, written_end, control, caches)
        require(writes, "没有可写入的已确认单元格。")
        require(expected == before and all(caches[k].number() == v for k, v in checks.items()),
                "模板原公式或汇总、跨表引用与账表不一致。")
        result = finish_openpyxl(book, folder / "stage.xlsx", expected, caches)
        verify = load_workbook(result)
        try:
            require(verify.sheetnames == book.sheetnames and formulas(verify) == before, "工作表或公式发生变化。")
            for (name, address), wanted in writes.items():
                cell = verify[name][address]
                actual = cell.value
                if isinstance(wanted, Decimal):
                    actual = Decimal(str(actual))
                require(cell.data_type != "f" and actual == wanted, "写入回读不一致。")
            for sheet in book:
                saved = verify[sheet.title]
                require(saved.merged_cells == sheet.merged_cells and saved.sheet_state == sheet.sheet_state,
                        "合并区域或工作表状态发生变化。")
                for row in sheet:
                    for cell in row:
                        if (sheet.title, cell.coordinate) not in writes:
                            require(saved[cell.coordinate].value == cell.value, "非目标单元格发生变化。")
        finally:
            verify.close()
        return result, len(writes), len(caches)
    finally:
        book.close()

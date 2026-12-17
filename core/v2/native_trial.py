"""Windows Excel round-trip for the synthetic blank-template trial only."""
from contextlib import contextmanager
from decimal import Decimal
from pathlib import Path
import re
from tempfile import TemporaryDirectory

from openpyxl.utils import get_column_letter
from python_calamine import CalamineWorkbook

from core.v2.boundary import digest, require
from core.v2.trial_data import example, proposals
from core.v2.trial_scan import biff, xml_scan
from core.v2.report_items import identity

DANGEROUS = re.compile(r"\[|\||(?:WEBSERVICE|HYPERLINK|CALL|EXEC|REGISTER|RTD|DDE|INDIRECT|IMAGE|STOCKHISTORY)\s*\(", re.I)


@contextmanager
def excel_session():
    from win32com.client import DispatchEx
    app = DispatchEx("Excel.Application")
    try:
        app.Visible = False
        app.AutomationSecurity = 3
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.ScreenUpdating = False
        require(not app.Workbooks.Count, "独立 Excel 实例不为空")
        scratch = app.Workbooks.Add()
        app.Calculation = -4135
        app.CalculateBeforeSave = False
        yield app
        scratch.Close(False)
    finally:
        app.Quit()


@contextmanager
def opened(app, path, readonly):
    book = app.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=readonly, Password="",
                              WriteResPassword="", IgnoreReadOnlyRecommended=True, AddToMru=False,
                              Notify=False, CorruptLoad=0)
    try:
        require(not book.HasVBProject and not book.Connections.Count and not book.LinkSources(1)
                and not book.LinkSources(2), "存在连接或外部链接")
        require(book.Worksheets.Count == book.Sheets.Count, "存在其他类型的工作表")
        require(not any(DANGEROUS.search(str(n.RefersTo)) for n in book.Names), "复杂名称引用")
        yield book
    finally:
        book.Close(False)


def matrix(v):
    return v if isinstance(v, tuple) else ((v,),)


def number(value):
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    return Decimal(format(value, ".15g"))


def snapshot(book):
    cells, formulas, layout, values = {}, {}, [], {}
    names = sorted((n.Name, n.RefersTo, n.Visible) for n in book.Names)
    for i, sheet in enumerate(book.Worksheets):
        area = sheet.UsedRange
        row0, col0 = area.Row, area.Column
        require(area.CountLarge < 500000, "原生区域超限")
        layout.append((sheet.Name, sheet.Visible, area.Address, sheet.Shapes.Count, sheet.Hyperlinks.Count,
                       sheet.Comments.Count, area.FormatConditions.Count, sheet.ProtectContents))
        for r, (expr, vals) in enumerate(zip(matrix(area.Formula), matrix(area.Value2), strict=True), row0):
            for c, (f, value) in enumerate(zip(expr, vals, strict=True), col0):
                key = i, r, c
                if isinstance(f, str) and f.startswith("="):
                    require(not DANGEROUS.search(f), "公式含外部或动态调用")
                    formulas[key], values[key] = f, value
                elif value is not None:
                    cells[key] = value
    return (book.FileFormat, names, layout), cells, formulas, values


def errors(state):
    return {k for k, v in state[3].items() if type(v) is int and v < -2000000000}


def positions(sheet, row, col):
    return sheet.Cells(row, col)


def style(cell):
    # Range.Style returns a workbook-specific COM handle, never compare handles
    # across two opens. Compare the actual style identity and cell overrides.
    current = cell.Style
    return (current if isinstance(current, str) else current.Name, cell.NumberFormat,
            cell.Font.Name, cell.Font.Size, cell.Font.Bold, cell.Interior.Color,
            cell.HorizontalAlignment, cell.RowHeight, cell.ColumnWidth, cell.Locked)


def check_writes(before, after, writes):
    require(before[0] == after[0], "工作表布局或命名区域变化")
    require(before[2] == after[2], "公式位置或内容变化")
    require({k: v for k, v in after[1].items() if k not in writes} == before[1],
            "非授权区域常量变化")
    for k, v in writes.items():
        got = after[1].get(k)
        require((number(got) if isinstance(v, Decimal) else got) == v, "合成输入回读不符")
    require(not errors(after) - errors(before), "出现新增 Excel 错误")


def audit_totals(state, page, data):
    """Validate direct inputs independently of the formula path and its sign convention."""
    checks, differences = 0, []
    i = page["index"]
    for field in page["inputs"]:
        col = page["columns"][field]
        key = i, page["total"], col
        if key not in state[2]:
            continue
        merged = data["summary"]
        expected = merged.debit - merged.credit if field == "current" else getattr(merged, field)
        actual = number(state[3].get(key))
        if actual != expected:
            differences.append(field)
        else:
            checks += 1
    return checks, differences


def merges(path):
    with CalamineWorkbook.from_path(path) as book:
        return [sorted(book.get_sheet_by_index(i).merged_cell_ranges or [])
                for i in range(len(book.sheet_names))]


def probe_sign(app, sheet, page):
    """Probe a copy only. No real ledger direction is inferred by this trial."""
    cols = page["columns"]
    if not {"opening", "debit", "credit"} <= set(page["inputs"]) or "closing" not in cols:
        return None
    if "closing" in page["inputs"]:
        return "借方样本"
    r = page["start"]
    closing = sheet.Cells(r, cols["closing"])
    require(closing.HasFormula, "期末缺少滚转公式")
    cells = [sheet.Cells(r, cols[k]) for k in ("opening", "debit", "credit")]
    try:
        for cell, value in zip(cells, (10, 3, 1), strict=True):
            cell.Value2 = value
        app.CalculateFullRebuild()
        sign = {12: "借增贷减", 8: "贷增借减"}.get(closing.Value2)
        require(sign, "期末滚转口径未确认")
        return sign
    finally:
        for cell in cells:
            cell.ClearContents()


def expand_copy(app, book, page, before):
    """Stress a repeating formula row in an unsaved synthetic test copy only."""
    i, start = page["index"], page["start"]
    require(page["role"] == "detail" and page["count"] == 2 and page["total"] >= start+2)
    sheet = book.Worksheets(i+1)
    require(not any(k[0] == i and start <= k[1] <= start+1 for k in before[1]),
            "样板行有固定值，停止扩行")
    end = sheet.UsedRange.Column + sheet.UsedRange.Columns.Count - 1
    def line(row):
        return sheet.Range(sheet.Cells(row, 1), sheet.Cells(row, end))
    model = line(start)
    require(model.MergeCells is False and line(start+1).MergeCells is False, "合并行不扩展")
    require(model.FormulaR1C1 == line(start+1).FormulaR1C1, "相邻行公式结构不同")
    original = model.FormulaR1C1
    sheet.Rows(start+1).Insert(Shift=-4121, CopyOrigin=0)
    line(start).Copy(Destination=line(start+1))
    require(all(line(row).FormulaR1C1 == original for row in range(start, start+3)), "扩行公式不一致")
    app.CalculateFullRebuild()
    expanded = snapshot(book)
    def shift(key):
        tab, r, c = key
        return tab, r+int(tab == i and r > start), c
    require({shift(k): v for k, v in before[1].items()} == expanded[1], "扩行改变已有常量")
    expected = {shift(k): v for k, v in before[3].items()}
    expected.update({(i,start+1,c): v for (tab,r,c), v in before[3].items() if tab == i and r == start})
    require(expanded[3] == expected and not errors(expanded), "扩行改变空表计算结果")
    require(len(before[0][1]) == len(expanded[0][1]) and not any("#REF!" in n[1] for n in expanded[0][1]),
            "扩行造成名称异常")
    return expanded


def exercise(app, path, entry, target, scenario, *, expand=False):
    """Use a disposable copy and reopen it before releasing any output."""
    require(not entry["risks"] and digest(path.read_bytes()) == entry["sha256"], "文件或安全状态变化")
    _, item = identity(entry["file"])
    data = example(item or "合成报表项目", scenario)
    page, writes = proposals(entry, data)
    with TemporaryDirectory(dir=target.parent) as temp:
        copy = Path(temp) / target.name
        copy.write_bytes(path.read_bytes())
        require(digest(copy.read_bytes()) == entry["sha256"])
        flags, coords = biff(copy) if copy.suffix == ".xls" else xml_scan(copy.read_bytes())
        require(not flags, "安全复检未通过")
        original_merges = merges(copy)
        with opened(app, copy, False) as book:
            require(not book.ReadOnly, "副本只读")
            pre = snapshot(book)
            require(set(pre[2]) == coords, "静态与原生公式位置不同")
            app.CalculateFullRebuild()
            before = snapshot(book)
            require(before[:3] == pre[:3], "初始重算改变模板")
            if expand:
                before = expand_copy(app, book, page, before)
                page = dict(page, count=page["count"]+1, total=page["total"]+1)
                entry = {"sheets": [page]}
                data = example(item, scenario, children=page["count"])
                page, writes = proposals(entry, data)
                def shift_range(rng):
                    return tuple((r + int(r >= page["start"]), c) for r,c in rng)
                original_merges[page["index"]] = list(map(shift_range, original_merges[page["index"]]))
            formats = {}
            sheet = book.Worksheets(page["index"]+1)
            for k, value in writes.items():
                _, r, c = k
                cell = positions(sheet, r, c)
                require(k not in before[1] and k not in before[2] and not cell.HasFormula and cell.Value2 is None
                        and not cell.MergeCells and not cell.EntireRow.Hidden and not cell.EntireColumn.Hidden,
                        "存在公式、已用、合并或隐藏输入格")
                formats[k] = style(cell)
            sign = probe_sign(app, sheet, page)
            if sign == "贷增借减":
                data = example(item or "合成报表项目", scenario, credit_normal=True, children=page["count"])
                page, writes = proposals(entry, data)
                require(writes.keys() == formats.keys())
            for (_, r, c), value in writes.items():
                cell = positions(sheet, r, c)
                cell.Value2 = float(value) if isinstance(value, Decimal) else value
            app.CalculateFullRebuild()
            filled = snapshot(book)
            check_writes(before, filled, writes)
            checks, mismatch = audit_totals(filled, page, data)
            roll = 0
            if sign:
                for j, rec in enumerate([*data["detail"], data["summary"]]):
                    r = page["start"] + j if j < page["count"] else page["total"]
                    k = page["index"], r, page["columns"]["closing"]
                    require(number(filled[3].get(k, filled[1].get(k))) == rec.closing,
                            "逐行或合计期末与合成余额表不一致")
                    roll += 1
            changed = {k for k in before[2] if before[3][k] != filled[3][k]}
            crossed = {k for k in changed if k[0] != page["index"]}
            require(not mismatch, "合计与独立控制数不符")
            book.Save()
        with opened(app, copy, True) as book:
            saved = snapshot(book)
            check_writes(before, saved, writes)
            require(saved[3] == filled[3], "保存后公式缓存变化")
            for k, expected in formats.items():
                i, r, c = k
                cell = positions(book.Worksheets(i+1), r, c)
                require(style(cell) == expected, "输入格样式变化")
            app.CalculateFullRebuild()
            reopened = snapshot(book)
            require(reopened == filled, "重开并重算后数据不一致")
        require(merges(copy) == original_merges, "合并区域变化")
        with CalamineWorkbook.from_path(copy) as saved_file:
            for tab in {k[0] for k in writes.keys() | changed}:
                grid = saved_file.get_sheet_by_index(tab).to_python(skip_empty_area=False)
                for k in writes.keys() | changed:
                    if k[0] != tab:
                        continue
                    value = filled[3].get(k, writes.get(k))
                    actual = grid[k[1]-1][k[2]-1]
                    if isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
                        require(number(actual) == number(float(value)), "磁盘数值缓存不一致")
                    elif k in writes:
                        require(actual == value, "磁盘文本不一致")
        require(not target.exists())
        copy.rename(target)
    return dict(page=page["index"], cells=len(writes), checks=checks, changed=len(changed),
                sign=sign, roll=roll, merges=sum(map(len, original_merges)), expanded=expand,
                cross=len(crossed), links=sum("!" in f for f in before[2].values()),
                formulas=len(before[2]), errors=len(errors(filled)), names=len(before[0][1]),
                invalid_names=sum("#REF!" in n[1] for n in before[0][1]), item=item,
                mapping=data["mapping"], roots=data["roots"],
                cells_written=[dict(address=get_column_letter(c)+str(r), value=str(v)) for (_, r, c), v in writes.items()],
                output=target.name, sha256=digest(target.read_bytes()))

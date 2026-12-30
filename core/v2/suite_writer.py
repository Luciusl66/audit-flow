"""Build original workbooks from the six-volume catalogue, never from an external file."""
from contextlib import closing
from decimal import Decimal

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as col

from core.excel_writer import finish_openpyxl, literal, verify_saved_workbook
from core.schema import MAX_AMOUNT, ZERO
from core.v2.boundary import inspect_xlsx, require
from core.v2.catalog import ITEMS, MONTHS, VOLUMES
from core.v2.formula import evaluate
from core.v2.suite import schedules

MONEY = '#,##0.00;[Red](#,##0.00);0.00'
BALANCE = ("上年审定数", "期初余额", "本期借方", "本期贷方", "期末未审数")
PROFIT = ("上期审定数", "本期未审数")
MANUAL = ("调整借方", "调整贷方", "调整后金额", "变动金额", "变动比例")
FORMATS = {"#": MONEY, "^": "#,##0.00####", "%": "0.00%", "@": "yyyy-mm-dd"}
NAVY, TEAL = "183954", "106C68"
YELLOW = PatternFill("solid", fgColor="FFF6DD")
PALE = PatternFill("solid", fgColor="E1F2EF")
BOLD = Font(bold=True, color=TEAL)
HEADER = Font(bold=True, color="FFFFFF")


def write(sheet, row, start, values):
    for i, value in enumerate(values, start):
        if value is not None:
            require(not isinstance(value, str) or 0 < len(value) <= 32767, "底稿文本长度异常。")
            require(not isinstance(value, Decimal) or abs(value) <= MAX_AMOUNT, "底稿金额超出精度范围。")
            literal(sheet.cell(row, i), value)


def heading(sheet, row, labels, color):
    write(sheet, row, 2, labels)
    for j, text in enumerate(labels, 2):
        cell = sheet.cell(row, j)
        cell.fill = PatternFill("solid", fgColor=color)
        cell.font = HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        width = sheet.column_dimensions[col(j)]
        width.width = max(width.width, len(text)*2+5, 18)
    sheet.row_dimensions[row].height = 28


def layout(sheet, year, title, note, labels, detail=False):
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "E7" if detail else "C6"
    sheet.column_dimensions["A"].width = 2
    sheet.column_dimensions["B"].width = 30
    sheet.row_dimensions[2].height = 27
    sheet["B2"] = f"{year} 年度   {title}（人民币元）"
    sheet["B2"].font = Font(size=14, bold=True, color=NAVY)
    sheet["B3"] = note
    sheet["B3"].font = Font(color=TEAL)
    heading(sheet, 5, labels, TEAL if detail else NAVY)
    if detail:
        sheet.column_dimensions["D"].width = 36


def amount_area(sheet, i, start, count, manual=0):
    for j in range(start, start+count+manual):
        cell = sheet.cell(i, j)
        cell.number_format = MONEY
        if j >= start+count:
            cell.fill = YELLOW
            if j == start+count+4:
                cell.number_format = "0.00%"


def checked_formula(sheet, address, expr, expected, checks):
    require(abs(expected) <= MAX_AMOUNT, "汇总金额超出精度范围。")
    sheet[address] = "=" + expr
    checks[sheet.title, address] = (sheet[address].value, expected)


def link_row(guide, detail, row, total, first, last, entries, checks):
    for j, values in enumerate(zip(*(e.values for e in entries), strict=True)):
        if None in values:
            continue
        number = sum(values, ZERO)
        c = col(5+j)
        checked_formula(detail, f"{c}{total}", f"SUM({c}{first}:{c}{last})", number, checks)
        checked_formula(guide, f"{col(3+j)}{row}", f"'{detail.title}'!{c}{total}", number, checks)


def pair(book, overview, item, groups, year, idx, checks):
    prefix = f"{idx:02d} {item.name}"
    guide = book.create_sheet(prefix + "导引表")
    detail = book.create_sheet(prefix + "明细表")
    labels = PROFIT if item.profit else BALANCE
    size = len(labels)
    note = ("收入及收益贷增借减" if item.sign < 0 else "费用及调整借增贷减") if item.profit else "余额借正贷负"
    note += "。黄色栏由人工补充。未取得的金额留空。"
    if item.profit:
        note += "本期剔除已标记的损益结转，上期发生额须另核。"
    layout(guide, year, guide.title, note, ("一级科目", *labels, *MANUAL, "明细索引", "变动说明"))
    tail = ("行检查", "来源行") if item.profit else ("滚转差额", "行检查", "来源行")
    fields = [f.lstrip("#^%@") for f in item.extras]
    layout(detail, year, detail.title, note, ("一级科目", "末级科目编码", "明细项目或辅助户",
           *labels, *MANUAL[:5 if item.profit else 3], *tail, *fields, "备注"), True)
    overview_row = idx+5
    entries = [e for g in groups for e in g.entries]
    write(overview, overview_row, 2, (item.name, f"{idx:02d}"))
    state = "已归集" if entries else "无映射"
    if any(e.values[-1] is None for e in entries):
        state = "待核发生额"
    write(overview, overview_row, 4+size, (len(entries), state))
    for sheet in (guide, detail):
        sheet["B6"] = "项目合计" if entries else "无映射"
        for cell in sheet[6][1:]:
            cell.fill, cell.font = PALE, BOLD
    require(len(entries)+len(groups) <= 99990 and (len(entries)+len(groups)+10)*detail.max_column <= 500000,
            "明细超过单表容量，停止生成。")
    amount_area(guide, 6, 3, size)
    amount_area(detail, 6, 5, size)
    amount_area(overview, overview_row, 4, size)
    if not entries:
        return

    start = 7
    totals = 8 + len(entries)
    heading(detail, totals, ("按一级科目小计", "明细起行", "明细末行", *labels), NAVY)
    heading(guide, 9+len(groups), ("一级科目独立控制数", *labels, "来源行"), TEAL)
    source = 13 if item.profit else 15
    last_col = detail.max_column
    detail.column_dimensions[col(source)].width = 26
    for k, group in enumerate(groups):
        root = group.control
        last = start + len(group.entries) - 1
        for r, entry in enumerate(group.entries, start):
            row = entry.row
            label = row.name if not row.aux else f"{row.name} / {row.aux}"
            write(detail, r, 2, (root.name, row.code, label, *entry.values))
            amount_area(detail, r, 5, size, 5 if item.profit else 3)
            if item.profit:
                status = "待核发生额" if entry.values[-1] is None else "未审"
            else:
                diff = row.opening + row.debit - row.credit - row.closing
                write(detail, r, 13, (diff,))
                detail.cell(r, 13).number_format = MONEY
                status = "查滚转" if diff else "未审"
            write(detail, r, source-1, (status, row.source))
            for j, field in enumerate(item.extras, source+1):
                cell = detail.cell(r, j)
                cell.number_format = FORMATS.get(field[0], "@")
                if entry.months and field in MONTHS:
                    write(detail, r, j, (entry.months[MONTHS.index(field)],))
                else:
                    cell.fill = YELLOW
            detail.cell(r, last_col).fill = YELLOW
        subtotal = totals+1+k
        write(detail, subtotal, 2, (root.name, start, last))
        amount_area(detail, subtotal, 5, size)
        write(guide, 7+k, 2, (root.name,))
        amount_area(guide, 7+k, 3, size, len(MANUAL))
        write(guide, 7+k, 8+size, (f"{idx:02d} 明细 {start}–{last}",))
        guide.cell(7+k, 9+size).fill = YELLOW
        origin = "序时账，见损益来源" if item.profit else root.source
        write(guide, 10+len(groups)+k, 2, (root.name, *group.values, origin))
        amount_area(guide, 10+len(groups)+k, 3, size)
        link_row(guide, detail, 7+k, subtotal, start, last, group.entries, checks)
        start = last+1
    require(start == totals-1, "明细区间不连续。")
    link_row(guide, detail, 6, 6, 7, start-1, entries, checks)
    for j in range(size):
        key = guide.title, f"{col(3+j)}6"
        if key in checks:
            checked_formula(overview, f"{col(4+j)}{overview_row}", f"'{guide.title}'!{key[1]}",
                            checks[key][1], checks)


def verify(path, book, expressions, caches):
    inspect_xlsx(path, template=True)
    verify_saved_workbook(path, expressions, caches)
    with closing(load_workbook(path, keep_links=False)) as saved:
        require(saved.sheetnames == book.sheetnames, "六册页序不一致。")
        for sheet in book:
            copy = saved[sheet.title]
            require(copy.sheet_state == sheet.sheet_state and copy.merged_cells == sheet.merged_cells
                    and (copy.max_row, copy.max_column) == (sheet.max_row, sheet.max_column)
                    and copy.freeze_panes == sheet.freeze_panes, f"六册区域或可见性不一致，{sheet.title}。")
            for cells in sheet:
                for cell in cells:
                    other = copy[cell.coordinate]
                    value = other.value
                    if isinstance(cell.value, Decimal):
                        require(type(value) in (float, int), "金额回读类型不符。")
                        value = Decimal(str(value))
                    require(value == cell.value and other.data_type == cell.data_type,
                            f"六册回读不符，{sheet.title} {cell.coordinate}。")


def publish_suite(batch, stage, ledger, imported, plan, gates, cfg):
    by_item = schedules(ledger, imported, plan, gates, cfg["complete"])
    audit = []
    for i, volume in enumerate(VOLUMES, 1):
        filename = f"{i}_{volume}明细表及导引表.xlsx"
        path = stage / str(i)
        path.mkdir()
        checks = {}
        with closing(Workbook()) as book:
            overview = book.active
            overview.title = "科目总览"
            labels = PROFIT if volume == "损益" else BALANCE
            layout(overview, cfg["year"], volume + "科目导引汇总",
                   "仅展示未审数据和已提供的上年审定余额。差异及跳过项见勾稽与来源。",
                   ("报表项目", "页签序号", *labels, "明细行数", "归集状态"))
            items = [item for item in ITEMS.values() if item.volume == volume]
            for idx, item in enumerate(items, 1):
                groups = by_item.get(item.name, [])
                pair(book, overview, item, groups, cfg["year"], idx, checks)
                for group in groups:
                    audit.append((i, item.name, f"一级科目 {group.control.code}，明细 {len(group.entries)} 行"))
            formulas, caches = evaluate(book)
            require(formulas == {key: expr for key, (expr, _) in checks.items()}
                    and all(caches[key].number() == n for key, (_, n) in checks.items()),
                    "六册公式、缓存或控制数不符。")
            result = finish_openpyxl(book, path / "stage.xlsx", formulas, caches)
            verify(result, book, formulas, caches)
            result.rename(batch / filename)
            audit.append((i, filename, f"回读 {len(items)} 组，校验 {len(checks)} 个公式"))
    return audit

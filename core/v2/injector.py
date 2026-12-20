"""Isolated synthetic acceptance of the planned _AF_ data sheets, with no publication API."""
from contextlib import closing
from decimal import Decimal

from openpyxl import load_workbook

from core.excel_writer import finish_openpyxl, literal
from core.recalc import formulas
from core.schema import ZERO
from core.v2.boundary import digest, require
from core.v2.formula import evaluate
from core.v2.model import paper
from core.v2.templates import open_template

SUMMARY, DETAIL, MONTHLY = "_AF_科目汇总", "_AF_明细归集", "_AF_月度发生"
BALANCES = ("期初余额", "本期借方", "本期贷方", "期末未审数", "上年审定数", "来源行")
HEADERS = {
    SUMMARY: ("科目编码", "科目名称", "科目级次", "余额方向", "是否末级", *BALANCES),
    DETAIL: ("科目编码", "科目名称", "辅助核算", *BALANCES),
    MONTHLY: ("科目编码", "科目名称", *(f"{month}月{side}" for month in range(1, 13) for side in ("借方", "贷方")),
              "全年借方", "全年贷方"),
}


def datasets(ledger, lines, roots, monthly):
    summaries = tuple(paper(ledger, lines, "summary", roots))
    leaves = tuple(paper(ledger, lines, "detail", roots))
    parents = set(ledger.parents.values())
    result = {SUMMARY: [], DETAIL: []}
    if monthly:
        result[MONTHLY] = []
    for row in summaries:
        directions = {entry.direction for _, entry in ledger.by_code[row.code]}
        require(len(directions) == 1, "同一科目存在多个余额方向。")
        result[SUMMARY].append((row.code, row.name, ledger.levels[row.code], next(iter(directions)),
                                "否" if row.code in parents else "是", row.opening, row.debit, row.credit,
                                row.closing, row.prior, row.source))
        if monthly:
            months = [ZERO]*24
            for posting in ledger.gl_rows([row.code]):
                pos = (posting.date.month-1)*2
                months[pos] += posting.debit
                months[pos+1] += posting.credit
            require(sum(months[::2]) == row.debit and sum(months[1::2]) == row.credit, "月度汇总与余额表不符。")
            result[MONTHLY].append((row.code, row.name, *months, row.debit, row.credit))
    for row in leaves:
        result[DETAIL].append((row.code, row.name, row.aux, row.opening, row.debit, row.credit,
                               row.closing, row.prior, row.source))
    return result


def snapshot(book, authorized):
    return {s.title: (s.sheet_state, str(s.merged_cells),
                      {(c.coordinate, c.data_type): c.value for row in s for c in row if c.value is not None})
            for s in book if s.title not in authorized}


def inject(blob, sha256, data, checks, scratch):
    """Stage a reviewed copy only. Unsupported formula grammars always stop this trial."""
    require(digest(blob) == sha256 and {SUMMARY, DETAIL} <= data.keys() <= HEADERS.keys())
    with closing(open_template(blob)) as book:
        require(all(not name.upper().startswith("_AF_") or name in data for name in book.sheetnames),
                "存在未授权的保留数据页。")
        preserved = snapshot(book, data)
        before = formulas(book)
        require(preserved and set(checks) == before.keys(), "缺少受保护公式控制数。")
        for name, rows in data.items():
            headers = HEADERS[name]
            require(rows and (len(rows)+1)*len(headers) <= 500000)
            if name not in book:
                book.create_sheet(name)
            sheet = book[name]
            require(not sheet.merged_cells.ranges and sheet.max_column <= len(headers)
                    and not any(s == name for s, _ in before), "数据页含未知列、合并格或公式。")
            if any(c.value is not None for row in sheet for c in row):
                require(tuple(c.value for c in sheet[1]) == headers, "同名页不是已授权数据页。")
                for row in sheet:
                    for c in row:
                        c.value = None
            for i, row in enumerate([headers, *rows], 1):
                require(len(row) == len(headers))
                for j, value in enumerate(row, 1):
                    literal(sheet.cell(i, j), value)
        expected, caches = evaluate(book)
        require(expected == before and all(caches[key].number() == value for key, value in checks.items()),
                "导引表公式结果与独立控制数不符。")
        path = finish_openpyxl(book, scratch / "stage.xlsx", expected, caches)
        with closing(load_workbook(path)) as saved:
            require(book.sheetnames == saved.sheetnames and preserved == snapshot(saved, data),
                    "非数据页发生变化。")
            for name, rows in data.items():
                sheet = saved[name]
                require(sheet.max_row == len(rows)+1 and sheet.max_column == len(HEADERS[name]))
                for actual, wanted in zip(sheet.values, [HEADERS[name], *rows], strict=True):
                    for a, b in zip(actual, wanted, strict=True):
                        if isinstance(b, Decimal):
                            require(type(a) in (int, float) and Decimal(str(a)) == b, "数据页金额回读不符。")
                        else:
                            require(a == b, "数据页字段回读不符。")
    return path

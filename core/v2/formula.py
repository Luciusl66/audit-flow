"""A deliberately small offline subset. Reject everything outside the grammar."""
from decimal import Decimal
import re

from openpyxl.utils import range_boundaries

from core.recalc import Cache, formulas, scan
from core.v2.boundary import require

ADDRESS = r"\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}"
REF = re.compile(rf"(?:(?:'([^']+)'|([\w.]+))!)?({ADDRESS})")
TOTAL = re.compile(rf"SUM\(({ADDRESS}):({ADDRESS})\)", re.I)
UNSUPPORTED = "仅支持直接数字引用和本表连续范围 SUM，请人工复核复杂公式。"


def verify_total(cell, start, written_end, control, caches):
    """An equal net is insufficient evidence that every movement was included."""
    sheet = cell.parent
    total = TOTAL.fullmatch(cell.value[1:])
    if total:
        left, first, right, last = range_boundaries(":".join(total.groups()))
        require(left == right == cell.column and first == start and written_end <= last < cell.row,
                "合计公式列或覆盖范围不符。")
    else:
        ref = REF.fullmatch(cell.value[1:])
        require(ref, UNSUPPORTED)
        if (ref[1] or ref[2] or sheet.title) == sheet.title:
            require(start == written_end and range_boundaries(ref[3]) == (cell.column, start, cell.column, start),
                    "同表直接引用的合计公式列或覆盖范围不符。")
    visible = Decimal(0)
    for i in range(start, cell.row):
        item = sheet.cell(i, cell.column)
        if i > written_end:
            require(item.value is None, "合计区内存在闲置行残留。")
        elif item.data_type == "f":
            visible += caches[sheet.title, item.coordinate].number()
        else:
            require(type(item.value) in (int, float, Decimal), "合计区缺少数值。")
            visible += Decimal(str(item.value))
    require(visible == control == caches[sheet.title, cell.coordinate].number(),
            "明细全区、合计公式与控制数不一致。")


def evaluate(book):
    expressions = formulas(book)
    visiting, result = set(), {}

    def number(sheet, addr):
        addr = addr.replace("$", "").upper()
        key = sheet, addr
        require(sheet in book.sheetnames and key not in visiting and len(visiting) < 64, "循环或无效跨表引用。")
        if key in result:
            return result[key].number()
        if key not in expressions:
            value = book[sheet][addr].value
            require(type(value) in (int, float, Decimal), "公式引用空白、非数值或缺失的来源。")
            return Decimal(str(value))
        visiting.add(key)
        expr = expressions[key]
        require(isinstance(expr, str) and expr.startswith("="), UNSUPPORTED)
        ref, total = REF.fullmatch(expr[1:]), TOTAL.fullmatch(expr[1:])
        if ref:
            target = ref[1] or ref[2] or sheet
            require(not any(c in target for c in "[]|:\\"), UNSUPPORTED)
            n = number(target, ref[3])
        else:
            require(total, UNSUPPORTED)
            left, first, right, last = range_boundaries(":".join(total.groups()))
            require(left == right and first <= last and last-first < 100000, UNSUPPORTED)
            cells = [book[sheet].cell(i, left) for i in range(first, last+1)]
            values = [number(sheet, c.coordinate) for c in cells if c.value is not None]
            require(values, "合计公式没有可用的金额。")
            n = sum(values, Decimal(0))
        visiting.remove(key)
        result[key] = Cache("n", str(n))
        return n

    for sheet, address in expressions:
        number(sheet, address)
    require(not scan(expressions, result), "公式缓存检查失败。")
    return expressions, result

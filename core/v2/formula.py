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

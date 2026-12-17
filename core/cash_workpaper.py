"""Preserve the original 4100 workbook while inserting and filling detail rows."""

from decimal import Decimal
from hashlib import sha256
from pathlib import PurePosixPath
import re
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile

from defusedxml.ElementTree import fromstring
from openpyxl.formula import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils import coordinate_to_tuple, get_column_letter

from core.blueprint import EXCEL_ROWS
from core.excel_writer import ExcelWriter, same_workbook_formulas
from core.recalc import formulas, sheet_parts, tag
from core.schema import AuditError

DETAIL = "货币资金明细表"
GUIDE = "导引表"
SOURCES = "货币资金刷数来源"
SECTIONS = (("1001", 9, 12, 8), ("1002", 16, 31, 9), ("1012", 35, 50, 10))
TEMPLATE_SHA256 = "060d1dfb7a97aab5bb5980a4ce31cac60fc6e9279860cd43e66f3e6aa1572745"
OLE = "xl/embeddings/oleObject1.bin"
OLE_SHA256 = "e30bd0c5f81a622e285c55d600008a30fa93d9b9bfb76b30432b1e1a1762f440"
LINK_RELS = "xl/externalLinks/_rels/externalLink1.xml.rels"
LINK = "xl/externalLinks/externalLink1.xml"
LINK_TARGET = ("auditflow", "Desktop", "ZA1货币资金", "ZA1货币资金通用表格.xls")
EXTERNAL_LINK_PATH = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath"
DIRECTORY_LINKS = dict(zip(
    ("C3", "C4", "C5", "C6", "C7"),
    (f"{name}!A1" for name in (GUIDE, "程序表", DETAIL, "现金盘点表", "函证信息汇总表")),
    strict=True,
))
CELL = re.compile(r"(\$?[A-Z]{1,3}\$?)([1-9][0-9]*)")


def cash_category(code):
    # Match the CAS router's delimited parent convention for exports with no parent balance.
    root = re.split(r"[._/-]", code, maxsplit=1)[0]
    return root if any(root == category for category, *_ in SECTIONS) else None


def approved_external_target(target):
    url = urlsplit(unquote(target).replace("\\", "/"))
    if url.netloc or url.query or url.fragment or url.scheme not in ("", "file"):
        return False
    return PurePosixPath(url.path).parts[-4:] == LINK_TARGET


def check_cash_package(path):
    """Allow only the original embedded object and the original Excel file link."""
    with ZipFile(path) as archive:
        names = set(archive.namelist())
        if not {LINK, LINK_RELS, OLE} <= names or sha256(archive.read(OLE)).hexdigest() != OLE_SHA256:
            raise AuditError("货币资金底稿的原始外部链接或嵌入对象发生变化。")
        directory = sheet_parts(archive).get("工作表目录")
        if not directory:
            raise AuditError("货币资金底稿缺少原工作表目录。")
        links = {element.get("ref"): element.get("location") for element in
                 fromstring(archive.read(directory)).iter(tag("hyperlink"))}
        if links != DIRECTORY_LINKS:
            raise AuditError("货币资金底稿的目录跳转链接与模板不一致。")
        for name in names:
            lowered = name.lower()
            if (any(part in lowered for part in ("connections.xml", "querytables/", "vbaproject", "activex/"))
                    or "embeddings/" in lowered and name != OLE
                    or "externallinks/" in lowered and name not in {LINK, LINK_RELS}):
                raise AuditError("货币资金底稿含有模板之外的外部连接或活动内容。")
            if name.endswith(".rels"):
                for relation in fromstring(archive.read(name)):
                    if relation.get("TargetMode", "").lower() != "external":
                        continue
                    if (name != LINK_RELS or relation.get("Type") != EXTERNAL_LINK_PATH
                            or not approved_external_target(relation.get("Target", ""))):
                        raise AuditError("货币资金底稿的外部链接目标与模板不一致。")


class CashWorkbookWriter(ExcelWriter):
    """Use Excel for this template's embedded object, legacy links and row insertions."""

    def __init__(self, blueprint, scratch, timeout):
        super().__init__("xlwings", blueprint, scratch, timeout)
        self.insertions = {}
        self.amounts = {}

    def check_file(self, path):
        if path == self.source and sha256(path.read_bytes()).hexdigest() != TEMPLATE_SHA256:
            raise AuditError("内置的 4100 底稿模板与已核对的版本不一致。")
        check_cash_package(path)

    def moved_row(self, row):
        return row + sum(extra for at, extra in self.insertions.items() if at <= row)

    def original_row(self, sheet, row):
        if sheet == DETAIL:
            for at, extra in reversed(sorted(self.insertions.items())):
                end = self.moved_row(at)
                if end - extra <= row < end:
                    return None
            row -= sum(extra for at, extra in self.insertions.items() if self.moved_row(at) <= row)
        return row

    def move_references(self, sheet, expression):
        if not self.insertions:
            return expression
        result = []
        for token in Tokenizer(expression).items:
            text = token.value
            if token.subtype == "RANGE":
                owner, sep, address = text.rpartition("!")
                if (owner.strip("'") if sep else sheet) == DETAIL:
                    text = (owner + sep if sep else "") + ":".join(
                        CELL.sub(lambda match: match[1] + str(self.moved_row(int(match[2]))), cell)
                        if CELL.fullmatch(cell) else cell for cell in address.split(":"))
            result.append(text)
        return "=" + "".join(result)

    def expand(self, counts):
        for code, first, subtotal, _ in SECTIONS:
            extra = counts.get(code, 0) - (subtotal - first)
            if extra > 0:
                # Insert inside the original subtotal ranges so Excel extends the sums.
                self.insertions[subtotal - 1] = extra
        if self.moved_row(self.template[DETAIL].max_row) > EXCEL_ROWS:
            raise AuditError("货币资金明细的行数超出原模板可扩展范围。")
        for at, extra in reversed(sorted(self.insertions.items())):
            self.operations.append(({"type": "insert", "sheet": DETAIL, "row": at, "added": extra,
                                     "first_col": 1, "last_col": 28}, ()))
        self.expected = {}
        for (sheet, cell), formula in self.existing.items():
            if sheet == DETAIL:
                row, column = coordinate_to_tuple(cell)
                cell = f"{get_column_letter(column)}{self.moved_row(row)}"
            self.expected[sheet, cell] = self.move_references(sheet, formula)
        # Clone just the original formula columns of the preceding detail row.
        for at, extra in sorted(self.insertions.items()):
            end = self.moved_row(at)
            model_row = end - extra - 1
            for col in range(1, 29):
                letter = get_column_letter(col)
                model = f"{letter}{model_row}"
                formula = self.expected.get((DETAIL, model))
                if formula is None:
                    continue
                translated = Translator(formula, origin=model)
                values = []
                for row in range(model_row + 1, end):
                    cell = f"{letter}{row}"
                    value = translated.translate_formula(cell)
                    values.append((value,))
                    self.expected[DETAIL, cell] = value
                self.operations.append(({"type": "grid", "sheet": DETAIL, "first": model_row + 1,
                                         "column": col, "count": extra, "width": 1, "formulas": [0]}, values))

    def validate_written(self, book, *, source=None):
        self.blueprint.validate(book, source=source)
        actual = formulas(book)
        if not same_workbook_formulas(self.expected, actual):
            raise AuditError("货币资金底稿的原公式、引用或扩行公式与预期不一致。")
        if self.amounts:
            sheet = book[DETAIL]
            rows = sheet.iter_rows(min_row=9, min_col=9, max_col=11, max_row=self.moved_row(50) - 1, values_only=True)
            for row, values in enumerate(rows, 9):
                for column, value in zip("IJK", values, strict=True):
                    address = f"{column}{row}"
                    expected = self.amounts.get(address)
                    if expected is not None and (type(value) not in (int, float, Decimal)
                                                 or Decimal(str(value)) != expected):
                        raise AuditError(f"货币资金明细表 {address} 写入金额与来源不一致。")
        return actual

    def write_amounts(self, first, records):
        self.grid(self.blueprint.role("detail"), first, 9, records)
        for row, record in enumerate(records, first):
            self.amounts.update((f"{column}{row}", amount) for column, amount in zip("IJK", record, strict=True))

    def apply(self):
        self.plan_chinese_template_labels(DETAIL)
        return super().apply()

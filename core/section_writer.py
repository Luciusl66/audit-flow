"""Expand existing template sections with Excel and verify retained formulas."""

import re

from openpyxl.formula import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils import coordinate_to_tuple, get_column_letter

from core.blueprint import EXCEL_ROWS
from core.excel_writer import ExcelWriter, same_workbook_formulas
from core.recalc import formulas
from core.schema import AuditError


CELL_REF = re.compile(r"(\$?[A-Z]{1,3}\$?)([1-9][0-9]*)")


def move_formula_rows(sheet, expression, expanded_sheet, moved_row):
    pieces = []
    for token in Tokenizer(expression).items:
        text = token.value
        if token.subtype == "RANGE":
            owner, sep, cells = text.rpartition("!")
            if (owner.strip("'") if sep else sheet) == expanded_sheet:
                parts = [CELL_REF.sub(lambda m: m[1] + str(moved_row(int(m[2]))), cell)
                         if CELL_REF.fullmatch(cell) else cell for cell in cells.split(":")]
                text = owner + sep + ":".join(parts)
        pieces.append(text)
    return "=" + "".join(pieces)


class NativeSectionWriter(ExcelWriter):
    def __init__(self, blueprint, scratch, timeout):
        super().__init__("xlwings", blueprint, scratch, timeout)
        self.section_sheet = None
        self.insertions = {}

    def moved_row(self, row):
        return row + sum(count for at, count in self.insertions.items() if at <= row)

    def original_row(self, sheet, row):
        if sheet != self.section_sheet:
            return row
        for at, count in reversed(self.insertions.items()):
            end = self.moved_row(at)
            if end - count <= row < end:
                return None
            if row >= end:
                row -= count
        return row

    def move_formula(self, sheet, expression):
        return move_formula_rows(sheet, expression, self.section_sheet, self.moved_row)

    def expand_sections(self, spec, sections):
        """Insert within existing sum ranges and copy formulas from the preceding row."""
        self.section_sheet = spec.name
        self.insertions = dict(sorted((at, count) for at, count in sections if count > 0))
        self.retained = dict(self.existing)
        if not self.insertions:
            return
        if self.moved_row(self.template[spec.name].max_row) > EXCEL_ROWS:
            raise AuditError(f"工作表 {spec.name} 超出可扩展行数。")
        for at, count in reversed(self.insertions.items()):
            self.operations.append(({"type": "insert", "sheet": spec.name, "row": at, "added": count,
                                     "first_col": spec.data.min_col, "last_col": spec.data.max_col}, ()))
        self.retained = {}
        for (sheet, address), formula in self.existing.items():
            if sheet == spec.name:
                row, column = coordinate_to_tuple(address)
                address = f"{get_column_letter(column)}{self.moved_row(row)}"
            self.retained[sheet, address] = self.move_formula(sheet, formula)
        for at, count in self.insertions.items():
            model, end = self.moved_row(at - 1), self.moved_row(at)
            for column in range(spec.data.min_col, spec.data.max_col + 1):
                letter = get_column_letter(column)
                original = f"{letter}{model}"
                formula = self.retained.get((spec.name, original))
                if formula is None:
                    continue
                translator = Translator(formula, origin=original)
                values = []
                for row in range(model + 1, end):
                    address = f"{letter}{row}"
                    translated = translator.translate_formula(address)
                    values.append((translated,))
                    self.generated[spec.name, address] = translated
                self.operations.append(({"type": "grid", "sheet": spec.name, "first": model + 1,
                                         "column": column, "count": count, "width": 1, "formulas": [0],
                                         "preserve_number_format": True}, values))

    def grid(self, spec, row, column, values, formula_offsets=()):
        values = tuple(values)
        for index, record in enumerate(values, row):
            original = self.original_row(spec.name, index)
            for col in range(column, column + len(record)):
                address = f"{get_column_letter(col)}{index}"
                if ((spec.name, address) in self.generated or
                        original is not None and self.template[spec.name].cell(original, col).value is not None):
                    raise AuditError(f"工作表 {spec.name}!{address} 已有内容，无法写入底稿映射。")
        super().grid(spec, row, column, values, formula_offsets)
        if values and formula_offsets:
            self.operations[-1][0]["preserve_number_format"] = True

    def validate_written(self, book, *, source=None):
        self.blueprint.validate(book, source=source)
        actual = formulas(book)
        if not same_workbook_formulas(self.retained | self.generated, actual):
            raise AuditError("底稿原有公式、扩行引用或新增映射公式与预期不一致。")
        return actual

    def apply(self):
        self.plan_chinese_template_labels(self.section_sheet)
        return super().apply()
